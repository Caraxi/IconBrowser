using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net.Http;
using System.Numerics;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Dalamud.Bindings.ImGui;
using Dalamud.Interface.Colors;
using Dalamud.Interface.Textures;
using Dalamud.Interface.Utility;
using Dalamud.Interface.Utility.Raii;
using Dalamud.Plugin;
using Dalamud.Plugin.Services;
using Lumina.Excel;
using Lumina.Text.ReadOnly;
using YamlDotNet.Serialization;
using YamlDotNet.Serialization.NamingConventions;
using Action = Lumina.Excel.Sheets.Action;

namespace IconBrowser;

public class IconBrowser(IDalamudPluginInterface pluginInterface, ITextureProvider textureProvider, IDataManager dataManager, HttpClient httpClient) {
    private uint UoZ(int n) => n < 0 ? 0U : (uint)n;
    private const uint MaxIconId = 250000;

    private class IconDetails(uint id) {
        public List<string> Names = [$"Icon#{id}"];
        public List<string> HiddenNames = [];
        public uint IconId => id;

        public override int GetHashCode() => IconId.GetHashCode();
        public virtual bool Equals(IconDetails? other) => other != null && IconId == other.IconId;
    }

    private class IconList : KeyedCollection<uint, IconDetails> {
        protected override uint GetKeyForItem(IconDetails item) => item.IconId;
    }

    private IconList? iconDetailCache;
    private IconList? searchResult;
    private Task? iconDetailCacheTask;
    private CancellationTokenSource searchResultCancellationTokenSource = new();
    private Vector2 iconSize = new(64);
    
    private async Task UpdateSchema() {
        var schemaDir = new DirectoryInfo(Path.Join(pluginInterface.GetPluginConfigDirectory(), "EXDSchema-latest"));
        if (schemaDir.Exists) {
            schemaDir.Delete(true);
            await Task.Delay(1000);
        }

        using var httpStream = await httpClient.GetAsync("https://codeload.github.com/xivdev/EXDSchema/zip/refs/heads/latest");
        await using var zipStream = await httpStream.Content.ReadAsStreamAsync();
        await using var zip = new ZipArchive(zipStream);
        await zip.ExtractToDirectoryAsync(pluginInterface.GetPluginConfigDirectory());
    }

    public class SheetSchema {
        public string Name = string.Empty;
        public string DisplayField = string.Empty;
        public List<FieldSchema> Fields = [];
    }

    public class FieldSchema {
        public string Name = string.Empty;
        public string Type = string.Empty;
    }

    private void UpdateIconList() {
        isLoading = true;
        iconDetailCache = [];
        iconDetailCacheTask ??= Task.Run(async () => {
            try {
                var schemaDir = new DirectoryInfo(Path.Join(pluginInterface.GetPluginConfigDirectory(), "EXDSchema-latest"));
                if (!schemaDir.Exists) {
                    await UpdateSchema();
                }

                for (var i = 0U; i < MaxIconId; i++) {
                    if (!textureProvider.TryGetIconPath(new GameIconLookup(i), out _)) continue;
                    iconDetailCache.Add(new IconDetails(i));
                }
                
                var getSheet = typeof(ExcelModule).GetMethod("GetSheet");
                var getSubrowSheet = typeof(ExcelModule).GetMethod("GetSubrowSheet");
                if (getSheet is null || getSubrowSheet is null) {
                    return Task.CompletedTask;
                }
                
                foreach (var f in schemaDir.GetFiles()) {
                    try {
                        var yamlContent = await File.ReadAllTextAsync(f.FullName);
                        var deserializer = new DeserializerBuilder().WithNamingConvention(CamelCaseNamingConvention.Instance).IgnoreUnmatchedProperties().Build();
                        var content = deserializer.Deserialize<SheetSchema>(yamlContent);
                        Type? sheetType = null;
                        IExcelSheet? existingSheet = null;
                        ISubrowExcelSheet? existingSubrowSheet = null;
                        PropertyInfo? displayField = null;
                        MethodInfo? getEnumerator = null;

                        foreach (var field in content.Fields.Where(field => field.Type == "icon")) {
                            if (sheetType == null) {
                                sheetType = typeof(Action).Assembly.DefinedTypes.FirstOrDefault(t => t.FullName == $"Lumina.Excel.Sheets.{content.Name}");
                                if (sheetType == null) break;
                                if (!string.IsNullOrWhiteSpace(content.DisplayField)) {
                                    displayField = sheetType.GetProperty(content.DisplayField);
                                }

                                if (sheetType.IsAssignableTo(typeof(IExcelSubrow<>).MakeGenericType(sheetType))) {
                                    var m = getSubrowSheet.MakeGenericMethod(sheetType);
                                    existingSubrowSheet = m.Invoke(dataManager.Excel, [null, null]) as ISubrowExcelSheet;
                                    if (existingSubrowSheet == null) break;
                                    getEnumerator = existingSubrowSheet.GetType().GetMethod("GetEnumerator");

                                } else if (sheetType.IsAssignableTo(typeof(IExcelRow<>).MakeGenericType(sheetType))) {
                                    var m = getSheet.MakeGenericMethod(sheetType);
                                    existingSheet = m.Invoke(dataManager.Excel, [null, null]) as IExcelSheet;
                                    if (existingSheet == null) break;
                                    getEnumerator = existingSheet.GetType().GetMethod("GetEnumerator");
                                } else {
                                    break;
                                }

                                if (getEnumerator == null) break;

                            }

                            var member = sheetType.GetProperty(field.Name);
                            if (member == null) continue;
                            var rowIdMember = sheetType.GetProperty("RowId");
                            if (rowIdMember == null) continue;
                            if (getEnumerator == null) continue;


                            var field1 = field;
                            void Add(object? iconId, uint rowId, ushort? subRow, object? display) {
                                string? displayName = null;

                                if (display is ReadOnlySeString str) {
                                    displayName = str.ExtractText().Normalize();
                                }

                                var sheetIdentifiers = new[] {
                                    $"{content.Name}[{field1.Name}]#{rowId}{(subRow == null ? "" : $",{subRow}")}",
                                    $"{content.Name}#{rowId}{(subRow == null ? "" : $",{subRow}")}",
                                };

                                switch (iconId) {
                                    case uint uintIconId:
                                        AddName(uintIconId, sheetIdentifiers, displayName);
                                        break;
                                    case ushort ushortIconId:
                                        AddName(ushortIconId, sheetIdentifiers, displayName);
                                        break;
                                    case int intIconId:
                                        AddName(UoZ(intIconId), sheetIdentifiers, displayName);
                                        break;
                                }
                            }
                            
                            if (existingSheet != null) {
                                if (getEnumerator.Invoke(existingSheet, []) is not IEnumerator e) continue;
                                e.Reset();
                                while (e.MoveNext()) {
                                    var iconId = member.GetValue(e.Current);
                                    if (rowIdMember.GetValue(e.Current) is not uint rowId) continue;
                                    var display = displayField?.GetValue(e.Current);
                                    Add(iconId, rowId, null, display);
                                }

                            }

                            if (existingSubrowSheet != null) {
                                var subRowIdMember = sheetType.GetProperty("SubrowId");
                                if (subRowIdMember == null) continue;
                                if (getEnumerator.Invoke(existingSubrowSheet, []) is not IEnumerator e) continue;
                                var getSubRowEnumerator = typeof(SubrowCollection<>).MakeGenericType(sheetType).GetMethod("GetEnumerator");
                                if (getSubRowEnumerator == null) continue;

                                e.Reset();
                                while (e.MoveNext()) {

                                    if (getSubRowEnumerator.Invoke(e.Current, []) is not IEnumerator s) continue;
                                    s.Reset();
                                    while (s.MoveNext()) {
                                        var iconId = member.GetValue(s.Current);
                                        if (rowIdMember.GetValue(s.Current) is not uint rowId) continue;
                                        var subRow = subRowIdMember?.GetValue(s.Current) as ushort?;
                                        var display = displayField?.GetValue(s.Current);
                                        Add(iconId, rowId, subRow, display);
                                    }
                                }
                            }
                        }
                    } catch {
                        //
                    }
                }

                UpdateSearch();
                return Task.CompletedTask;
            } catch {
                return Task.CompletedTask;
            } finally {
                isLoading = false;
            }
        });

        return;

        void AddName(uint icon, string[] sheetIdentifiers, string? name) {
            if (icon == 0) return;
            try {
                if (!iconDetailCache.TryGetValue(icon, out var detail)) {
                    detail = new IconDetails(icon);
                    iconDetailCache.Add(detail);
                }

                if (sheetIdentifiers.Length > 0) {
                    detail.Names.Add(string.IsNullOrWhiteSpace(name) ? $"{sheetIdentifiers[0]}" : $"{sheetIdentifiers[0]} - {name}");
                }

                foreach (var sheetIdentifier in sheetIdentifiers) {
                    detail.HiddenNames.Add(string.IsNullOrWhiteSpace(name) ? $"{sheetIdentifier}" : $"{sheetIdentifier} - {name}");
                }

                if (!string.IsNullOrWhiteSpace(name)) {
                    detail.HiddenNames.Add(name);
                }
            } catch {
                // 
            }
        }
    }

    private bool isLoading;

    public void Draw() {
        if (iconDetailCache == null) {
            UpdateIconList();
        }

        using (var child = ImRaii.Child("scroll", new Vector2(ImGui.GetContentRegionAvail().X, ImGui.GetContentRegionAvail().Y - 100), true)) {
            if (!child.Success) return;
            var iconList = searchResult ?? iconDetailCache;
            if (iconList == null) return;
            var iconsPerRow = (int)MathF.Floor(ImGui.GetContentRegionAvail().X / (iconSize.X + ImGui.GetStyle().ItemSpacing.X));
            if (iconsPerRow < 1) iconsPerRow = 1;
            var rowCount = Math.Max(1, iconList.Count / iconsPerRow);
            var clipper = ImGui.ImGuiListClipper();
            clipper.Begin(rowCount, iconSize.Y);
            var dl = ImGui.GetWindowDrawList();
            var windowSize = ImGui.GetContentRegionAvail();
            while (clipper.Step()) {
                for (var i = clipper.DisplayStart; i < clipper.DisplayEnd; i++) {
                    var newLine = true;
                    var startIcon = i * iconsPerRow;
                    var endIcon = (i + 1) * iconsPerRow;
                    for (var index = startIcon; index < endIcon && index < iconList.Count; index++) {
                        var icon = iconList[index];
                        if (newLine) {
                            newLine = false;
                        } else {
                            ImGui.SameLine();
                        }
                        
                        ImGui.Dummy(iconSize);
                        if (ImGui.IsItemClicked()) {
                            var sb = new StringBuilder();
                            foreach (var n in icon.Names) {
                                sb.AppendLine(n);
                            }

                            foreach (var n in icon.HiddenNames) {
                                sb.AppendLine(n);
                            }

                            ImGui.SetClipboardText($"{sb.ToString()}");
                        }
                        
                        Exception? ex = null;
                        if (textureProvider.TryGetFromGameIcon(new GameIconLookup(icon.IconId), out var texture) && texture.TryGetWrap(out var wrap, out ex)) {

                            if (ImGui.IsItemHovered()) {
                                using (ImRaii.Tooltip()) {
                                    var size = wrap.Size * 2;
                                    while (size.X > windowSize.X / 2f || size.Y > windowSize.Y / 2f) size *= 0.95f;
                                    ImGui.Image(wrap.Handle, size);
                                }
                            }
                            
                            dl.AddImage(wrap.Handle, ImGui.GetItemRectMin(), ImGui.GetItemRectMax());
                        } else {
                            dl.AddRect(ImGui.GetItemRectMin(), ImGui.GetItemRectMax(), 0xFF0000FF);
                            dl.AddText(ImGui.GetItemRectMin() + new Vector2(3), 0xFF00FF00, $"{icon.IconId}");

                            if (ImGui.IsItemHovered()) {
                                using (ImRaii.Tooltip()) {
                                    if (ex != null) {
                                        ImGui.TextColored(ImGuiColors.DalamudRed, $"{ex.Message}");
                                        ImGui.TextColored(ImGuiColors.DalamudRed, $"{ex.StackTrace}");
                                    } else {
                                        ImGui.TextColored(ImGuiColors.DalamudRed, $"Failed to get GameIcon texture #{icon.IconId}");
                                    }
                                }
                            }
                        }

                        if (ImGui.IsItemHovered()) {
                            using (ImRaii.Tooltip()) {
                                foreach (var n in icon.Names.Take(10)) {
                                    ImGui.Text($"{n}");
                                }
                                if (icon.Names.Count > 10) {
                                    ImGui.TextDisabled($"+ {icon.Names.Count - 10} Other");
                                    ImGui.TextColored(ImGuiColors.DalamudOrange, "Click to show full list");
                                }
                            }
                        }

                        if (icon.Names.Count > 10) {
                            if (ImGui.IsItemClicked()) ImGui.OpenPopup($"ShowFullList-{icon.IconId}");

                            ImGui.SetNextWindowSize(new Vector2(500, MathF.Min(500, (ImGui.GetTextLineHeight() + ImGui.GetStyle().ItemSpacing.Y) * icon.Names.Count + ImGui.GetStyle().WindowPadding.Y * 2)) * ImGuiHelpers.GlobalScale);
                            using (ImRaii.PushStyle(ImGuiStyleVar.PopupBorderSize, 4 * ImGuiHelpers.GlobalScale))
                            using (ImRaii.PushColor(ImGuiCol.Border, 0x80808080))
                            using (var popup = ImRaii.Popup($"ShowFullList-{icon.IconId}", ImGuiWindowFlags.NoResize)) {
                                if (popup.Success) {

                                    using (var scrollChild = ImRaii.Child("popup-scroll", ImGui.GetContentRegionAvail())) {
                                        if (scrollChild.Success) {

                                            foreach (var n in icon.Names) {
                                                ImGui.Selectable($"{n}");
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }

            clipper.Destroy();
        }

        if (ImGui.InputText("Search", ref searchString)) UpdateSearch();

        if (!isLoading && ImGui.Button("Update Schema")) {
            var schemaDir = new DirectoryInfo(Path.Join(pluginInterface.GetPluginConfigDirectory(), "EXDSchema-latest"));
            if (schemaDir.Exists) {
                schemaDir.Delete(true);
                iconDetailCacheTask = null;
                iconDetailCache = null;
                searchResult = null;
            }
        }
    }
    private void UpdateSearch() {
        searchResultCancellationTokenSource.Cancel();
        searchResultCancellationTokenSource = new CancellationTokenSource();
        Task.Run(async () => {
            await Task.Delay(500);

            if (string.IsNullOrWhiteSpace(searchString)) {
                searchResult = null;
                return;
            }

            while (isLoading || iconDetailCache == null) {
                await Task.Delay(1000);
            }

            var results = new IconList();
            if (searchString is ['/', _, _, ..] && searchString[^1] == '/') {
                var regex = new Regex(searchString.Substring(1, searchString.Length - 2));

                foreach (var icon in iconDetailCache) {
                    if (icon.Names.Concat(icon.HiddenNames).Any(regex.IsMatch)) {
                        results.Add(icon);
                    }
                }

            } else {
                var s = searchString.Normalize().Trim();
                foreach (var icon in iconDetailCache) {
                    if (icon.Names.Concat(icon.HiddenNames).Any(n => n.Normalize().Trim().Contains(s, StringComparison.OrdinalIgnoreCase))) {
                        results.Add(icon);
                    }
                }
            }

            searchResult = results;
        }, searchResultCancellationTokenSource.Token);
    }

    private string searchString = string.Empty;
}
