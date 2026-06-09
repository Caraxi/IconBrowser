using System.Net;
using System.Net.Http;
using System.Numerics;
using Dalamud.Bindings.ImGui;
using Dalamud.Game.Command;
using Dalamud.Interface.Windowing;
using Dalamud.Networking.Http;
using Dalamud.Plugin;
using Dalamud.Plugin.Services;

namespace IconBrowser;

public class Plugin : Window, IDalamudPlugin {
    private IconBrowser iconBrowser;
    private HappyEyeballsCallback happyEyeballsCallback = new();
    private HttpClient httpClient;

    private WindowSystem windowSystem = new("SimpleTweaks.IconBrowser");
    private ICommandManager commandManager;
    
    public Plugin(IDalamudPluginInterface pluginInterface, ITextureProvider textureProvider, IDataManager dataManager, ICommandManager commandManager) : base("Icon Browser") {
        this.commandManager = commandManager;
        Size = new Vector2(1200, 800);
        SizeCondition = ImGuiCond.FirstUseEver;
        httpClient = new HttpClient(new SocketsHttpHandler { AutomaticDecompression = DecompressionMethods.All, ConnectCallback = happyEyeballsCallback.ConnectCallback, });
        iconBrowser = new IconBrowser(pluginInterface, textureProvider, dataManager, httpClient);
        pluginInterface.UiBuilder.OpenMainUi += Toggle;
        windowSystem.AddWindow(this);
        pluginInterface.UiBuilder.Draw += windowSystem.Draw;
        commandManager.AddHandler("/iconbrowser", new CommandInfo((_, _) => Toggle()));
    }
    
    public void Dispose() {
        windowSystem.RemoveAllWindows();
        commandManager.RemoveHandler("/iconbrowser");
        httpClient.Dispose();
    }
    
    public override void Draw() {
        iconBrowser.Draw();
    }
}
