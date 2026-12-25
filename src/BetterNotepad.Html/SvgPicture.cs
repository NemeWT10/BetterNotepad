using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace BetterNotepad.Html;

/// <summary>
/// Draws an SVG file as a PNG with the browser that also shows SVG previews, without a window. The file is not trusted: it is only ever an
/// image in a page of ours, and a browser runs no scripts in an image and loads nothing for it. On top of that scripts are off in the page and
/// every request but the two of ours is refused.
/// </summary>
public static class SvgPicture
{
    private const string Host = "bnpreview.local", Page = $"https://{Host}/picture.html", Drawing = $"https://{Host}/picture.svg";

    /// <summary>A window that is never shown and belongs to no desktop (HWND_MESSAGE).</summary>
    private static readonly IntPtr NoWindow = new(-3);

    private const int MostBytes = 20 << 20;

    /// <summary>Addresses the last drawing asked for and did not get (tests).</summary>
    internal static List<string> Refused { get; } = [];

    /// <summary>UI thread.</summary>
    /// <param name="longest">Pixels of the longer side.</param>
    /// <returns>The picture and its own size in points; null when it is no drawing, takes too long or there is no browser.</returns>
    public static async Task<(byte[] Png, double Width, double Height)?> DrawAsync(byte[] svg, WebPreviewOptions options, int longest = 1920, int timeoutMs = 15_000)
    {
        Refused.Clear();
        if (svg.Length is 0 or > MostBytes || WebViewRuntime.AvailableVersion() is null) return null;
        CoreWebView2Controller? controller = null;
        // whatever hangs in there: after this time the browser is let go and with it the page
        var late = Task.Delay(timeoutMs);
        var environment = WebViewRuntime.Acquire(options);
        try
        {
            if (await Task.WhenAny(environment, late) == late) return null;
            var env = await environment;
            var making = env.CreateCoreWebView2ControllerAsync(NoWindow);
            if (await Task.WhenAny(making, late) == late)
            {
                _ = making.ContinueWith(static t => { if (t.IsCompletedSuccessfully) t.Result.Close(); }, TaskScheduler.FromCurrentSynchronizationContext());
                return null;
            }
            controller = await making;
            var core = controller.CoreWebView2;
            var loaded = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            Lock(core, svg, loaded);
            core.Navigate(Page);
            if (await Task.WhenAny(loaded.Task, late) == late || !await loaded.Task) return null;

            var asked = core.ExecuteScriptAsync("(()=>{const i=document.images[0];return i&&i.complete?[i.naturalWidth,i.naturalHeight]:[0,0]})()");
            if (await Task.WhenAny(asked, late) == late || JsonSerializer.Deserialize<double[]>(await asked) is not [> 0 and var width, > 0 and var height]) return null;
            var k = longest / Math.Max(width, height);
            int w = Math.Max(1, (int)Math.Round(width * k)), h = Math.Max(1, (int)Math.Round(height * k));
            var drawn = core.ExecuteScriptAsync(string.Create(CultureInfo.InvariantCulture,
                $"(()=>{{const c=document.createElement('canvas');c.width={w};c.height={h};c.getContext('2d').drawImage(document.images[0],0,0,{w},{h});return c.toDataURL('image/png')}})()"));
            if (await Task.WhenAny(drawn, late) == late || JsonSerializer.Deserialize<string>(await drawn) is not { } url) return null;
            const string head = "data:image/png;base64,";
            return url.StartsWith(head, StringComparison.Ordinal) ? (Convert.FromBase64String(url[head.Length..]), width * 0.75, height * 0.75) : null;
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or InvalidOperationException or IOException or JsonException or FormatException or UnauthorizedAccessException)
        {
            return null; // the browser could not be started or ended in the middle of it
        }
        finally
        {
            controller?.Close();
            WebViewRuntime.Release();
        }
    }

    private static void Lock(CoreWebView2 core, byte[] svg, TaskCompletionSource<bool> loaded)
    {
        var s = core.Settings;
        s.IsScriptEnabled = false; // (what the program itself asks the page still runs)
        s.IsWebMessageEnabled = false;
        s.AreHostObjectsAllowed = false;
        s.AreDevToolsEnabled = false;
        s.AreDefaultContextMenusEnabled = false;
        s.AreDefaultScriptDialogsEnabled = false;
        s.IsPasswordAutosaveEnabled = false;
        s.IsGeneralAutofillEnabled = false;
        s.IsReputationCheckingRequired = false;
        core.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
        core.WebResourceRequested += (_, e) =>
        {
            var page = Encoding.UTF8.GetBytes($"<!doctype html><meta charset=\"utf-8\"><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src {Drawing}\"><img src=\"{Drawing}\" alt=\"\">");
            e.Response = e.Request.Uri switch
            {
                Page => Answer(core, page, "text/html; charset=utf-8"),
                Drawing => Answer(core, svg, "image/svg+xml"),
                _ => core.Environment.CreateWebResourceResponse(null, 403, "Blocked", ""),
            };
            if (e.Request.Uri is not (Page or Drawing)) Refused.Add(e.Request.Uri);
        };
        core.NavigationStarting += (_, e) => e.Cancel = e.Uri != Page;
        core.FrameNavigationStarting += static (_, e) => e.Cancel = true;
        core.NewWindowRequested += static (_, e) => e.Handled = true;
        core.PermissionRequested += static (_, e) => e.State = CoreWebView2PermissionState.Deny;
        core.DownloadStarting += static (_, e) => e.Cancel = true;
        // (with the image loaded, or found to be none)
        core.NavigationCompleted += (_, e) => loaded.TrySetResult(e.IsSuccess);
        core.ProcessFailed += (_, _) => loaded.TrySetResult(false);
    }

    private static CoreWebView2WebResourceResponse Answer(CoreWebView2 core, byte[] bytes, string type) =>
        core.Environment.CreateWebResourceResponse(new MemoryStream(bytes, writable: false), 200, "OK", $"Content-Type: {type}\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff");
}
