using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Commands for pictures: inserting, colors, looks, cropping, a smaller file; and for films and sounds.
public sealed partial class SlidesView
{
    private void ConnectPictures(RibbonCommands c)
    {
        bool Picture() => PictureHere is not null;
        Open("slides.picture", () => InsertPictures(_services.PickPictures()), () => Front is not null);
        Open("slides.video", () => InsertMedia(true), () => Front is Slide);
        Open("slides.audio", () => InsertMedia(false), () => Front is Slide);
        Open("slides.picture.edit", EditPicture, () => Picture() && _services.EditPicture is not null);
        Open("slides.picture.replace", () => ReplacePicture(_services.PickPictures().FirstOrDefault()), Picture);
        Open("slides.picture.replace.paste", () =>
        {
            if (_services.GetClipboard() is { } d && PictureIn(d) is { } p) ReplacePicture(p);
            else _services.Notify(Labels["picture.none"], false);
        }, Picture);
        Set<double>("slides.picture.brightness", v => Editor.AdjustPicture(PictureHere!.Id, brightness: v / 100), () => Light("bright"), Picture);
        Set<double>("slides.picture.contrast", v => Editor.AdjustPicture(PictureHere!.Id, contrast: v / 100), () => Light("contrast"), Picture);
        Set<double>("slides.picture.transparency", v => Editor.AdjustPicture(PictureHere!.Id, transparency: v / 100), () => BlipHere?.Child("a:alphaModFix") is { } a ? Math.Round(100 - (a.Double("amt") ?? 100000) / 1000) : 0.0, Picture);
        Set<string>("slides.picture.recolor", v => Editor.AdjustPicture(PictureHere!.Id, recolor: v), RecolorHere, Picture);
        Set<string>("slides.picture.style", SetFrame, () => null, Picture);
        Act("slides.picture.style.clear", () => Editor.Group(SlideEditKind.ShapeStyle, () =>
        {
            Editor.SetGeometry("rect");
            Editor.SetLine(LineSpec.None);
            Editor.SetEffects(EffectSpec.None);
        }), Picture);
        Act("slides.picture.reset", () => Editor.ResetPicture(PictureHere!.Id, true), Picture);
        c.Toggle("slides.picture.crop", StartCrop, () => IsCropping, () => CanEdit && Picture());
        Set<string>("slides.picture.crop.shape", v => Editor.SetGeometry(v), () => LookHere?.Preset, Picture);
        Open<string>("slides.picture.crop.ratio", v => CropToRatio(RatioOf(v)), Picture);
        Open("slides.picture.crop.fill", () => CropToFrame(true), Picture);
        Open("slides.picture.crop.fit", () => CropToFrame(false), Picture);
        Open("slides.picture.compress", Compress, () => Editor.Presentation.Slides.Length > 0);
    }

    internal static double RatioOf(string v) => v.Split(':') is [var a, var b] && double.TryParse(a, System.Globalization.CultureInfo.InvariantCulture, out var x) && double.TryParse(b, System.Globalization.CultureInfo.InvariantCulture, out var y) && y > 0 ? x / y : 0;

    private Office.Xml.XElem? BlipHere => PictureHere?.BlipFill?.Child("a:blip");

    private double Light(string what) => Math.Round((BlipHere?.Child("a:lum")?.Double(what) ?? 0) / 1000);

    private string? RecolorHere()
    {
        if (BlipHere is not { } b) return null;
        if (b.Child("a:grayscl") is not null) return "grayscale";
        if (b.Child("a:biLevel") is not null) return "blackwhite";
        if (b.Child("a:duotone") is { } d) return d.Descendant("a:schemeClr")?["val"] is { } v && v.StartsWith("accent", StringComparison.Ordinal) ? v : null;
        return Light("bright") == 70 && Light("contrast") == -70 ? "washout" : "none";
    }

    /// <summary>A ready frame: outline shape, line and effects together, as one step.</summary>
    private void SetFrame(string id)
    {
        if (SlidesLooks.PictureFrames.FirstOrDefault(f => f.Id == id) is not { } f) return;
        Editor.Group(SlideEditKind.ShapeStyle, () =>
        {
            Editor.SetGeometry(f.Preset);
            Editor.SetLine(f.LineWidth > 0 ? new LineSpec { Fill = FillSpec.Of(new ObjectColor(f.Line)), Width = f.LineWidth } : LineSpec.None);
            Editor.SetEffects(EffectSpec.None with { Shadow = f.Shadow ? ShadowOf("bottomRight") : ShadowSpec.None, SoftEdge = f.SoftEdge, Reflection = f.Reflection ? ReflectionOf("half") : ReflectionSpec.None });
        });
    }

    // ───────────── a smaller file ─────────────

    /// <summary>Works out in the background how much smaller the pictures can get, then asks.</summary>
    private async void Compress()
    {
        var made = Document;
        var package = Editor.Package;
        var mine = PictureHere is { } s && Front is { } page && s.ImageRelId is { } id && package.RelById(page.Part, id) is { External: false } rel ? rel.Target : null;
        var smaller = await Task.Run(() => SmallerPictures(made, package));
        if (_disposed || !ReferenceEquals(made, Document)) return;
        if (smaller.Count == 0)
        {
            _services.Notify(Labels["compress.none"], false);
            return;
        }
        long Gain(IEnumerable<string> parts) => parts.Sum(p => smaller.TryGetValue(p, out var x) ? x.Gain : 0);
        var fields = new List<FormField> { new FormNote(Labels.Format("compress.note", SizeText(Gain(smaller.Keys)))) };
        var one = mine is not null && smaller.ContainsKey(mine);
        if (one) fields.Add(new FormChoice("which", Labels["compress.which"], [Labels.Format("compress.this", SizeText(Gain([mine!]))), Labels.Format("compress.all", SizeText(Gain(smaller.Keys)))], 0));
        OpenForm(new FormSpec(Labels["compress.title"], fields, Labels["compress.do"], v => Edit(() => Editor.StoreSmaller(smaller.Where(x => !one || (int)v["which"] == 1 || x.Key == mine).ToDictionary(static x => x.Key, static x => x.Value.Image)))));
    }

    internal static Dictionary<string, (ImageData Image, long Gain)> SmallerPictures(Presentation presentation, Office.Package.OfficePackage package)
    {
        var found = new Dictionary<string, (ImageData, long)>(StringComparer.OrdinalIgnoreCase);
        foreach (var use in PresentationEditor.Pictures(presentation, package))
        {
            if (use.Pixels is null || use.Shown.Width <= 0) continue;
            var old = package.ReadBytes(use.Part);
            if (PictureFile.Prepare(old)?.Shrunk(use.Shown.Width / 12700.0) is { } s && s.Bytes.Length < old.Length * 0.95) found[use.Part] = (new ImageData(s.Bytes, s.Extension) { Size = (s.Width, s.Height) }, old.Length - s.Bytes.Length);
        }
        return found;
    }

    internal string SizeText(long bytes) => bytes < 1024 * 1024 ? $"{Math.Max(1, bytes / 1024)} KB" : (bytes / 1048576.0).ToString("0.#", Labels.Culture) + " MB";
}
