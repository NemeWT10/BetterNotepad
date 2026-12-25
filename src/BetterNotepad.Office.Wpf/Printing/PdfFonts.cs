using System.Buffers.Binary;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// One font of a PDF: collects the glyphs drawn with it (each pair of glyph and text gets its own CID, so that copied text is
/// right) and writes the embedded subset at the end.
/// </summary>
internal sealed class PdfFont
{
    private readonly GlyphTypeface _face;
    private readonly OpenTypeFile? _file;
    private readonly Dictionary<(ushort Glyph, string Text), ushort> _cids = [];
    private readonly List<(ushort Glyph, string Text, double Width)> _used = [(0, "", 0)];
    private readonly bool _cff, _wholeFont;
    private readonly string? _symbolFamily;
    private Dictionary<ushort, string>? _reverse;
    private Dictionary<ushort, ushort[]>? _origins;

    public PdfFont(GlyphTypeface face, int id)
    {
        _face = face;
        Id = id;
        _symbolFamily = face.FamilyNames.Values.FirstOrDefault(n => n is "Symbol" or "Wingdings");
        try
        {
            _file = new OpenTypeFile(face);
        }
        catch (Exception ex) when (ex is IOException or ArgumentException or UnauthorizedAccessException or NotSupportedException or IndexOutOfRangeException)
        {
            return; // outlines only
        }
        var os2 = _file.Table("OS/2");
        var rights = os2.Length >= 10 ? BinaryPrimitives.ReadUInt16BigEndian(os2[8..]) : 0;
        _wholeFont = (rights & 0x100) != 0;
        // "restricted licence" (only when no more permissive bit is set) and "bitmaps only"
        var forbidden = (rights & 0x0E) == 0x02 || (rights & 0x200) != 0;
        // an instance of a variable font cannot be cut out of its file: the file's own outlines are the default instance's
        var instance = !_file.Table("fvar").IsEmpty && os2.Length >= 8 &&
            (face.Weight.ToOpenTypeWeight() != BinaryPrimitives.ReadUInt16BigEndian(os2[4..]) || face.Stretch.ToOpenTypeStretch() != BinaryPrimitives.ReadUInt16BigEndian(os2[6..]));
        IsVariable = !_file.Table("fvar").IsEmpty;
        _cff = !_file.Table("CFF ").IsEmpty;
        Embeddable = !forbidden && !instance && (_cff || !_file.Table("glyf").IsEmpty);
    }

    public int Id { get; }

    public bool IsVariable { get; }

    /// <summary>False: the glyphs have to be drawn as paths; the font then only carries invisible text for searching and copying.</summary>
    public bool Embeddable { get; }

    /// <summary>The CID for a glyph that stands for <paramref name="text"/>, and its natural width in thousandths of the size.</summary>
    public (ushort Cid, double Width) Use(ushort glyph, string text)
    {
        if (!_cids.TryGetValue((glyph, text), out var cid))
        {
            if (_used.Count >= 0xFFFF) return (0, _used[0].Width);
            // readers take these widths as whole numbers: the exact advances are set by the adjustments in the text itself
            var grown = (_face.StyleSimulations & StyleSimulations.BoldSimulation) != 0 ? PdfText.BoldGrowth : 0;
            var width = _face.AdvanceWidths.TryGetValue(glyph, out var w) ? Math.Round((w - grown) * 1000) : 0;
            _cids[(glyph, text)] = cid = (ushort)_used.Count;
            _used.Add((glyph, text, width));
        }
        return (cid, _used[cid].Width);
    }

    /// <summary>A character the glyph stands for, when a run does not say.</summary>
    public string CharacterOf(ushort glyph)
    {
        if (_reverse is null)
        {
            _reverse = [];
            foreach (var (code, g) in _face.CharacterToGlyphMap.OrderBy(p => p.Key))
                _reverse.TryAdd(g, char.ConvertFromUtf32(code is >= 0xD800 and <= 0xDFFF ? 0xFFFD : code));
        }
        return Of(glyph, 0) ?? "\uFFFD";

        string? Of(ushort g, int depth)
        {
            if (_reverse.TryGetValue(g, out var own)) return own;
            _origins ??= _file is null ? [] : GlyphOrigins.Read(_file);
            if (depth > 3 || !_origins.TryGetValue(g, out var parts)) return null;
            var said = "";
            foreach (var p in parts)
            {
                if (Of(p, depth + 1) is not { } s) return null;
                said += s;
            }
            return _reverse[g] = said;
        }
    }

    /// <summary>The text of a glyph for readers: the pictures of symbol fonts get their meaning.</summary>
    public string Readable(string text) => _symbolFamily is null ? text : SymbolText.Readable(_symbolFamily, text);

    public void Write(PdfFile file)
    {
        var glyphs = _used.Select(u => u.Glyph).ToList();
        byte[]? program = null;
        Dictionary<ushort, ushort>? map = null;
        if (Embeddable)
        {
            // some fonts may only be embedded whole: the glyphs nobody drew follow the others
            List<ushort> wanted = _wholeFont ? [.. glyphs, .. Enumerable.Range(0, _face.GlyphCount).Select(g => (ushort)g).Except(glyphs)] : glyphs;
            program = _cff ? CffSubset.Build(_file!.Table("CFF "), wanted, BaseName(), g => _face.GetGlyphOutline(g, 1000, 1000)) : TrueTypeSubset.Build(_file!, wanted, NeedsHinting(), out map);
        }

        var tag = Tag(glyphs);
        var name = "/" + tag + "+" + BaseName();
        var descriptor = file.Reserve();
        var cidFont = file.Reserve();
        var toUnicode = file.Reserve();
        file.Object(Id, $"<</Type/Font/Subtype/Type0/BaseFont{name}/Encoding/Identity-H/DescendantFonts[{cidFont} 0 R]/ToUnicode {toUnicode} 0 R>>");

        var widths = string.Join(' ', _used.Select(u => PdfFile.N(u.Width)));
        var gids = "";
        if (!_cff)
        {
            var data = new byte[_used.Count * 2];
            if (map is not null)
                for (var i = 0; i < _used.Count; i++) BinaryPrimitives.WriteUInt16BigEndian(data.AsSpan(2 * i), map.GetValueOrDefault(_used[i].Glyph));
            var gidMap = file.Reserve();
            file.Stream(gidMap, "", data);
            gids = $"/CIDToGIDMap {gidMap} 0 R";
        }
        file.Object(cidFont, $"<</Type/Font/Subtype/{(_cff ? "CIDFontType0" : "CIDFontType2")}/BaseFont{name}/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>" +
            $"/FontDescriptor {descriptor} 0 R/DW 1000/W[0[{widths}]]{gids}>>");

        var fontFile = "";
        if (program is not null)
        {
            var stream = file.Reserve();
            file.Stream(stream, _cff ? "/Subtype/CIDFontType0C" : $"/Length1 {program.Length}", program);
            fontFile = $"/{(_cff ? "FontFile3" : "FontFile2")} {stream} 0 R";
        }
        file.Object(descriptor, Descriptor(name, fontFile));
        file.Stream(toUnicode, "", ToUnicode());
    }

    /// <summary>A few old East Asian fonts build their glyphs with the hinting programs; without them they fall apart.</summary>
    private bool NeedsHinting() => _face.FamilyNames.Values.Any(n => n.Contains("MingLi", StringComparison.OrdinalIgnoreCase) || n.Contains("DFKai", StringComparison.OrdinalIgnoreCase));

    private string Descriptor(string name, string fontFile)
    {
        double xMin = 0, yMin = -250, xMax = 1000, yMax = 900, ascent = _face.Baseline * 1000, descent = (_face.Height - _face.Baseline) * -1000, angle = 0;
        if (_file is not null)
        {
            var head = _file.Table("head");
            if (head.Length >= 54)
            {
                double em = BinaryPrimitives.ReadUInt16BigEndian(head[18..]) / 1000.0;
                xMin = Math.Floor(BinaryPrimitives.ReadInt16BigEndian(head[36..]) / em);
                yMin = Math.Floor(BinaryPrimitives.ReadInt16BigEndian(head[38..]) / em);
                xMax = Math.Ceiling(BinaryPrimitives.ReadInt16BigEndian(head[40..]) / em);
                yMax = Math.Ceiling(BinaryPrimitives.ReadInt16BigEndian(head[42..]) / em);
            }
            if (_file.Table("post") is { Length: >= 8 } post) angle = BinaryPrimitives.ReadInt32BigEndian(post[4..]) / 65536.0;
        }
        var flags = 4 | (angle != 0 ? 64 : 0);
        return $"<</Type/FontDescriptor/FontName{name}/Flags {flags}/FontBBox[{PdfFile.N(xMin)} {PdfFile.N(yMin)} {PdfFile.N(xMax)} {PdfFile.N(yMax)}]" +
            $"/ItalicAngle {PdfFile.N(angle)}/Ascent {PdfFile.N(ascent)}/Descent {PdfFile.N(descent)}/CapHeight {PdfFile.N(_face.CapsHeight * 1000)}" +
            $"/StemV {(_face.Weight.ToOpenTypeWeight() >= 600 ? 120 : 80)}{fontFile}>>";
    }

    private string BaseName()
    {
        static string First(IDictionary<System.Globalization.CultureInfo, string> names) =>
            names.TryGetValue(System.Globalization.CultureInfo.GetCultureInfo("en-US"), out var n) ? n : names.Values.FirstOrDefault() ?? "";
        var full = First(_face.FamilyNames) + "-" + First(_face.FaceNames);
        var clean = new string([.. full.Where(c => char.IsAsciiLetterOrDigit(c) || c == '-')]).Trim('-');
        return clean.Length == 0 ? "Font" : clean;
    }

    private string Tag(List<ushort> glyphs)
    {
        var bytes = new byte[glyphs.Count * 2];
        for (var i = 0; i < glyphs.Count; i++) BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(2 * i), glyphs[i]);
        var hash = SHA256.HashData(bytes);
        return new string([.. hash.Take(6).Select(b => (char)('A' + b % 26))]);
    }

    private byte[] ToUnicode()
    {
        var sb = new StringBuilder("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo <</Registry(Adobe)/Ordering(UCS)/Supplement 0>> def\n" +
            "/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");
        var entries = Enumerable.Range(1, _used.Count - 1).Where(i => _used[i].Text.Length > 0).ToList();
        foreach (var block in entries.Chunk(100))
        {
            sb.Append(block.Length).Append(" beginbfchar\n");
            foreach (var cid in block)
                sb.Append('<').Append(cid.ToString("X4")).Append("> <").Append(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(_used[cid].Text))).Append(">\n");
            sb.Append("endbfchar\n");
        }
        sb.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        return Encoding.ASCII.GetBytes(sb.ToString());
    }
}
