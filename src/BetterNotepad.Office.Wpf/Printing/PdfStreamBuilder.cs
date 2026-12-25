using System.Text;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>The operators of one content stream (a page or a form) together with the resources they name.</summary>
internal sealed class PdfStreamBuilder
{
    private readonly StringBuilder _ops = new(4096);
    private readonly SortedSet<int> _fonts = [], _xobjects = [], _states = [], _shadings = [];

    public PdfStreamBuilder Op(string op)
    {
        _ops.Append(op).Append('\n');
        return this;
    }

    public PdfStreamBuilder Raw(string s)
    {
        _ops.Append(s);
        return this;
    }

    public void Save() => Op("q");

    public void Restore() => Op("Q");

    public void Concat(Matrix m)
    {
        if (m.IsIdentity) return;
        Op($"{PdfFile.N6(m.M11)} {PdfFile.N6(m.M12)} {PdfFile.N6(m.M21)} {PdfFile.N6(m.M22)} {PdfFile.N(m.OffsetX)} {PdfFile.N(m.OffsetY)} cm");
    }

    public void Rect(Rect r) => Op($"{PdfFile.N(r.X)} {PdfFile.N(r.Y)} {PdfFile.N(r.Width)} {PdfFile.N(r.Height)} re");

    public string Font(int id)
    {
        _fonts.Add(id);
        return "/F" + id;
    }

    public void Do(int id)
    {
        _xobjects.Add(id);
        Op($"/X{id} Do");
    }

    public void State(int id)
    {
        _states.Add(id);
        Op($"/G{id} gs");
    }

    public void Shade(int id)
    {
        _shadings.Add(id);
        Op($"/S{id} sh");
    }

    public byte[] Bytes() => Encoding.Latin1.GetBytes(_ops.ToString());

    public string Resources()
    {
        var sb = new StringBuilder("<<");
        Append(sb, "Font", 'F', _fonts);
        Append(sb, "XObject", 'X', _xobjects);
        Append(sb, "ExtGState", 'G', _states);
        Append(sb, "Shading", 'S', _shadings);
        return sb.Append(">>").ToString();
    }

    private static void Append(StringBuilder sb, string kind, char prefix, SortedSet<int> ids)
    {
        if (ids.Count == 0) return;
        sb.Append('/').Append(kind).Append("<<");
        foreach (var id in ids) sb.Append('/').Append(prefix).Append(id).Append(' ').Append(id).Append(" 0 R");
        sb.Append(">>");
    }
}
