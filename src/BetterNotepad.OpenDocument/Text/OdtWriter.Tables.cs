using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    private sealed partial class Flow
    {
        private void WriteTable(Table t)
        {
            var props = Styles.ResolveTable(t.Props);
            if (props.Position is { } floating && place == StoryPlace.Body)
            {
                // Word lets text run around a table; here a frame does that
                var inside = new Flow(writer, part, auto, StoryPlace.TextBox, null, depth + 1);
                inside.WriteTable(new Table { Props = t.Props with { Position = null, Style = t.Props.Style }, Grid = t.Grid, Rows = t.Rows }, props with { Position = null });
                inside.Finish();
                var style = auto.Style("graphic", "fr", $"<style:graphic-properties style:wrap=\"parallel\" style:number-wrapped-paragraphs=\"no-limit\" fo:margin-left=\"{TwipsToPt(floating.LeftFromText)}\" fo:margin-right=\"{TwipsToPt(floating.RightFromText)}\" fo:margin-top=\"{TwipsToPt(floating.TopFromText)}\" fo:margin-bottom=\"{TwipsToPt(floating.BottomFromText)}\""
                    + $" style:horizontal-pos=\"{floating.XAlign ?? "from-left"}\" style:horizontal-rel=\"{(floating.HAnchor switch { "page" => "page", "margin" => "page-content", _ => "paragraph" })}\" style:vertical-pos=\"{(floating.YAlign switch { null or "inline" => "from-top", "center" => "middle", var y => y })}\" style:vertical-rel=\"{(floating.VAnchor switch { "page" => "page", "margin" => "page-content", _ => "paragraph" })}\""
                    + " fo:padding=\"0pt\" fo:border=\"none\" draw:fill=\"none\" fo:background-color=\"transparent\" style:flow-with-text=\"false\" loext:may-break-between-pages=\"true\"/>");
                _pending.Append($"<draw:frame draw:style-name=\"{style}\" draw:name=\"Frame{++writer._ids}\" text:anchor-type=\"paragraph\" svg:x=\"{TwipsToPt(floating.X)}\" svg:y=\"{TwipsToPt(floating.Y)}\" svg:width=\"{TwipsToPt(GridOf(t).Sum())}\"><draw:text-box fo:min-height=\"0pt\">{inside.Xml}</draw:text-box></draw:frame>");
                return;
            }
            WriteTable(t, props);
        }

        /// <summary>Widths of the columns: the grid, or what the cells say where it is missing.</summary>
        private static int[] GridOf(Table t)
        {
            var count = Math.Max(1, t.Rows.Length == 0 ? 1 : t.Rows.Max(r => r.Props.GridBefore + r.Props.GridAfter + r.Cells.Sum(c => Math.Max(1, c.Props.Span))));
            var grid = new int[Math.Max(count, Math.Min(t.Grid.Length, 63))];
            for (var i = 0; i < grid.Length; i++) grid[i] = i < t.Grid.Length ? t.Grid[i] : 0;
            if (!grid.Any(g => g <= 0)) return grid;
            foreach (var r in t.Rows)
            {
                var at = r.Props.GridBefore;
                foreach (var c in r.Cells)
                {
                    if (c.Props.Span <= 1 && at < grid.Length && grid[at] <= 0 && c.Props.Width is { Type: "dxa", Value: > 0 } w) grid[at] = w.Value;
                    at += Math.Max(1, c.Props.Span);
                }
            }
            for (var i = 0; i < grid.Length; i++) if (grid[i] <= 0) grid[i] = 1440;
            return grid;
        }

        private void WriteTable(Table t, TableProps props)
        {
            if (t.Rows.All(IsDeleted)) return;
            if (depth > 30) throw new InvalidDataException("The document is nested too deep.");
            if (props.CellSpacing is > 0) writer._losses.Add(LossKind.CellSpacing);
            var grid = GridOf(t);
            var number = ++writer._ids;
            var look = props.Look ?? TableLook.None;
            var heads = StyleSheet.HeadRows(t, look);
            var modern = writer._document.Settings.Compatibility >= 15;
            var margin = (props.Indent ?? 0) / 20.0 - (modern || props.Align is ParaAlign.Center or ParaAlign.Right || depth > 0 && place != StoryPlace.Body ? 0 : (props.CellMargins?.Left ?? 108) / 20.0);
            var more = "";
            if (_master is not null)
            {
                more = $" style:master-page-name=\"{A(_master)}\"";
                margin += 0;
            }
            var numbering = _master is null ? "" : $" style:page-number=\"{(_pageNumber is { } n ? N(n) : "auto")}\"";
            var breaks = _master is null && _break == "page" ? " fo:break-before=\"page\"" : "";
            (_master, _pageNumber, _break) = (null, null, null);
            var align = props.Align switch { ParaAlign.Center => "center", ParaAlign.Right => "right", _ => "left" };
            var relative = props.Width is { Type: "pct", Value: > 0 } pct ? $" style:rel-width=\"{N(pct.Value / 50.0)}%\"" : "";
            var style = auto.Style("table", "Table", $"<style:table-properties style:width=\"{TwipsToPt(grid.Sum())}\"{relative}{(align == "left" ? $" fo:margin-left=\"{Pt(margin)}\"" : "")} table:align=\"{align}\" table:border-model=\"{(props.CellSpacing is > 0 ? "separating" : "collapsing")}\"{breaks}{numbering}{(props.RightToLeft == true ? " style:writing-mode=\"rl-tb\"" : "")}/>", more);
            // a name that came with the table; other titles are written as it is called
            var name = props.Extra is { } extra && System.Text.RegularExpressions.Regex.Match(extra, "<w:tblCaption\\b[^>]*w:val=\"([^\"]*)\"") is { Success: true } caption && writer._tableNames.Add(caption.Groups[1].Value) ? caption.Groups[1].Value : $"Table{number}";
            _xml.Append($"<table:table table:name=\"{name}\" table:style-name=\"{style}\">");
            for (var i = 0; i < grid.Length;)
            {
                var same = 1;
                while (i + same < grid.Length && grid[i + same] == grid[i]) same++;
                _xml.Append($"<table:table-column table:style-name=\"{auto.Style("table-column", "Col", $"<style:table-column-properties style:column-width=\"{TwipsToPt(grid[i])}\"/>")}\"{(same > 1 ? $" table:number-columns-repeated=\"{same}\"" : "")}/>");
                i += same;
            }
            var repeated = 0;
            while (repeated < t.Rows.Length && t.Rows[repeated].Props.Header == true) repeated++;
            // a table of nothing but heads has none to repeat
            if (repeated == t.Rows.Length) repeated = 0;
            if (repeated > 0) _xml.Append("<table:table-header-rows>");
            for (var r = 0; r < t.Rows.Length; r++)
            {
                if (r == repeated && repeated > 0) _xml.Append("</table:table-header-rows>");
                // a deleted row does not show; that it was deleted is among the losses
                if (IsDeleted(t.Rows[r])) writer._losses.Add(LossKind.TrackedChanges);
                else Row(t, props, r, grid, look, heads);
            }
            _xml.Append("</table:table>");
        }

        private static bool IsDeleted(TableRow r) => r.Props.Extra?.Contains("<w:del ", StringComparison.Ordinal) == true;

        private static string N(double v) => OdfUnits.N(v);

        private void Row(Table t, TableProps props, int r, int[] grid, TableLook look, int heads)
        {
            var row = t.Rows[r];
            var p = row.Props;
            if (p.Extra is { } extra && (extra.Contains("<w:ins ", StringComparison.Ordinal) || extra.Contains("<w:del ", StringComparison.Ordinal))) writer._losses.Add(LossKind.TrackedChanges);
            var height = p.Height is > 0 and var h ? p.HeightRule == LineRule.Exact ? $" style:row-height=\"{TwipsToPt(h)}\" style:use-optimal-row-height=\"false\"" : $" style:min-row-height=\"{TwipsToPt(h)}\"" : "";
            var style = auto.Style("table-row", "Row", $"<style:table-row-properties{height} fo:keep-together=\"{(p.CantSplit == true ? "always" : "auto")}\"/>");
            _xml.Append($"<table:table-row table:style-name=\"{style}\">");
            var table = p.TableOverride is { } own ? props.With(own) : props;
            var at = 0;
            void Nothing(int count)
            {
                if (count <= 0) return;
                var bare = auto.Style("table-cell", "Cell", "<style:table-cell-properties fo:padding=\"0pt\" fo:border=\"none\"/>");
                for (; count > 0 && at < grid.Length; count--, at++) _xml.Append($"<table:table-cell table:style-name=\"{bare}\"><text:p/></table:table-cell>");
            }
            Nothing(p.GridBefore);
            for (var index = 0; index < row.Cells.Length; index++)
            {
                var c = row.Cells[index];
                if (at >= grid.Length) break;
                var span = Math.Clamp(c.Props.Span, 1, grid.Length - at);
                if (c.Props.Merge == VerticalMerge.Continue && HasStart(t, r, at))
                {
                    for (var i = 0; i < span; i++) _xml.Append("<table:covered-table-cell/>");
                    at += span;
                    continue;
                }
                var down = c.Props.Merge == VerticalMerge.None ? 1 : RowsOf(t, r, at);
                var parts = StyleSheet.PartsOf(look, heads, r, t.Rows.Length, index, row.Cells.Length, props.RowBandSize ?? 1, props.ColumnBandSize ?? 1);
                var context = Styles.CellContext(t.Props.Style, parts);
                var cell = context.Cell.With(c.Props);
                _xml.Append($"<table:table-cell table:style-name=\"{CellStyle(t, props, table, cell, look, heads, r, r + down - 1, index)}\"{(span > 1 ? $" table:number-columns-spanned=\"{span}\"" : "")}{(down > 1 ? $" table:number-rows-spanned=\"{down}\"" : "")} office:value-type=\"string\">");
                var plain = context.Para == ParaProps.Empty && context.Run == RunProps.Empty;
                var inside = new Flow(writer, part, auto, place, plain ? null : context, depth + 1) { _nested = true };
                inside.Blocks(c.Blocks);
                inside.Finish();
                _xml.Append(inside.Xml.Length == 0 ? "<text:p/>" : inside.Xml).Append("</table:table-cell>");
                for (var i = 1; i < span; i++) _xml.Append("<table:covered-table-cell/>");
                at += span;
            }
            Nothing(grid.Length - at);
            _xml.Append("</table:table-row>");
        }

        private bool _nested;

        private static TableCell? CellAt(Table t, int row, int column)
        {
            var at = t.Rows[row].Props.GridBefore;
            foreach (var c in t.Rows[row].Cells)
            {
                if (at == column) return c;
                at += Math.Max(1, c.Props.Span);
                if (at > column) return null;
            }
            return null;
        }

        private static bool HasStart(Table t, int row, int column)
        {
            for (var r = row - 1; r >= 0; r--)
                switch (CellAt(t, r, column)?.Props.Merge)
                {
                    case VerticalMerge.Restart: return true;
                    case VerticalMerge.Continue: continue;
                    default: return false;
                }
            return false;
        }

        private static int RowsOf(Table t, int row, int column)
        {
            var n = 1;
            while (row + n < t.Rows.Length && CellAt(t, row + n, column)?.Props.Merge == VerticalMerge.Continue) n++;
            return n;
        }

        /// <summary>
        /// The lines of one cell: those of the table, outside or between cells; over them those of the parts of its style, weakest first, where between two
        /// cells of the same part its inside lines count; over all of them its own.
        /// </summary>
        private (WBorder? Top, WBorder? Bottom, WBorder? Left, WBorder? Right) Lines(Table t, TableProps props, TableLook look, int heads, int r, int c)
        {
            int rows = t.Rows.Length, cells = t.Rows[r].Cells.Length, rowBand = props.RowBandSize ?? 1, columnBand = props.ColumnBandSize ?? 1;
            var own = t.Rows[r].Cells[c].Props.Borders;
            if (props.CellSpacing is > 0) return (own?.Top ?? props.Borders?.InsideH, own?.Bottom ?? props.Borders?.InsideH, own?.Left ?? props.Borders?.InsideV, own?.Right ?? props.Borders?.InsideV);
            var outer = t.Rows[r].Props.TableOverride?.Borders is { } o ? ParaProps.MergeBorders(props.Borders, o) : props.Borders;
            WBorder? top = r == 0 ? outer?.Top : outer?.InsideH, bottom = r == rows - 1 ? outer?.Bottom : outer?.InsideH;
            WBorder? left = c == 0 ? outer?.Left : outer?.InsideV, right = c == cells - 1 ? outer?.Right : outer?.InsideV;
            var chain = Styles.Chain(t.Props.Style ?? Styles.DefaultTableStyle);
            foreach (var part in StyleSheet.PartsOf(look, heads, r, rows, c, cells, rowBand, columnBand))
                foreach (var style in chain)
                {
                    if (style.TableParts?.GetValueOrDefault(part) is not { } p) continue;
                    foreach (var b in new[] { part == TablePart.WholeTable ? null : p.Table.Borders, p.Cell.Borders })
                    {
                        if (b is null) continue;
                        top = (Same(r - 1, c, part) ? b.InsideH : b.Top) ?? top;
                        bottom = (Same(r + 1, c, part) ? b.InsideH : b.Bottom) ?? bottom;
                        left = (Same(r, c - 1, part) ? b.InsideV : b.Left) ?? left;
                        right = (Same(r, c + 1, part) ? b.InsideV : b.Right) ?? right;
                    }
                }
            return (own?.Top ?? top, own?.Bottom ?? bottom, own?.Left ?? left, own?.Right ?? right);

            bool Same(int row, int column, TablePart part)
            {
                if (row < 0 || row >= rows || column < 0 || column >= t.Rows[row].Cells.Length) return false;
                if (part is TablePart.Band1Rows or TablePart.Band2Rows && row != r && rowBand <= 1) return false;
                if (part is TablePart.Band1Columns or TablePart.Band2Columns && column != c && columnBand <= 1) return false;
                return StyleSheet.PartsOf(look, heads, row, rows, column, t.Rows[row].Cells.Length, rowBand, columnBand).Contains(part);
            }
        }

        private static int IndexAt(Table t, int row, int column)
        {
            var at = t.Rows[row].Props.GridBefore;
            for (var i = 0; i < t.Rows[row].Cells.Length; i++)
            {
                if (at == column) return i;
                at += Math.Max(1, t.Rows[row].Cells[i].Props.Span);
            }
            return -1;
        }

        private string CellStyle(Table t, TableProps props, TableProps table, CellProps cell, TableLook look, int heads, int top, int bottom, int index)
        {
            var b = cell.Borders;
            var (up, below, before, after) = Lines(t, props, look, heads, top, index);
            // the lower edge of joined cells is told by the last of them
            if (bottom > top && IndexAt(t, bottom, t.Rows[top].Props.GridBefore + t.Rows[top].Cells.Take(index).Sum(c => Math.Max(1, c.Props.Span))) is >= 0 and var last) below = Lines(t, props, look, heads, bottom, last).Bottom;
            double Room(string side)
            {
                var (own, usual, missing) = side switch
                {
                    "top" => (cell.Margins?.Top, table.CellMargins?.Top, 0), "bottom" => (cell.Margins?.Bottom, table.CellMargins?.Bottom, 0), "left" => (cell.Margins?.Left, table.CellMargins?.Left, 0), _ => (cell.Margins?.Right, table.CellMargins?.Right, 0),
                };
                return (own ?? usual ?? missing) / 20.0;
            }
            var sb = new StringBuilder(writer._look.Borders(up, before, below, after, side => Room(side)));
            if (writer._look.Border(b?.DiagonalDown) is { } falling) sb.Append($" style:diagonal-tl-br=\"{falling}\"");
            if (writer._look.Border(b?.DiagonalUp) is { } rising) sb.Append($" style:diagonal-bl-tr=\"{rising}\"");
            if (writer._look.Ground(cell.Shading ?? table.Shading) is { } ground) sb.Append($" fo:background-color=\"{ground}\"");
            if (cell.VAlign is { } vertical and not CellAlign.Top) sb.Append($" style:vertical-align=\"{(vertical == CellAlign.Center ? "middle" : "bottom")}\"");
            if (cell.NoWrap == true) sb.Append(" fo:wrap-option=\"no-wrap\"");
            if (cell.TextDirection is { } direction) sb.Append(direction.StartsWith("btLr", StringComparison.Ordinal) ? " loext:writing-mode=\"bt-lr\" style:writing-mode=\"bt-lr\"" : direction.StartsWith("tb", StringComparison.Ordinal) ? " style:writing-mode=\"tb-rl\"" : "");
            return auto.Style("table-cell", "Cell", $"<style:table-cell-properties{sb}/>");
        }
    }
}
