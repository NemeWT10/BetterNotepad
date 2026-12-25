using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Protecting the sheet in front, with or without a password, and ending it.</summary>
public sealed partial class WorkbookView
{
    /// <summary>What may be allowed on a protected sheet, in the order and words of Excel.</summary>
    private static readonly (string Id, Func<SheetProtection, bool> Is, Func<SheetProtection, bool, SheetProtection> Set)[] Allowances =
    [
        ("cells", static p => p.FormatCells, static (p, on) => p with { FormatCells = on }), ("columns", static p => p.FormatColumns, static (p, on) => p with { FormatColumns = on }),
        ("rows", static p => p.FormatRows, static (p, on) => p with { FormatRows = on }), ("insertColumns", static p => p.InsertColumns, static (p, on) => p with { InsertColumns = on }),
        ("insertRows", static p => p.InsertRows, static (p, on) => p with { InsertRows = on }), ("links", static p => p.InsertHyperlinks, static (p, on) => p with { InsertHyperlinks = on }),
        ("deleteColumns", static p => p.DeleteColumns, static (p, on) => p with { DeleteColumns = on }), ("deleteRows", static p => p.DeleteRows, static (p, on) => p with { DeleteRows = on }),
        ("sort", static p => p.Sort, static (p, on) => p with { Sort = on }), ("filter", static p => p.AutoFilter, static (p, on) => p with { AutoFilter = on }),
        ("pivots", static p => p.PivotTables, static (p, on) => p with { PivotTables = on }), ("objects", static p => p.Objects, static (p, on) => p with { Objects = on }),
    ];

    public bool IsWorkbookProtected => _book?.Protection is { Structure: true };

    /// <summary>True, and said, when the sheets of a locked workbook would be changed: before anything is asked or opened.</summary>
    private bool RefusesStructure()
    {
        if (!IsWorkbookProtected) return false;
        Say("error.Structure");
        return true;
    }

    private void OpenWorkbookProtection()
    {
        if (_book!.Protection is { Structure: true } now)
        {
            if (!now.HasPassword)
            {
                Try(() => Editor.SetWorkbookProtection(now with { Structure = false }), cells: false);
                return;
            }
            var box = FormFields.Password();
            OpenForm(new FormSpec(_l["protectBook.end"], [new FormCustom("password", _l["protect.password"], box, () => box.Password)], _l["ok"],
                _ => Try(() => Editor.SetWorkbookProtection((now with { Structure = false }).WithPassword(null)), cells: false))
            {
                Check = v => now.Opens((string)v["password"]) switch { true => null, false => _l["protect.wrong"], _ => _l["protect.unknown"] },
            });
            return;
        }
        PasswordBox first = FormFields.Password(), second = FormFields.Password();
        OpenForm(new FormSpec(_l["protectBook"], [new FormNote(_l["protectBook.note"]), new FormCustom("password", _l["protect.optional"], first, () => first.Password), new FormCustom("again", _l["protect.again"], second, () => second.Password)], _l["ok"],
            v => Try(() => Editor.SetWorkbookProtection(((_book!.Protection ?? new WorkbookProtection()) with { Structure = true }).WithPassword((string)v["password"])), cells: false))
        {
            Check = v => (string)v["password"] == (string)v["again"] ? null : _l["protect.differ"],
        });
    }

    public bool IsProtected => Sheet?.Protection is { Enabled: true };

    private void OpenProtection()
    {
        var sheet = Sheet!;
        if (sheet.Protection is { Enabled: true } now)
        {
            if (!now.HasPassword)
            {
                Try(() => Editor.SetProtection(sheet, now with { Enabled = false }));
                return;
            }
            var box = FormFields.Password();
            OpenForm(new FormSpec(_l["protect.end"], [new FormCustom("password", _l["protect.password"], box, () => box.Password)], _l["ok"],
                _ => Try(() => Editor.SetProtection(sheet, (now with { Enabled = false }).WithPassword(null))))
            {
                Check = v => now.Opens((string)v["password"]) switch { true => null, false => _l["protect.wrong"], _ => _l["protect.unknown"] },
            });
            return;
        }
        // what was chosen the last time; objects are only free when somebody says so
        var start = sheet.Protection ?? new SheetProtection { Objects = false, Scenarios = false };
        var list = FormFields.Checks(Allowances.Select(a => (_l["protect." + a.Id], a.Is(start))), 330, 210);
        PasswordBox first = FormFields.Password(), second = FormFields.Password();
        OpenForm(new FormSpec(_l["protect"],
        [
            new FormNote(_l["protect.note"]), new FormCustom("allow", "", list, () => FormFields.Checked(list)) { Wide = true }, new FormCustom("password", _l["protect.optional"], first, () => first.Password),
            new FormCustom("again", _l["protect.again"], second, () => second.Password),
        ], _l["ok"], v => Try(() =>
        {
            var on = (IReadOnlyList<int>)v["allow"];
            var p = start with { Enabled = true };
            for (var i = 0; i < Allowances.Length; i++) p = Allowances[i].Set(p, on.Contains(i));
            Editor.SetProtection(sheet, p.WithPassword((string)v["password"]));
        }))
        {
            Check = v => (string)v["password"] == (string)v["again"] ? null : _l["protect.differ"],
        });
    }
}
