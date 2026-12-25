using System.Text.RegularExpressions;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Nothing is shipped without a case and a description.</summary>
public partial class CoverageTests
{
    [GeneratedRegex(@"([A-Z][A-Z0-9._]*)\(")]
    private static partial Regex Calls();

    [Fact]
    public void EveryFunctionHasACase()
    {
        var used = TruthCases.Written().Select(t => t.Formula).Concat(Asked.Written())
            .SelectMany(t => Calls().Matches(t).Select(m => Parser.StripPrefix(m.Groups[1].Value))).ToHashSet(StringComparer.OrdinalIgnoreCase);
        used.Add("GETPIVOTDATA"); // needs a pivot table: see Pivots.QueryTests
        Assert.Empty(FunctionCatalog.All.Select(f => f.Name).Where(n => !used.Contains(n)).Order());
    }

    [Fact]
    public void EveryFunctionIsDescribedInBothLanguages()
    {
        Assert.Equal(FunctionLibrary.All.Count(f => f.Outside == Outside.No), FunctionCatalog.All.Count);
        Assert.All(FunctionLibrary.All, f => Assert.NotNull(FunctionCatalog.Find(f.Name)));
        Assert.Empty(FunctionLibrary.All.Where(f => f.PolishName.Length == 0).Select(f => f.Name));
        Assert.All(FunctionCatalog.All, f => Assert.True(f.Description.Length > 0 && f.PolishDescription.Length > 0 && f.Parameters.Count == f.PolishParameters.Count, f.Name));
        Assert.Equal(FunctionCatalog.All.Count, FunctionCatalog.All.Select(f => f.PolishName).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.True(FunctionCatalog.All.Count >= 300);
    }

    [Fact]
    public void PolishAndEnglishNamesFindTheSameFunction()
    {
        foreach (var f in FunctionCatalog.All)
        {
            Assert.Equal(f.Name, FunctionCatalog.Find(f.PolishName.ToLowerInvariant())?.Name);
            Assert.Equal(f.Name, FunctionCatalog.Find(f.Name)?.Name);
        }
    }
}
