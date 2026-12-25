using System.IO;
using System.Text;
using BetterNotepad.Metadata;

namespace BetterNotepad.Tests;

/// <summary>Properties of Rich Text files: shown, edited, taken out; the text is not touched, byte for byte.</summary>
public sealed class RtfPropertiesTests
{
    private const string Head = @"{\rtf1\ansi\ansicpg1250\deff0{\fonttbl{\f0 Arial;}}{\colortbl;}", Body = @"\pard {\b Jan} pisze \{x\} \'b3{\pict\bin4 {}}\ }\par}";

    private const string Info = @"{\info{\title Umowa \'b3\'b9ki}{\author Jan Wz\'f3r}{\operator Ewa \u380?}{\doccomm uwaga}{\*\company ACME}{\*\manager Szef}{\creatim\yr2026\mo5\dy4\hr10\min20}\version3\edmins65{\nofpages2}}",
        Props = @"{\*\userprops {\propname Klient}\proptype30{\staticval ACME 2}{\propname Liczba}\proptype3{\staticval 5}}", Program = @"{\*\generator Word 16;}", Template = @"{\*\template C:\\Users\\jan\\x.dot}";

    private static byte[] B(string s) => Encoding.Latin1.GetBytes(s);

    private static string S(byte[]? b) => Encoding.Latin1.GetString(b!);

    private static readonly byte[] File = B(Head + Program + Info + Props + Template + Body);

    [Fact]
    public void Are_shown_under_the_names_of_Office_files()
    {
        var r = ContentOps.ReadBytes(File);
        Assert.Equal(MetadataFormat.Rtf, r.Format);
        Assert.Empty(r.Warnings);
        string? Of(string key) => r.Find("office." + key)?.Value;
        Assert.Equal(("Umowa łąki", "Jan Wzór", "Ewa ż", "uwaga", "ACME", "Szef"), (Of("Title"), Of("Author"), Of("LastModifiedBy"), Of("Comments"), Of("Company"), Of("Manager")));
        Assert.Equal(("3", "65", "2", "Word 16", @"C:\Users\jan\x.dot", "ACME 2"), (Of("Revision"), Of("TotalTime"), Of("Pages"), Of("Application"), Of("Template"), Of("custom.Klient")));
        Assert.StartsWith("2026-05-04T10:20:00", Of("Created"));
    }

    [Fact]
    public void Are_taken_out_and_nothing_else()
    {
        var removed = new List<string>();
        Assert.Equal(Head + Body, S(ContentOps.StripBytes(File, StripOptions.Everything, removed)));
        Assert.Equal(["office.app", "office.core", "office.custom", "office.template"], removed.Order(StringComparer.Ordinal));
        Assert.Null(ContentOps.StripBytes(B(Head + Body), StripOptions.Everything, []));
    }

    [Fact]
    public void Can_be_changed_one_by_one()
    {
        var result = new SetResult();
        var file = ContentOps.SetBytes(File, new Dictionary<string, string?>
        {
            ["office.Title"] = @"Aneks {ł}\", ["office.Author"] = "", ["office.Subject"] = "nowy", ["office.Revision"] = "4", ["office.Modified"] = "2026-06-01T08:09:10", ["office.custom.Klient"] = "Żak", ["office.custom.Liczba"] = "6", ["office.Pages"] = "9",
        }, result)!;
        Assert.Equal(("notEditable", "notEditable"), (result.Rejected["office.custom.Liczba"], result.Rejected["office.Pages"]));
        Assert.EndsWith(Body, S(file));
        var r = ContentOps.ReadBytes(file);
        Assert.Equal((@"Aneks {ł}\", "", "nowy", "4", "Żak", "Ewa ż"),
            (r.Find("office.Title")!.Value, r.Find("office.Author")!.Value, r.Find("office.Subject")!.Value, r.Find("office.Revision")!.Value, r.Find("office.custom.Klient")!.Value, r.Find("office.LastModifiedBy")!.Value));
        Assert.StartsWith("2026-06-01T08:09:10", r.Find("office.Modified")!.Value);
    }

    /// <summary>A file without any gets them in front of its text, behind the tables.</summary>
    [Theory]
    [InlineData(Head, Body)]
    [InlineData(@"{\rtf1\ansi ", "tekst}")]
    [InlineData(@"{\rtf1", @"\pard x\par}")]
    public void Can_be_given_to_a_file_without(string head, string body)
    {
        var file = ContentOps.SetBytes(B(head + body), new Dictionary<string, string?> { ["office.Title"] = "T" }, new SetResult());
        Assert.Equal(head + @"{\info{\title\uc1 T}}" + body, S(file));
    }

    [Fact]
    public void Of_damaged_files_do_no_harm()
    {
        var random = new Random(5);
        for (var i = 0; i < 3000; i++)
        {
            var bytes = (byte[])File.Clone();
            for (var n = random.Next(1, 12); n > 0; n--) bytes[random.Next(6, bytes.Length)] = (byte)@"{}\ 1ab"[random.Next(7)];
            if (i % 2 == 0) bytes = bytes[..random.Next(6, bytes.Length)];
            _ = ContentOps.ReadBytes(bytes);
            try
            {
                _ = ContentOps.StripBytes(bytes, StripOptions.Everything, []);
                _ = ContentOps.SetBytes(bytes, new Dictionary<string, string?> { ["office.Author"] = "x" }, new SetResult());
            }
            catch (MetadataException)
            {
                // refused: nothing would have been written
            }
        }
        _ = ContentOps.ReadBytes(B(@"{\rtf1" + new string('{', 500_000)));
    }
}
