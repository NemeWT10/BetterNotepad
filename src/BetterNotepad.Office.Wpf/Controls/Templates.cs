using System.Windows.Controls;
using System.Windows.Markup;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>Reads templates written as XAML in the code. WPF's reader fails now and then when two UI threads use it for the first time together, so they take turns.</summary>
public static class Templates
{
    private static readonly Lock Gate = new();

    public static ControlTemplate Parse(string xaml)
    {
        lock (Gate) return (ControlTemplate)XamlReader.Parse(xaml);
    }
}
