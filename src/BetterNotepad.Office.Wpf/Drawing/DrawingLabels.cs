namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>Words shown where something cannot be drawn, and the names new charts start with. The app fills them from its PL / EN resources.</summary>
public sealed class DrawingLabels
{
    public string LinkedPicture { get; init; } = "Linked picture (not loaded)";
    public string PictureMissing { get; init; } = "Picture missing";
    public string PictureFailed { get; init; } = "Picture cannot be shown";
    public string Unsupported { get; init; } = "Object cannot be shown";
    public string Chart { get; init; } = "Chart";
    public string ChartTitle { get; init; } = "Chart title";
    public string AxisTitle { get; init; } = "Axis title";
    /// <summary>The name of a series that has none; {0} = its number.</summary>
    public string Series { get; init; } = "Series{0}";
    /// <summary>Legend entries of trendlines; {0} = the series.</summary>
    public string LinearTrend { get; init; } = "Linear ({0})";
    public string ExponentialTrend { get; init; } = "Expon. ({0})";
    public string LogarithmicTrend { get; init; } = "Log. ({0})";
    public string PowerTrend { get; init; } = "Power ({0})";
    public string PolynomialTrend { get; init; } = "Poly. ({0})";
    /// <summary>{1} = the number of periods.</summary>
    public string MovingAverage { get; init; } = "{1} per. Mov. Avg. ({0})";

    /// <summary>The three kinds of columns in the legend of a waterfall chart.</summary>
    public string Increase { get; init; } = "Increase";
    public string Decrease { get; init; } = "Decrease";
    public string Total { get; init; } = "Total";

    internal string TrendName(string type) => type switch { "exp" => ExponentialTrend, "log" => LogarithmicTrend, "power" => PowerTrend, "poly" => PolynomialTrend, "movingAvg" => MovingAverage, _ => LinearTrend };
}
