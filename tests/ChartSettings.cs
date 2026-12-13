using System.Collections;
using System.Reflection;
using MacExcelReader.Charts;

namespace MacExcelReader.Tests;

/// <summary>
/// Describes a chart's settings as lines of <c>path = value</c>, read through its public properties, leaving out what
/// Excel works out when it draws the chart and so changes with the screen: where the axes, labels and texts fall, the
/// chart's and plot area's boxes, the automatic scale's values and the window's place.
/// </summary>
internal static class ChartSettings
{
    // Set while Excel draws: the window and drawing size, each box and position, the axes' places and tick length, the
    // space above the plot, the categories counted, and the code segment Excel copies from memory.
    private static readonly HashSet<string> s_drawn =
    [
        nameof(ChartDocument.WindowTop), nameof(ChartDocument.WindowLeft), nameof(ChartDocument.WindowHeight),
        nameof(ChartDocument.WindowWidth), nameof(ChartDocument.ChartWidth), nameof(ChartDocument.ChartHeight),
        nameof(ChartDocument.CodeSegment), nameof(ChartDocument.NumberFormatSource), nameof(ChartAreaFormat.Box),
        nameof(ChartAxis.TickLabelsAt), nameof(ChartAxis.LineAt), nameof(ChartAxis.TickLength), nameof(Chart.GapAbovePlot),
        nameof(ChartText.HorizontalPosition), nameof(ChartText.ArrowTipHorizontalPosition), "VerticalPosition",
        "ArrowTipVerticalPosition", nameof(Chart.DrawingMargins), nameof(Chart.CategoryCount), nameof(Chart.Excel15CategoryCount),
    ];

    public static List<string> Describe(ChartDocument document)
    {
        var lines = new List<string>();
        Walk(document, "chart", lines, depth: 0);
        if (document.PageSetup is { } setup)
        {
            lines.Add("chart.PageSetup.PrintRecord = " + Convert.ToHexString(setup.PrintRecord));
        }

        return lines;
    }

    private static void Walk(object value, string path, List<string> lines, int depth)
    {
        if (depth > 8)
        {
            return;
        }

        var type = value.GetType();
        if (type.IsPrimitive || type.IsEnum || value is string or decimal or double || type.Namespace != typeof(Chart).Namespace)
        {
            lines.Add($"{path} = {value}");
            return;
        }

        if (value is ChartScale scale)
        {
            // An automatic value is worked out when the chart is drawn.
            lines.Add($"{path}.Logarithmic = {scale.IsLogarithmic}");
            lines.Add($"{path}.Minimum = {(scale.AutomaticMinimum ? "auto" : scale.Minimum)}");
            lines.Add($"{path}.Maximum = {(scale.AutomaticMaximum ? "auto" : scale.Maximum)}");
            lines.Add($"{path}.MajorUnit = {(scale.AutomaticMajorUnit ? "auto" : scale.MajorUnit)}");
            lines.Add($"{path}.MinorUnit = {(scale.AutomaticMinorUnit ? "auto" : scale.MinorUnit)}");
            lines.Add($"{path}.CrossesAt = {(scale.AutomaticCrossesAt ? "auto" : scale.CrossesAt)}");
            return;
        }

        foreach (var property in type.GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            if (property.GetIndexParameters().Length > 0 || property.PropertyType.IsByRefLike || s_drawn.Contains(property.Name))
            {
                continue;
            }

            object? child = property.GetValue(value);
            string childPath = $"{path}.{property.Name}";
            switch (child)
            {
                case null:
                    lines.Add($"{childPath} = null");
                    break;
                case string or not IEnumerable:
                    Walk(child, childPath, lines, depth + 1);
                    break;
                case IEnumerable items:
                {
                    int i = 0;
                    foreach (object? item in items)
                    {
                        if (item is null)
                        {
                            lines.Add($"{childPath}[{i}] = null");
                        }
                        else
                        {
                            Walk(item, $"{childPath}[{i}]", lines, depth + 1);
                        }

                        i++;
                    }

                    lines.Add($"{childPath}.Count = {i}");
                    break;
                }
            }
        }
    }
}
