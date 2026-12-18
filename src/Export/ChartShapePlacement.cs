using MacExcelReader.Charts;

namespace MacExcelReader.Export;

// Where the exports place a chart's free text and arrows (spec §16.7), as fractions of the chart area across and down
// from its top left. Excel measures their boxes in twips up from the chart's bottom; a drawing measures down from its
// top. A text fills its box; an arrow runs from the point of its box nearest the tip to the tip.
internal static class ChartShapePlacement
{
    // A text's box: its left, top, right and bottom.
    public static (double Left, double Top, double Right, double Bottom) TextBox(ChartBox area, ChartText text)
    {
        var box = text.Area.Box;
        var (left, bottom) = Fraction(area, box.Left, box.Top);
        var (right, top) = Fraction(area, box.Left + box.Width, box.Top + box.Height);
        return (left, top, right, bottom);
    }

    // An arrow's tail and tip.
    public static ((double X, double Y) Tail, (double X, double Y) Tip) Arrow(ChartBox area, ChartText arrow)
    {
        var box = arrow.Area.Box;
        var tip = arrow.ArrowTip;
        // A damaged file's box can have a negative width or height: its edges are taken in either order.
        int tailX = Math.Clamp((int)tip.X, Math.Min(box.Left, box.Left + box.Width), Math.Max(box.Left, box.Left + box.Width));
        int tailY = Math.Clamp((int)tip.Y, Math.Min(box.Top, box.Top + box.Height), Math.Max(box.Top, box.Top + box.Height));
        return (Fraction(area, tailX, tailY), Fraction(area, tip.X, tip.Y));
    }

    // A point in twips, up from the chart area's bottom left, as fractions of the area across and down.
    private static (double X, double Y) Fraction(ChartBox area, int x, int y)
        => (Math.Clamp((double)(x - area.Left) / area.Width, 0, 1), Math.Clamp(1 - (double)(y - area.Top) / area.Height, 0, 1));
}
