namespace PdfConverter.Services;

public readonly record struct PptColor(byte R, byte G, byte B)
{
    public static readonly PptColor Black = new(0, 0, 0);
    public static readonly PptColor White = new(255, 255, 255);
}

public readonly record struct PptGradientStop(PptColor Color, double Position);

public sealed class PptFill
{
    public PptColor? Color { get; set; }
    public List<PptGradientStop>? GradientStops { get; set; }
    /// <summary>渐变角度（度），0 为从左到右，90 为从上到下（DrawingML 角度制）。</summary>
    public double GradientAngleDeg { get; set; } = 90;

    public bool IsGradient => GradientStops is { Count: >= 2 };

    public static PptFill Solid(PptColor color) => new() { Color = color };
}

public enum PptShapeKind
{
    Rectangle,
    RoundRectangle,
    Ellipse,
    Line,
    Text,
    Picture,
    Table,
    Polygon,
}

public enum PptTextAlign
{
    Left,
    Center,
    Right,
}

public enum PptVerticalAnchor
{
    Top,
    Middle,
    Bottom,
}

public sealed class PptDocument
{
    /// <summary>幻灯片宽度（磅）。1 磅 = 12700 EMU。</summary>
    public double WidthPt { get; set; } = 960;
    public double HeightPt { get; set; } = 540;
    public List<PptSlide> Slides { get; } = new();
    public List<string> Warnings { get; } = new();
}

public sealed class PptSlide
{
    public int Number { get; set; }
    public PptFill? BackgroundFill { get; set; }
    public byte[]? BackgroundImage { get; set; }
    public List<PptShape> Shapes { get; } = new();
    public List<string> Notes { get; } = new();
}

public sealed class PptShape
{
    public PptShapeKind Kind { get; set; }
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public double Rotation { get; set; }
    public bool FlipH { get; set; }
    public bool FlipV { get; set; }
    public PptFill? Fill { get; set; }
    public PptColor? LineColor { get; set; }
    public double LineWidthPt { get; set; } = 1;
    public bool LineDash { get; set; }
    public byte[]? ImageBytes { get; set; }
    public double CropLeft { get; set; }
    public double CropTop { get; set; }
    public double CropRight { get; set; }
    public double CropBottom { get; set; }
    public List<(double X, double Y)>? PolygonPoints { get; set; }
    public double CornerRadiusPt { get; set; }
    public PptTextBody? Text { get; set; }
    public List<double>? ColumnWidthsPt { get; set; }
    public List<PptTableRow>? Rows { get; set; }
    public bool IsTitle { get; set; }
}

public sealed class PptTextBody
{
    public List<PptParagraph> Paragraphs { get; } = new();
    public PptVerticalAnchor Anchor { get; set; } = PptVerticalAnchor.Top;
    public double LeftInsetPt { get; set; } = 7.2;
    public double TopInsetPt { get; set; } = 3.6;
    public double RightInsetPt { get; set; } = 7.2;
    public double BottomInsetPt { get; set; } = 3.6;
    public bool WordWrap { get; set; } = true;
    public double DefaultFontSize { get; set; } = 18;
    public string? DefaultFontFamily { get; set; }
    public PptColor DefaultColor { get; set; } = PptColor.Black;
    public bool DefaultBold { get; set; }
    public bool DefaultItalic { get; set; }
}

public sealed class PptParagraph
{
    public List<PptRun> Runs { get; } = new();
    public PptTextAlign Align { get; set; } = PptTextAlign.Left;
    public int Level { get; set; }
    public bool IsBullet { get; set; }
    public string? BulletChar { get; set; }
    public double MarginLeftPt { get; set; }
    public double IndentPt { get; set; }
    public double SpaceBeforePt { get; set; }
    public double SpaceAfterPt { get; set; }
    public double LineSpacing { get; set; } = 1.0;

    public string Text => string.Concat(Runs.Select(r => r.Text));
    public bool HasText => Runs.Any(r => r.Text.Length > 0 && r.Text != "\n");
}

public sealed class PptRun
{
    public string Text { get; set; } = "";
    public double FontSize { get; set; } = 18;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public PptColor Color { get; set; } = PptColor.Black;
    public string? FontFamily { get; set; }
}

public sealed class PptTableRow
{
    public double HeightPt { get; set; }
    public List<PptTableCell> Cells { get; } = new();
}

public sealed class PptTableCell
{
    public string Text { get; set; } = "";
    public int GridSpan { get; set; } = 1;
    public PptColor? Fill { get; set; }
    public double FontSize { get; set; } = 14;
    public bool Bold { get; set; }
    public PptColor? TextColor { get; set; }
    public PptTextAlign Align { get; set; } = PptTextAlign.Left;
}
