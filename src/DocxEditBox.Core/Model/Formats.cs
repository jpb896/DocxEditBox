namespace DocxEditBox.Core.Model;

public enum ParagraphAlignment { Left, Center, Right, Justify }

/// <summary>
/// Character formatting. Every member is nullable: null means "inherit from the style".
/// Used both as stored direct formatting and as a "patch" when applying formatting to a range.
/// </summary>
public sealed record RunFormat
{
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Underline { get; init; }
    public bool? Strike { get; init; }
    public string? FontName { get; init; }
    public double? FontSizePt { get; init; }
    /// <summary>"RRGGBB" hex, no leading '#'.</summary>
    public string? ColorHex { get; init; }

    /// <summary>Returns this format with every non-null member of <paramref name="patch"/> applied on top.</summary>
    public RunFormat Apply(RunFormat patch) => this with
    {
        Bold = patch.Bold ?? Bold,
        Italic = patch.Italic ?? Italic,
        Underline = patch.Underline ?? Underline,
        Strike = patch.Strike ?? Strike,
        FontName = patch.FontName ?? FontName,
        FontSizePt = patch.FontSizePt ?? FontSizePt,
        ColorHex = patch.ColorHex ?? ColorHex,
    };
}

/// <summary>Paragraph formatting. Same "null = inherit" convention as <see cref="RunFormat"/>.</summary>
public sealed record ParagraphFormat
{
    public string? StyleId { get; init; }
    public ParagraphAlignment? Alignment { get; init; }
    public double? SpaceBeforePt { get; init; }
    public double? SpaceAfterPt { get; init; }
    public double? LeftIndentPt { get; init; }
    /// <summary>Positive = first-line indent, negative = hanging indent.</summary>
    public double? FirstLineIndentPt { get; init; }

    public ParagraphFormat Apply(ParagraphFormat patch) => this with
    {
        StyleId = patch.StyleId ?? StyleId,
        Alignment = patch.Alignment ?? Alignment,
        SpaceBeforePt = patch.SpaceBeforePt ?? SpaceBeforePt,
        SpaceAfterPt = patch.SpaceAfterPt ?? SpaceAfterPt,
        LeftIndentPt = patch.LeftIndentPt ?? LeftIndentPt,
        FirstLineIndentPt = patch.FirstLineIndentPt ?? FirstLineIndentPt,
    };
}
