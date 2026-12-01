using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxEditBox.Core.Model;

namespace DocxEditBox.Core.Io;

/// <summary>Reads a .docx package into a <see cref="DocumentModel"/>. Anything not modelled is kept as opaque XML for round-tripping.</summary>
public static class DocxReader
{
    public static void ReadInto(DocumentModel model, Stream input)
    {
        using var ms = new MemoryStream();
        input.CopyTo(ms);
        var bytes = ms.ToArray();

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var main = doc.MainDocumentPart ?? throw new InvalidDataException("Not a valid .docx: missing main document part.");
        var styles = ReadStyles(main.StyleDefinitionsPart?.Styles);

        var blocks = new List<DocBlock>();
        var body = main.Document?.Body;
        if (body != null)
        {
            foreach (var child in body.ChildElements)
            {
                switch (child)
                {
                    case Paragraph p: blocks.Add(ReadParagraph(p)); break;
                    case SectionProperties: break;   // re-attached by the writer from the original package
                    default:
                        blocks.Add(new OpaqueBlock { Description = child.LocalName, Source = child.CloneNode(true) });
                        break;
                }
            }
        }
        model.Load(blocks, styles, bytes);
    }

    // ---- paragraphs and runs ---------------------------------------------------------------

    private static DocParagraph ReadParagraph(Paragraph p)
    {
        var para = new DocParagraph
        {
            Source = p.CloneNode(true),
            Format = ReadParagraphFormat(p.ParagraphProperties),
            RawProperties = p.ParagraphProperties?.CloneNode(true),
            EmptyFormat = ReadRunFormat(p.ParagraphProperties?.ParagraphMarkRunProperties as OpenXmlCompositeElement),
            Dirty = false,
        };

        foreach (var child in p.ChildElements)
        {
            if (child is Run r) ReadRun(r, para);
            else if (child is Hyperlink h) foreach (var hr in h.Elements<Run>()) ReadRun(hr, para);   // wrapper is lost if the paragraph is edited
        }
        return para;
    }

    private static void ReadRun(Run r, DocParagraph para)
    {
        var text = new System.Text.StringBuilder();
        bool opaque = false;
        foreach (var c in r.ChildElements)
        {
            switch (c)
            {
                case RunProperties: break;
                case Text t: text.Append(t.Text); break;
                case TabChar: text.Append('\t'); break;
                case CarriageReturn: text.Append('\v'); break;
                case Break b when b.Type == null || b.Type.Value == BreakValues.TextWrapping: text.Append('\v'); break;
                case NoBreakHyphen: text.Append('‑'); break;
                case SoftHyphen: break;
                default: opaque = true; break;   // Drawing, FieldChar, InstrText, page break, footnote reference, ...
            }
        }
        if (opaque) { para.Runs.Add(new DocRun(r.CloneNode(true))); return; }
        if (text.Length == 0) return;

        var rPr = r.RunProperties;
        para.Runs.Add(new DocRun(text.ToString(), ReadRunFormat(rPr), rPr?.CloneNode(true)));
    }

    // ---- formatting ------------------------------------------------------------------------

    internal static RunFormat ReadRunFormat(OpenXmlCompositeElement? props)
    {
        if (props == null) return new RunFormat();
        // RunProperties, StyleRunProperties, ParagraphMarkRunProperties and RunPropertiesBaseStyle share these children.
        bool? OnOff(OpenXmlElement? e) => e is OnOffType t ? (t.Val?.Value ?? true) : null;

        var fonts = props.GetFirstChild<RunFonts>();
        string? font = fonts?.Ascii?.Value ?? fonts?.HighAnsi?.Value;
        if (font == null && fonts?.AsciiTheme != null)
            font = fonts.AsciiTheme.Value.ToString().StartsWith("Major", StringComparison.OrdinalIgnoreCase) ? "Calibri Light" : "Calibri";   // theme part not parsed yet

        var size = props.GetFirstChild<FontSize>()?.Val?.Value;
        var color = props.GetFirstChild<Color>()?.Val?.Value;
        var ul = props.GetFirstChild<Underline>();

        return new RunFormat
        {
            Bold = OnOff(props.GetFirstChild<Bold>()),
            Italic = OnOff(props.GetFirstChild<Italic>()),
            Strike = OnOff(props.GetFirstChild<Strike>()),
            Underline = ul == null ? null : ul.Val?.Value != UnderlineValues.None,
            FontName = font,
            FontSizePt = double.TryParse(size, NumberStyles.Float, CultureInfo.InvariantCulture, out var half) ? half / 2 : null,
            ColorHex = string.IsNullOrEmpty(color) || color.Equals("auto", StringComparison.OrdinalIgnoreCase) ? null : color,
        };
    }

    internal static ParagraphFormat ReadParagraphFormat(OpenXmlCompositeElement? props)
    {
        if (props == null) return new ParagraphFormat();
        static double? Twips(string? s) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v / 20 : null;

        var jc = props.GetFirstChild<Justification>()?.Val?.Value;
        ParagraphAlignment? align = jc == null ? null
            : jc == JustificationValues.Center ? ParagraphAlignment.Center
            : jc == JustificationValues.Right || jc == JustificationValues.End ? ParagraphAlignment.Right
            : jc == JustificationValues.Both || jc == JustificationValues.Distribute ? ParagraphAlignment.Justify
            : ParagraphAlignment.Left;

        var sp = props.GetFirstChild<SpacingBetweenLines>();
        var ind = props.GetFirstChild<Indentation>();
        double? first = Twips(ind?.FirstLine?.Value);
        if (first == null && Twips(ind?.Hanging?.Value) is double h) first = -h;

        return new ParagraphFormat
        {
            StyleId = props.GetFirstChild<ParagraphStyleId>()?.Val?.Value,
            Alignment = align,
            SpaceBeforePt = Twips(sp?.Before?.Value),
            SpaceAfterPt = Twips(sp?.After?.Value),
            LeftIndentPt = Twips(ind?.Left?.Value ?? ind?.Start?.Value),
            FirstLineIndentPt = first,
        };
    }

    private static StyleSheet ReadStyles(Styles? styles)
    {
        var sheet = new StyleSheet();
        if (styles == null) return sheet;

        var rDef = styles.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle;
        var pDef = styles.DocDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle;
        sheet.DefaultRun = sheet.DefaultRun.Apply(ReadRunFormat(rDef));
        sheet.DefaultPara = sheet.DefaultPara.Apply(ReadParagraphFormat(pDef));

        foreach (var s in styles.Elements<Style>())
        {
            if (s.StyleId?.Value is not string id) continue;
            if (s.Type?.Value != StyleValues.Paragraph) continue;
            sheet.Styles[id] = new StyleDef
            {
                Id = id,
                BasedOn = s.BasedOn?.Val?.Value,
                Run = ReadRunFormat(s.StyleRunProperties),
                Para = ReadParagraphFormat(s.StyleParagraphProperties),
            };
            if (s.Default?.Value == true) sheet.DefaultParagraphStyleId = id;
        }
        return sheet;
    }
}
