using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxEditBox.Core.Model;

namespace DocxEditBox.Core.Io;

/// <summary>
/// Writes a <see cref="DocumentModel"/> as .docx. If the model came from a .docx, a copy of that package is patched:
/// untouched blocks are written back from their original XML, so headers, footers, comments, numbering, theme, etc. survive.
/// </summary>
public static class DocxWriter
{
    public static void Write(DocumentModel model, Stream output)
    {
        using var ms = new MemoryStream();
        if (model.OriginalPackage != null) { ms.Write(model.OriginalPackage); ms.Position = 0; }

        WordprocessingDocument doc = model.OriginalPackage != null
            ? WordprocessingDocument.Open(ms, true)
            : WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true);

        using (doc)
        {
            var main = doc.MainDocumentPart ?? doc.AddMainDocumentPart();
            main.Document ??= new Document();
            if (model.OriginalPackage == null) AddModernDefaults(main);
            var body = main.Document.Body ??= new Body();

            var sectPr = body.Elements<SectionProperties>().LastOrDefault()?.CloneNode(true);
            body.RemoveAllChildren();

            foreach (var block in model.Blocks)
            {
                switch (block)
                {
                    case DocParagraph p when !p.Dirty && p.Source is OpenXmlElement src:
                        body.Append(src.CloneNode(true)); break;
                    case DocParagraph p:
                        body.Append(BuildParagraph(p)); break;
                    case OpaqueBlock o when o.Source is OpenXmlElement src:
                        body.Append(src.CloneNode(true)); break;
                }
            }
            if (sectPr != null) body.Append(sectPr);
            main.Document.Save();
        }

        ms.Position = 0;
        ms.CopyTo(output);
    }

    /// <summary>
    /// For documents created from scratch: without a compatibilityMode setting Word treats the file as made by an older
    /// version ("Compatibility Mode"). Also writes a Normal style and Word's current default font and spacing.
    /// </summary>
    private static void AddModernDefaults(MainDocumentPart main)
    {
        if (main.DocumentSettingsPart == null)
        {
            var settings = main.AddNewPart<DocumentSettingsPart>();
            settings.Settings = new Settings(
                new Compatibility(
                    new CompatibilitySetting
                    {
                        Name = CompatSettingNameValues.CompatibilityMode,
                        Uri = "http://schemas.microsoft.com/office/word",
                        Val = "15",
                    }));
            settings.Settings.Save();
        }

        if (main.StyleDefinitionsPart == null)
        {
            var part = main.AddNewPart<StyleDefinitionsPart>();
            part.Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(
                        new RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", EastAsia = "Calibri", ComplexScript = "Calibri" },
                        new FontSize { Val = "22" },
                        new FontSizeComplexScript { Val = "22" })),
                    new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(
                        new SpacingBetweenLines { After = "160", Line = "259", LineRule = LineSpacingRuleValues.Auto }))),
                new Style(new StyleName { Val = "Normal" }, new PrimaryStyle())
                {
                    Type = StyleValues.Paragraph,
                    StyleId = "Normal",
                    Default = true,
                });
            part.Styles.Save();
        }
    }

    // ---- paragraphs ------------------------------------------------------------------------

    private static Paragraph BuildParagraph(DocParagraph p)
    {
        var para = new Paragraph();
        var pPr = BuildParagraphProperties(p);
        if (pPr != null) para.Append(pPr);

        foreach (var run in p.Runs)
        {
            if (run.Opaque is OpenXmlElement o) { para.Append(o.CloneNode(true)); continue; }
            para.Append(BuildRun(run));
        }
        return para;
    }

    private static ParagraphProperties? BuildParagraphProperties(DocParagraph p)
    {
        var pPr = p.RawProperties is OpenXmlElement raw ? (ParagraphProperties)raw.CloneNode(true) : new ParagraphProperties();
        var f = p.Format;

        if (f.StyleId != null) Replace(pPr, new ParagraphStyleId { Val = f.StyleId });
        if (f.Alignment is ParagraphAlignment a)
            Replace(pPr, new Justification { Val = a switch
            {
                ParagraphAlignment.Center => JustificationValues.Center,
                ParagraphAlignment.Right => JustificationValues.Right,
                ParagraphAlignment.Justify => JustificationValues.Both,
                _ => JustificationValues.Left,
            } });

        if (f.SpaceBeforePt != null || f.SpaceAfterPt != null)
        {
            var sp = pPr.GetFirstChild<SpacingBetweenLines>() ?? new SpacingBetweenLines();
            if (f.SpaceBeforePt is double b) sp.Before = Twips(b);
            if (f.SpaceAfterPt is double af) sp.After = Twips(af);
            Replace(pPr, (SpacingBetweenLines)sp.CloneNode(true));
        }

        if (f.LeftIndentPt != null || f.FirstLineIndentPt != null)
        {
            var ind = pPr.GetFirstChild<Indentation>() ?? new Indentation();
            if (f.LeftIndentPt is double l) { ind.Left = Twips(l); ind.Start = null; }
            if (f.FirstLineIndentPt is double fl)
            {
                ind.FirstLine = null; ind.Hanging = null;
                if (fl >= 0) ind.FirstLine = Twips(fl); else ind.Hanging = Twips(-fl);
            }
            Replace(pPr, (Indentation)ind.CloneNode(true));
        }

        SortChildren(pPr, ParagraphOrder);
        return pPr.HasChildren || pPr.HasAttributes ? pPr : null;
    }

    // ---- runs ------------------------------------------------------------------------------

    private static Run BuildRun(DocRun r)
    {
        var run = new Run();
        var rPr = BuildRunProperties(r);
        if (rPr != null) run.Append(rPr);

        var sb = new System.Text.StringBuilder();
        void Flush()
        {
            if (sb.Length == 0) return;
            run.Append(new Text(sb.ToString()) { Space = SpaceProcessingModeValues.Preserve });
            sb.Clear();
        }
        foreach (var ch in r.Text)
        {
            switch (ch)
            {
                case '\t': Flush(); run.Append(new TabChar()); break;
                case '\v': Flush(); run.Append(new Break()); break;
                case '‑': Flush(); run.Append(new NoBreakHyphen()); break;
                default: sb.Append(ch); break;
            }
        }
        Flush();
        return run;
    }

    private static RunProperties? BuildRunProperties(DocRun r)
    {
        var rPr = r.Raw is OpenXmlElement raw ? (RunProperties)raw.CloneNode(true) : new RunProperties();
        var f = r.Format;

        if (f.Bold is bool b) Replace(rPr, new Bold { Val = b });
        if (f.Italic is bool i) Replace(rPr, new Italic { Val = i });
        if (f.Strike is bool s) Replace(rPr, new Strike { Val = s });
        if (f.Underline is bool u) Replace(rPr, new Underline { Val = u ? UnderlineValues.Single : UnderlineValues.None });
        if (f.ColorHex != null) Replace(rPr, new Color { Val = f.ColorHex });
        if (f.FontSizePt is double pt)
        {
            var half = Math.Round(pt * 2).ToString(CultureInfo.InvariantCulture);
            Replace(rPr, new FontSize { Val = half });
            Replace(rPr, new FontSizeComplexScript { Val = half });
        }
        if (f.FontName != null) Replace(rPr, new RunFonts { Ascii = f.FontName, HighAnsi = f.FontName, ComplexScript = f.FontName, EastAsia = f.FontName });

        SortChildren(rPr, RunOrder);
        return rPr.HasChildren ? rPr : null;
    }

    // ---- helpers ---------------------------------------------------------------------------

    private static string Twips(double pt) => Math.Round(pt * 20).ToString(CultureInfo.InvariantCulture);

    /// <summary>Removes any existing child of the same type and appends the new one (order is fixed afterwards by SortChildren).</summary>
    private static void Replace<T>(OpenXmlCompositeElement parent, T element) where T : OpenXmlElement
    {
        foreach (var old in parent.Elements<T>().ToList()) old.Remove();
        parent.Append(element);
    }

    /// <summary>Word is strict about child order in pPr/rPr. Stable-sort children by their schema position.</summary>
    private static void SortChildren(OpenXmlCompositeElement parent, Func<OpenXmlElement, int> rank)
    {
        var kids = parent.ChildElements.Select((e, idx) => (e, idx)).OrderBy(t => rank(t.e)).ThenBy(t => t.idx).Select(t => t.e).ToList();
        foreach (var k in kids) k.Remove();
        foreach (var k in kids) parent.Append(k);
    }

    private static int ParagraphOrder(OpenXmlElement e) => e switch
    {
        ParagraphStyleId => 0, KeepNext => 1, KeepLines => 2, PageBreakBefore => 3, WidowControl => 5,
        NumberingProperties => 6, ParagraphBorders => 8, Shading => 9, Tabs => 10,
        SpacingBetweenLines => 20, Indentation => 21, ContextualSpacing => 22,
        Justification => 30, OutlineLevel => 35,
        ParagraphMarkRunProperties => 90, SectionProperties => 91, ParagraphPropertiesChange => 92,
        _ => 25,
    };

    private static int RunOrder(OpenXmlElement e) => e switch
    {
        RunStyle => 0, RunFonts => 1, Bold => 2, BoldComplexScript => 3, Italic => 4, ItalicComplexScript => 5,
        Caps => 6, SmallCaps => 7, Strike => 8, DoubleStrike => 9,
        Color => 20, Spacing => 21, CharacterScale => 22, Kern => 23, Position => 24,
        FontSize => 25, FontSizeComplexScript => 26, Highlight => 27, Underline => 28,
        TextEffect => 29, Border => 30, Shading => 31, FitText => 32, VerticalTextAlignment => 33,
        _ => 15,
    };
}
