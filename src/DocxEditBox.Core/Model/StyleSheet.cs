namespace DocxEditBox.Core.Model;

public sealed class StyleDef
{
    public required string Id { get; init; }
    public string? BasedOn { get; init; }
    public RunFormat Run { get; init; } = new();
    public ParagraphFormat Para { get; init; } = new();
}

/// <summary>
/// Minimal style cascade: docDefaults, then the basedOn chain of the paragraph style.
/// Character styles, table styles, numbering and theme fonts are not resolved yet.
/// </summary>
public sealed class StyleSheet
{
    public RunFormat DefaultRun { get; set; } = new() { FontName = "Calibri", FontSizePt = 11, ColorHex = "000000" };
    public ParagraphFormat DefaultPara { get; set; } = new() { Alignment = ParagraphAlignment.Left, SpaceBeforePt = 0, SpaceAfterPt = 0, LeftIndentPt = 0, FirstLineIndentPt = 0 };
    public string? DefaultParagraphStyleId { get; set; }
    public Dictionary<string, StyleDef> Styles { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Formatting a paragraph with this style id has before any direct formatting is applied.</summary>
    public (RunFormat Run, ParagraphFormat Para) Resolve(string? styleId)
    {
        var chain = new List<StyleDef>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var id = styleId ?? DefaultParagraphStyleId;
        while (id != null && seen.Add(id) && Styles.TryGetValue(id, out var def))
        {
            chain.Add(def);
            id = def.BasedOn;
        }

        var run = DefaultRun;
        var para = DefaultPara;
        for (int i = chain.Count - 1; i >= 0; i--)   // root first, leaf last
        {
            run = run.Apply(chain[i].Run);
            para = para.Apply(chain[i].Para);
        }
        return (run, para);
    }
}
