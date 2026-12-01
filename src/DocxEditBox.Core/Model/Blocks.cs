namespace DocxEditBox.Core.Model;

/// <summary>Block-level item. Positions: a paragraph is Length chars, blocks are separated by one virtual '\r'.</summary>
public abstract class DocBlock
{
    public abstract int Length { get; }
    /// <summary>Original XML (OpenXmlElement) this block was read from. Reused on save while the block is unmodified.</summary>
    public object? Source { get; set; }
    public bool Dirty { get; set; }
    public abstract DocBlock Clone();
}

/// <summary>Content we keep and round-trip but cannot edit or render yet (tables, content controls, ...). Counts as 1 char.</summary>
public sealed class OpaqueBlock : DocBlock
{
    public string Description { get; init; } = "Unsupported content";
    public override int Length => 1;
    public override DocBlock Clone() => new OpaqueBlock { Description = Description, Source = Source, Dirty = Dirty };
}

public sealed class DocRun
{
    public const char OpaqueChar = '￼';

    public string Text { get; set; }
    public RunFormat Format { get; set; }
    /// <summary>Whole original run (OpenXmlElement) for content we cannot model: drawings, fields, footnote refs. Counts as 1 char.</summary>
    public object? Opaque { get; }
    /// <summary>Original run properties (OpenXml RunProperties), kept so unmodelled formatting survives edits.</summary>
    public object? Raw { get; set; }

    public DocRun(string text, RunFormat format, object? raw = null) { Text = text; Format = format; Raw = raw; }
    public DocRun(object opaque) { Text = OpaqueChar.ToString(); Format = new RunFormat(); Opaque = opaque; }

    public int Length => Text.Length;
    public DocRun Clone() => Opaque != null ? new DocRun(Opaque) : new DocRun(Text, Format, Raw);
}

public sealed class DocParagraph : DocBlock
{
    public List<DocRun> Runs { get; } = new();
    public ParagraphFormat Format { get; set; } = new();
    /// <summary>Format used when the paragraph has no runs (paragraph-mark formatting).</summary>
    public RunFormat EmptyFormat { get; set; } = new();
    /// <summary>Original paragraph properties (OpenXml ParagraphProperties): numbering, tabs, borders, ...</summary>
    public object? RawProperties { get; set; }

    public override int Length { get { int n = 0; foreach (var r in Runs) n += r.Length; return n; } }
    public string Text => string.Concat(Runs.Select(r => r.Text));

    public override DocBlock Clone()
    {
        var p = new DocParagraph { Format = Format, EmptyFormat = EmptyFormat, RawProperties = RawProperties, Source = Source, Dirty = Dirty };
        foreach (var r in Runs) p.Runs.Add(r.Clone());
        return p;
    }

    /// <summary>Makes sure a run boundary exists at <paramref name="offset"/>; returns the index of the run starting there.</summary>
    private int EnsureBoundary(int offset)
    {
        int pos = 0;
        for (int i = 0; i < Runs.Count; i++)
        {
            var r = Runs[i];
            if (offset == pos) return i;
            if (offset < pos + r.Length)   // only text runs can be split; opaque runs are length 1
            {
                int k = offset - pos;
                Runs.Insert(i + 1, new DocRun(r.Text[k..], r.Format, r.Raw));
                r.Text = r.Text[..k];
                return i + 1;
            }
            pos += r.Length;
        }
        return Runs.Count;
    }

    private DocRun? RunBefore(int offset)
    {
        if (Runs.Count == 0) return null;
        int pos = 0;
        foreach (var r in Runs)
        {
            if (offset <= pos + r.Length && offset > pos) return r;
            pos += r.Length;
        }
        return Runs[0];
    }

    /// <summary>Format at a caret position: the character before it, or the first character at offset 0.</summary>
    public RunFormat FormatAt(int offset)
    {
        var r = RunBefore(offset);
        return r == null ? EmptyFormat : (r.Opaque != null ? new RunFormat() : r.Format);
    }

    public void InsertText(int offset, string text, RunFormat? format)
    {
        if (text.Length == 0) return;
        var src = RunBefore(offset);
        var fmt = format ?? (src == null ? EmptyFormat : src.Format);
        int i = EnsureBoundary(offset);
        Runs.Insert(i, new DocRun(text, fmt, src?.Raw));
        Normalize();
        Dirty = true;
    }

    public void Delete(int start, int end)
    {
        if (end <= start) return;
        int i1 = EnsureBoundary(start);
        int i2 = EnsureBoundary(end);
        Runs.RemoveRange(i1, i2 - i1);
        Normalize();
        Dirty = true;
    }

    public void ApplyFormat(int start, int end, RunFormat patch)
    {
        if (end <= start) return;
        int i1 = EnsureBoundary(start);
        int i2 = EnsureBoundary(end);
        for (int i = i1; i < i2; i++)
            if (Runs[i].Opaque == null) Runs[i].Format = Runs[i].Format.Apply(patch);
        Normalize();
        Dirty = true;
    }

    /// <summary>Keeps the head in this paragraph and returns a new paragraph holding everything after <paramref name="offset"/>.</summary>
    public DocParagraph SplitAt(int offset)
    {
        int i = EnsureBoundary(offset);
        var tail = new DocParagraph { Format = Format, EmptyFormat = FormatAt(offset), RawProperties = RawProperties, Dirty = true };
        tail.Runs.AddRange(Runs.Skip(i));
        Runs.RemoveRange(i, Runs.Count - i);
        Dirty = true;
        return tail;
    }

    public void Append(DocParagraph other)
    {
        Runs.AddRange(other.Runs);
        Normalize();
        Dirty = true;
    }

    private void Normalize()
    {
        for (int i = Runs.Count - 1; i >= 0; i--)
        {
            var r = Runs[i];
            if (r.Opaque == null && r.Text.Length == 0) { Runs.RemoveAt(i); continue; }
            if (i > 0)
            {
                var p = Runs[i - 1];
                if (p.Opaque == null && r.Opaque == null && p.Format == r.Format && ReferenceEquals(p.Raw, r.Raw))
                {
                    p.Text += r.Text;
                    Runs.RemoveAt(i);
                }
            }
        }
    }
}
