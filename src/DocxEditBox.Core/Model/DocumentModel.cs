namespace DocxEditBox.Core.Model;

/// <summary>
/// The editable document: a list of blocks addressed by linear character positions (like RichEdit/TOM).
/// Paragraph breaks count as one character. All mutations are undoable and raise <see cref="Changed"/>.
/// </summary>
public sealed class DocumentModel
{
    private List<DocBlock> _blocks = new() { new DocParagraph() };
    private readonly Stack<List<DocBlock>> _undo = new();
    private readonly Stack<List<DocBlock>> _redo = new();
    private string? _lastKey;
    private long _lastTick;
    private const int MaxUndo = 200;

    public IReadOnlyList<DocBlock> Blocks => _blocks;
    public StyleSheet Styles { get; set; } = new();
    /// <summary>The package this document was read from; the writer patches a copy of it so unmodelled parts survive.</summary>
    public byte[]? OriginalPackage { get; set; }

    public event EventHandler? Changed;

    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    public int Length
    {
        get { int n = 0; foreach (var b in _blocks) n += b.Length; return n + _blocks.Count - 1; }
    }

    // ---- loading ---------------------------------------------------------------------------

    /// <summary>Replaces the whole content and clears undo history.</summary>
    public void Load(IEnumerable<DocBlock> blocks, StyleSheet styles, byte[]? originalPackage)
    {
        _blocks = blocks.ToList();
        if (_blocks.Count == 0) _blocks.Add(new DocParagraph());
        Styles = styles;
        OriginalPackage = originalPackage;
        _undo.Clear(); _redo.Clear(); _lastKey = null;
        Changed?.Invoke(this, EventArgs.Empty);
    }

    // ---- position mapping ------------------------------------------------------------------

    public int BlockStart(int blockIndex)
    {
        int s = 0;
        for (int i = 0; i < blockIndex; i++) s += _blocks[i].Length + 1;
        return s;
    }

    public void Locate(int pos, out int blockIndex, out int offset)
    {
        pos = Math.Clamp(pos, 0, Length);
        int start = 0;
        for (int i = 0; i < _blocks.Count; i++)
        {
            int len = _blocks[i].Length;
            if (pos <= start + len) { blockIndex = i; offset = pos - start; return; }
            start += len + 1;
        }
        blockIndex = _blocks.Count - 1; offset = _blocks[^1].Length;
    }

    // ---- reading ---------------------------------------------------------------------------

    public string GetText() => GetText(0, Length);

    public string GetText(int start, int end)
    {
        var sb = new System.Text.StringBuilder();
        int bs = 0;
        for (int i = 0; i < _blocks.Count; i++)
        {
            var b = _blocks[i];
            int len = b.Length;
            int lo = Math.Max(start, bs), hi = Math.Min(end, bs + len);
            if (lo < hi)
            {
                var text = b is DocParagraph p ? p.Text : DocRun.OpaqueChar.ToString();
                sb.Append(text, lo - bs, hi - lo);
            }
            if (i < _blocks.Count - 1 && start <= bs + len && end > bs + len) sb.Append('\r');
            bs += len + 1;
        }
        return sb.ToString();
    }

    /// <summary>Character format over a range. Members are null where the range is mixed (like tomUndefined).</summary>
    public RunFormat GetCharacterFormat(int start, int end)
    {
        if (start > end) (start, end) = (end, start);
        Locate(start, out int bi, out int off);
        if (start == end) return _blocks[bi] is DocParagraph p0 ? p0.FormatAt(off) : new RunFormat();

        RunFormat? acc = null;
        int bs = BlockStart(bi);
        for (int i = bi; i < _blocks.Count && bs < end; i++)
        {
            if (_blocks[i] is DocParagraph p)
            {
                int pos = bs;
                foreach (var r in p.Runs)
                {
                    if (r.Opaque == null && pos < end && pos + r.Length > start)
                        acc = acc == null ? r.Format : Intersect(acc, r.Format);
                    pos += r.Length;
                }
            }
            bs += _blocks[i].Length + 1;
        }
        return acc ?? new RunFormat();
    }

    private static RunFormat Intersect(RunFormat a, RunFormat b) => new()
    {
        Bold = a.Bold == b.Bold ? a.Bold : null,
        Italic = a.Italic == b.Italic ? a.Italic : null,
        Underline = a.Underline == b.Underline ? a.Underline : null,
        Strike = a.Strike == b.Strike ? a.Strike : null,
        FontName = a.FontName == b.FontName ? a.FontName : null,
        FontSizePt = a.FontSizePt == b.FontSizePt ? a.FontSizePt : null,
        ColorHex = a.ColorHex == b.ColorHex ? a.ColorHex : null,
    };

    public ParagraphFormat GetParagraphFormat(int pos)
    {
        Locate(pos, out int bi, out _);
        return _blocks[bi] is DocParagraph p ? p.Format : new ParagraphFormat();
    }

    // ---- editing ---------------------------------------------------------------------------

    /// <summary>Replaces [start,end) with text (paragraph breaks allowed). Returns the caret position after the insert.</summary>
    public int Replace(int start, int end, string text, RunFormat? format = null, string? coalesceKey = null)
    {
        text = text.Replace("\r\n", "\r").Replace('\n', '\r');
        start = Math.Clamp(start, 0, Length);
        end = Math.Clamp(end, start, Length);
        Mutate(() =>
        {
            if (end > start) DeleteCore(start, end);
            InsertCore(start, text, format);
        }, coalesceKey);
        return start + text.Length;
    }

    public void ApplyCharacterFormat(int start, int end, RunFormat patch)
    {
        if (start > end) (start, end) = (end, start);
        if (start == end) return;
        Mutate(() =>
        {
            int bs = 0;
            foreach (var b in _blocks)
            {
                if (b is DocParagraph p)
                {
                    int lo = Math.Max(start, bs) - bs, hi = Math.Min(end, bs + p.Length) - bs;
                    if (lo < hi) p.ApplyFormat(lo, hi, patch);
                }
                bs += b.Length + 1;
            }
        });
    }

    public void ApplyParagraphFormat(int start, int end, ParagraphFormat patch)
    {
        if (start > end) (start, end) = (end, start);
        Mutate(() =>
        {
            int bs = 0;
            foreach (var b in _blocks)
            {
                if (b is DocParagraph p && start <= bs + p.Length && end >= bs)
                {
                    p.Format = p.Format.Apply(patch);
                    p.Dirty = true;
                }
                bs += b.Length + 1;
            }
        });
    }

    private void InsertCore(int pos, string text, RunFormat? fmt)
    {
        if (text.Length == 0) return;
        Locate(pos, out int bi, out int off);

        if (_blocks[bi] is not DocParagraph)
        {   // typing next to an opaque block: put the text in a new paragraph beside it
            int at = off == 0 ? bi : bi + 1;
            _blocks.Insert(at, new DocParagraph { Dirty = true });
            bi = at; off = 0;
        }

        var p = (DocParagraph)_blocks[bi];
        var lines = text.Split('\r');
        if (lines.Length == 1) { p.InsertText(off, lines[0], fmt); return; }

        var tail = p.SplitAt(off);
        p.InsertText(p.Length, lines[0], fmt);
        int idx = bi + 1;
        for (int k = 1; k < lines.Length - 1; k++)
        {
            var mid = new DocParagraph { Format = p.Format, EmptyFormat = fmt ?? p.EmptyFormat, Dirty = true };
            mid.InsertText(0, lines[k], fmt);
            _blocks.Insert(idx++, mid);
        }
        tail.InsertText(0, lines[^1], fmt);
        _blocks.Insert(idx, tail);
    }

    private void DeleteCore(int start, int end)
    {
        Locate(start, out int b1, out int o1);
        Locate(end, out int b2, out int o2);

        if (b1 == b2)
        {
            if (_blocks[b1] is DocParagraph p) p.Delete(o1, o2);
            else if (o1 == 0 && o2 >= 1) _blocks.RemoveAt(b1);
            EnsureNonEmpty();
            return;
        }

        bool lastGone = false, firstGone = false;
        if (_blocks[b2] is DocParagraph lp) lp.Delete(0, o2); else if (o2 >= 1) lastGone = true;
        if (_blocks[b1] is DocParagraph fp) fp.Delete(o1, fp.Length); else if (o1 == 0) firstGone = true;

        _blocks.RemoveRange(b1 + 1, b2 - b1 - 1);
        int last = b1 + 1;
        if (lastGone) _blocks.RemoveAt(last);
        else if (!firstGone && _blocks[b1] is DocParagraph f && _blocks[last] is DocParagraph l)
        {
            f.Append(l);
            _blocks.RemoveAt(last);
        }
        if (firstGone) _blocks.RemoveAt(b1);
        EnsureNonEmpty();
    }

    private void EnsureNonEmpty() { if (_blocks.Count == 0) _blocks.Add(new DocParagraph { Dirty = true }); }

    // ---- undo / redo -----------------------------------------------------------------------

    private List<DocBlock> Snapshot() => _blocks.Select(b => b.Clone()).ToList();

    private void Mutate(Action edit, string? coalesceKey = null)
    {
        long now = Environment.TickCount64;
        bool coalesce = coalesceKey != null && coalesceKey == _lastKey && now - _lastTick < 1000 && _undo.Count > 0;
        if (!coalesce)
        {
            _undo.Push(Snapshot());
            if (_undo.Count > MaxUndo) { var keep = _undo.Reverse().Skip(1).ToList(); _undo.Clear(); foreach (var s in keep) _undo.Push(s); }
        }
        _redo.Clear();
        _lastKey = coalesceKey; _lastTick = now;
        edit();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public bool Undo()
    {
        if (_undo.Count == 0) return false;
        _redo.Push(Snapshot());
        _blocks = _undo.Pop();
        _lastKey = null;
        Changed?.Invoke(this, EventArgs.Empty);
        return true;
    }

    public bool Redo()
    {
        if (_redo.Count == 0) return false;
        _undo.Push(Snapshot());
        _blocks = _redo.Pop();
        _lastKey = null;
        Changed?.Invoke(this, EventArgs.Empty);
        return true;
    }
}
