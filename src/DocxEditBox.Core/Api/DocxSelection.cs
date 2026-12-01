using DocxEditBox.Core.Model;

namespace DocxEditBox.Core.Api;

/// <summary>Selection / caret (modelled on ITextSelection). Positions are linear character offsets; Start == End is a caret.</summary>
public sealed class DocxSelection
{
    private readonly DocxDocument _doc;
    private int _anchor;   // fixed end
    private int _active;   // moving end (the caret)
    private RunFormat? _typing;   // pending format for the next typed text at a caret

    internal DocxSelection(DocxDocument doc) => _doc = doc;

    public int StartPosition => Math.Min(_anchor, _active);
    public int EndPosition => Math.Max(_anchor, _active);
    public int ActivePosition => _active;
    public bool IsCaret => _anchor == _active;
    public string Text => _doc.GetRange(StartPosition, EndPosition);

    public event EventHandler? SelectionChanged;

    public void SetRange(int start, int end) => Set(start, end);

    public void Move(int position, bool extend = false)
    {
        position = Math.Clamp(position, 0, _doc.Length);
        Set(extend ? _anchor : position, position);
    }

    public void SelectAll() => Set(0, _doc.Length);

    internal void Set(int anchor, int active)
    {
        anchor = Math.Clamp(anchor, 0, _doc.Length);
        active = Math.Clamp(active, 0, _doc.Length);
        if (anchor == _anchor && active == _active) return;
        _anchor = anchor; _active = active; _typing = null;
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    internal void Clamp()
    {
        int a = Math.Min(_anchor, _doc.Length), b = Math.Min(_active, _doc.Length);
        if (a != _anchor || b != _active) { _anchor = a; _active = b; SelectionChanged?.Invoke(this, EventArgs.Empty); }
    }

    // ---- text ------------------------------------------------------------------------------

    /// <summary>Replaces the selection with text and leaves a caret after it (like ITextRange.Text = ...).</summary>
    public void SetText(string text, string? coalesceKey = null)
    {
        var fmt = IsCaret ? _typing : null;
        int caret = _doc.Model.Replace(StartPosition, EndPosition, text, fmt, coalesceKey);
        Set(caret, caret);
    }

    public void Delete(int direction)   // -1 = backspace, +1 = delete key
    {
        if (!IsCaret) { SetText(""); return; }
        int s = StartPosition, e = s;
        if (direction < 0) s = Math.Max(0, s - 1); else e = Math.Min(_doc.Length, e + 1);
        if (s == e) return;
        int caret = _doc.Model.Replace(s, e, "", null, "delete");
        Set(caret, caret);
    }

    // ---- formatting ------------------------------------------------------------------------

    public RunFormat CharacterFormat => IsCaret && _typing != null
        ? _doc.Model.GetCharacterFormat(StartPosition, EndPosition).Apply(_typing)
        : _doc.Model.GetCharacterFormat(StartPosition, EndPosition);

    public ParagraphFormat ParagraphFormat => _doc.Model.GetParagraphFormat(_active);

    /// <summary>Applies a character-format patch to the selection, or to the next typed text at a caret.</summary>
    public void ApplyCharacterFormat(RunFormat patch)
    {
        if (IsCaret)
        {
            var current = _doc.Model.GetCharacterFormat(StartPosition, EndPosition);
            _typing = (_typing ?? current).Apply(patch);
        }
        else _doc.Model.ApplyCharacterFormat(StartPosition, EndPosition, patch);
    }

    public void ApplyParagraphFormat(ParagraphFormat patch) => _doc.Model.ApplyParagraphFormat(StartPosition, EndPosition, patch);

    public void ToggleBold() => ApplyCharacterFormat(new RunFormat { Bold = CharacterFormat.Bold != true });
    public void ToggleItalic() => ApplyCharacterFormat(new RunFormat { Italic = CharacterFormat.Italic != true });
    public void ToggleUnderline() => ApplyCharacterFormat(new RunFormat { Underline = CharacterFormat.Underline != true });
}
