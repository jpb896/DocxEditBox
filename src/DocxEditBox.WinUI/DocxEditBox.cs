using System.Runtime.InteropServices;
using System.Text;
using DocxEditBox.Core.Api;
using DocxEditBox.Core.Model;
using Microsoft.Graphics.Canvas;
using Microsoft.UI;
using Microsoft.Graphics.Canvas.Text;
using Microsoft.Graphics.Canvas.UI.Xaml;
using Microsoft.UI.Input;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using Windows.ApplicationModel.DataTransfer;
using Windows.Foundation;
using Windows.System;
using Windows.UI;
using Windows.UI.Core;
using Microsoft.UI.Text;

namespace DocxEditBox.WinUI;

/// <summary>
/// RichEditBox-style control for .docx. Win2D draws one continuous "page" (no pagination yet).
/// Public surface: <see cref="Document"/>, <see cref="IsReadOnly"/>, <see cref="TextChanged"/>, <see cref="SelectionChanged"/>.
/// Not yet implemented: IME/TSF composition, UI Automation peer, mouse word/line selection, drag and drop.
/// </summary>
public sealed class DocxEditBox : UserControl
{
    private const double PtToDip = 96.0 / 72.0;
    private const double PageWidth = 816;   // 8.5in
    private const double Margin = 96;       // 1in (section margins are not read yet)
    private const double PageTop = 16;

    private sealed class ParaLayout
    {
        public int Block, Start, Length;
        public double Left, Top, Height, Bottom;
        public CanvasTextLayout? Layout;   // null for opaque blocks
        public string? Description;
    }

    private readonly CanvasControl _canvas = new();
    private readonly ScrollViewer _scroll = new();
    private readonly DispatcherTimer _blink = new() { Interval = TimeSpan.FromMilliseconds(530) };
    private readonly List<ParaLayout> _layout = new();
    private bool _layoutDirty = true;
    private bool _caretOn = true;
    private bool _dragging;
    private double? _desiredX;

    public DocxDocument Document { get; } = new();

    public static readonly DependencyProperty IsReadOnlyProperty =
        DependencyProperty.Register(nameof(IsReadOnly), typeof(bool), typeof(DocxEditBox), new PropertyMetadata(false));
    public bool IsReadOnly { get => (bool)GetValue(IsReadOnlyProperty); set => SetValue(IsReadOnlyProperty, value); }

    /// <summary>When true, the control takes keyboard focus as soon as it is loaded.</summary>
    public static readonly DependencyProperty FocusOnLoadProperty =
        DependencyProperty.Register(nameof(FocusOnLoad), typeof(bool), typeof(DocxEditBox), new PropertyMetadata(false));
    public bool FocusOnLoad { get => (bool)GetValue(FocusOnLoadProperty); set => SetValue(FocusOnLoadProperty, value); }

    private bool _focused;

    public event EventHandler? TextChanged;
    public event EventHandler? SelectionChanged;

    public DocxEditBox()
    {
        IsTabStop = true;
        UseSystemFocusVisuals = false;

        // CanvasControl and ScrollViewer are Controls and would take focus away from this control on click
        // (so the caret never showed). Keep focus on DocxEditBox itself.
        _canvas.IsTabStop = false;
        _canvas.AllowFocusOnInteraction = false;
        _scroll.IsTabStop = false;
        _scroll.AllowFocusOnInteraction = false;

        _canvas.ClearColor = Color.FromArgb(255, 225, 225, 225);
        _scroll.Content = _canvas;
        _scroll.HorizontalScrollBarVisibility = ScrollBarVisibility.Auto;
        _scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
        _scroll.HorizontalScrollMode = ScrollMode.Auto;
        _scroll.VerticalScrollMode = ScrollMode.Auto;
        Content = _scroll;

        _canvas.Draw += OnDraw;
        _canvas.SizeChanged += (_, _) => { _layoutDirty = true; _canvas.Invalidate(); };
        _canvas.PointerPressed += OnPointerPressed;
        _canvas.PointerMoved += OnPointerMoved;
        _canvas.PointerReleased += (_, e) => { _dragging = false; _canvas.ReleasePointerCapture(e.Pointer); };
        _canvas.PointerCanceled += (_, _) => _dragging = false;
        _scroll.SizeChanged += (_, _) => { _layoutDirty = true; _canvas.Invalidate(); };

        KeyDown += OnKeyDown;
        GotFocus += (_, _) => { _focused = true; _caretOn = true; _blink.Start(); _canvas.Invalidate(); };
        LostFocus += (_, _) => { _focused = false; _blink.Stop(); _caretOn = false; _canvas.Invalidate(); };
        Loaded += (_, _) =>
        {
            if (FocusOnLoad) DispatcherQueue.TryEnqueue(() => Focus(FocusState.Programmatic));
        };
        _blink.Tick += (_, _) => { _caretOn = !_caretOn; _canvas.Invalidate(); };
        Unloaded += (_, _) => { _blink.Stop(); _canvas.RemoveFromVisualTree(); };

        Document.Changed += (_, _) => { _layoutDirty = true; _canvas.Invalidate(); TextChanged?.Invoke(this, EventArgs.Empty); };
        Document.Selection.SelectionChanged += (_, _) =>
        {
            _caretOn = true; _canvas.Invalidate();
            SelectionChanged?.Invoke(this, EventArgs.Empty);
            DispatcherQueue.TryEnqueue(EnsureCaretVisible);
        };
    }

    // ---- layout ----------------------------------------------------------------------------

    private double PageLeft => Math.Max(16, (_canvas.ActualWidth - PageWidth) / 2);

    private void EnsureLayout()
    {
        if (!_layoutDirty || !_canvas.ReadyToDraw) return;
        foreach (var l in _layout) l.Layout?.Dispose();
        _layout.Clear();

        var model = Document.Model;
        double textW = PageWidth - 2 * Margin;
        double x0 = PageLeft + Margin;
        double y = PageTop + Margin;
        int pos = 0;

        for (int i = 0; i < model.Blocks.Count; i++)
        {
            var block = model.Blocks[i];
            var pl = new ParaLayout { Block = i, Start = pos, Length = block.Length };

            if (block is DocParagraph p)
            {
                var (baseRun, basePara) = model.Styles.Resolve(p.Format.StyleId);
                var pf = basePara.Apply(p.Format);
                var empty = baseRun.Apply(p.EmptyFormat);

                var fmt = new CanvasTextFormat
                {
                    FontFamily = empty.FontName ?? "Calibri",
                    FontSize = (float)((empty.FontSizePt ?? 11) * PtToDip),
                    WordWrapping = CanvasWordWrapping.Wrap,
                };
                double left = (pf.LeftIndentPt ?? 0) * PtToDip;   // first-line / hanging indent not drawn yet
                var tl = new CanvasTextLayout(_canvas, p.Length == 0 ? " " : p.Text, fmt, (float)Math.Max(50, textW - left), 0)
                {
                    HorizontalAlignment = pf.Alignment switch
                    {
                        Core.Model.ParagraphAlignment.Center => CanvasHorizontalAlignment.Center,
                        Core.Model.ParagraphAlignment.Right => CanvasHorizontalAlignment.Right,
                        Core.Model.ParagraphAlignment.Justify => CanvasHorizontalAlignment.Justified,
                        _ => CanvasHorizontalAlignment.Left,
                    },
                };

                int o = 0;
                foreach (var r in p.Runs)
                {
                    if (r.Length == 0) continue;
                    ApplyRun(tl, o, r.Length, baseRun.Apply(r.Format));
                    o += r.Length;
                }

                y += (pf.SpaceBeforePt ?? 0) * PtToDip;
                pl.Layout = tl; pl.Left = x0 + left; pl.Top = y; pl.Height = tl.LayoutBounds.Height;
                y += pl.Height + (pf.SpaceAfterPt ?? 0) * PtToDip;
            }
            else
            {
                pl.Description = (block as OpaqueBlock)?.Description ?? "Unsupported content";
                pl.Left = x0; pl.Top = y; pl.Height = 28;
                y += pl.Height + 6;
            }

            pl.Bottom = y;
            _layout.Add(pl);
            pos += block.Length + 1;
        }

        double height = y + Margin + PageTop;
        _canvas.MinWidth = PageWidth + 32;
        if (Math.Abs(_canvas.Height - height) > 1) _canvas.Height = height;
        _layoutDirty = false;
    }

    private static void ApplyRun(CanvasTextLayout tl, int s, int n, RunFormat f)
    {
        if (f.FontName != null) tl.SetFontFamily(s, n, f.FontName);
        if (f.FontSizePt is double pt) tl.SetFontSize(s, n, (float)(pt * PtToDip));
        if (f.Bold == true) tl.SetFontWeight(s, n, FontWeights.Bold);
        if (f.Italic == true) tl.SetFontStyle(s, n, Windows.UI.Text.FontStyle.Italic);
        if (f.Underline == true) tl.SetUnderline(s, n, true);
        if (f.Strike == true) tl.SetStrikethrough(s, n, true);
        if (f.ColorHex is { Length: 6 } hex)
            tl.SetColor(s, n, Color.FromArgb(255,
                Convert.ToByte(hex[..2], 16), Convert.ToByte(hex[2..4], 16), Convert.ToByte(hex[4..6], 16)));
    }

    // ---- drawing ---------------------------------------------------------------------------

    private void OnDraw(CanvasControl sender, CanvasDrawEventArgs args)
    {
        EnsureLayout();
        var ds = args.DrawingSession;
        var sel = Document.Selection;
        var selColor = Color.FromArgb(90, 0, 120, 215);
        int s0 = sel.StartPosition, s1 = sel.EndPosition;

        double pageH = Math.Max(0, _canvas.Height - 2 * PageTop);
        ds.FillRectangle((float)PageLeft, (float)PageTop, (float)PageWidth, (float)pageH, Colors.White);

        foreach (var pl in _layout)
        {
            if (pl.Layout == null)
            {
                var r = new Rect(pl.Left, pl.Top, PageWidth - 2 * Margin, pl.Height);
                ds.FillRectangle(r, Color.FromArgb(255, 240, 240, 240));
                ds.DrawRectangle(r, Colors.Gray, 1);
                ds.DrawText(pl.Description ?? "", (float)(r.X + 8), (float)(r.Y + 5), Colors.DimGray);
                continue;
            }

            int lo = Math.Max(s0, pl.Start) - pl.Start, hi = Math.Min(s1, pl.Start + pl.Length) - pl.Start;
            if (hi > lo && pl.Length > 0)
                foreach (var region in pl.Layout.GetCharacterRegions(lo, hi - lo))
                    ds.FillRectangle((float)(pl.Left + region.LayoutBounds.X), (float)(pl.Top + region.LayoutBounds.Y),
                        (float)region.LayoutBounds.Width, (float)region.LayoutBounds.Height, selColor);
            if (s1 > pl.Start + pl.Length && s0 <= pl.Start + pl.Length)   // selection includes the paragraph mark
                ds.FillRectangle((float)(pl.Left + (pl.Length == 0 ? 0 : pl.Layout.LayoutBounds.Right)), (float)pl.Top, 6, (float)pl.Height, selColor);

            ds.DrawTextLayout(pl.Layout, (float)pl.Left, (float)pl.Top, Colors.Black);
        }

        if (_caretOn && _focused && sel.IsCaret && _layout.Count > 0)
        {
            var c = CaretRect(sel.ActivePosition);
            ds.FillRectangle((float)c.X, (float)c.Y, 1.5f, (float)c.Height, Colors.Black);
        }
    }

    // ---- geometry --------------------------------------------------------------------------

    private Rect CaretRect(int pos)
    {
        EnsureLayout();
        if (_layout.Count == 0) return new Rect(PageLeft + Margin, PageTop + Margin, 1, 16);
        Document.Model.Locate(pos, out int bi, out int off);
        var pl = _layout[Math.Min(bi, _layout.Count - 1)];
        if (pl.Layout == null) return new Rect(pl.Left, pl.Top, 1, pl.Height);
        if (pl.Length == 0) return new Rect(pl.Left, pl.Top, 1, pl.Layout.LayoutBounds.Height);
        if (off < pl.Length)
        {
            var r = pl.Layout.GetCharacterRegions(off, 1)[0].LayoutBounds;
            return new Rect(pl.Left + r.X, pl.Top + r.Y, 1, r.Height);
        }
        var e = pl.Layout.GetCharacterRegions(pl.Length - 1, 1)[0].LayoutBounds;
        return new Rect(pl.Left + e.Right, pl.Top + e.Y, 1, e.Height);
    }

    private int HitTestDoc(double x, double y)
    {
        EnsureLayout();
        if (_layout.Count == 0 || y < _layout[0].Top) return 0;
        var pl = _layout.FirstOrDefault(l => y < l.Bottom);
        if (pl == null) return Document.Length;
        if (pl.Layout == null) return pl.Start + (x > pl.Left + 100 ? 1 : 0);
        if (pl.Length == 0) return pl.Start;

        pl.Layout.HitTest((float)(x - pl.Left), (float)Math.Clamp(y - pl.Top, 0, Math.Max(0, pl.Height - 1)), out var region);
        int idx = region.CharacterIndex;
        var b = region.LayoutBounds;
        if (x - pl.Left > b.X + b.Width / 2) idx += 1;
        return pl.Start + Math.Clamp(idx, 0, pl.Length);
    }

    private void EnsureCaretVisible()
    {
        if (_layout.Count == 0) return;
        var r = CaretRect(Document.Selection.ActivePosition);
        double top = _scroll.VerticalOffset, vh = _scroll.ViewportHeight;
        if (r.Y < top) _scroll.ChangeView(null, Math.Max(0, r.Y - 20), null);
        else if (vh > 0 && r.Bottom > top + vh) _scroll.ChangeView(null, r.Bottom - vh + 20, null);
    }

    // ---- pointer ---------------------------------------------------------------------------

    private void OnPointerPressed(object sender, PointerRoutedEventArgs e)
    {
        Focus(FocusState.Pointer);
        var pt = e.GetCurrentPoint(_canvas).Position;
        int pos = HitTestDoc(pt.X, pt.Y);
        if (IsDown(VirtualKey.Shift)) Document.Selection.Move(pos, extend: true);
        else Document.Selection.Set(pos, pos);
        _dragging = true; _desiredX = null;
        _canvas.CapturePointer(e.Pointer);
    }

    private void OnPointerMoved(object sender, PointerRoutedEventArgs e)
    {
        if (!_dragging) return;
        var pt = e.GetCurrentPoint(_canvas).Position;
        Document.Selection.Move(HitTestDoc(pt.X, pt.Y), extend: true);
    }

    // ---- keyboard --------------------------------------------------------------------------

    private static bool IsDown(VirtualKey k) =>
        InputKeyboardSource.GetKeyStateForCurrentThread(k).HasFlag(CoreVirtualKeyStates.Down);

    // UIElement.CharacterReceived is unreliable in WinUI 3 desktop apps, so text is produced from KeyDown by asking
    // Win32 what the current keyboard layout would type for this key (handles Shift, CapsLock, AltGr and dead keys).
    // This does not support IME composition (CJK etc.); that needs a CoreTextEditContext implementation.
    private static class Native
    {
        [DllImport("user32.dll")]
        public static extern IntPtr GetKeyboardLayout(uint idThread);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int ToUnicodeEx(uint wVirtKey, uint wScanCode, byte[] lpKeyState,
            [Out] StringBuilder pwszBuff, int cchBuff, uint wFlags, IntPtr dwhkl);
    }

    private static string TranslateKey(KeyRoutedEventArgs e)
    {
        var state = new byte[256];
        if (IsDown(VirtualKey.Shift)) state[0x10] = 0x80;
        if (IsDown(VirtualKey.Control)) state[0x11] = 0x80;
        if (IsDown(VirtualKey.Menu)) state[0x12] = 0x80;
        if (InputKeyboardSource.GetKeyStateForCurrentThread(VirtualKey.CapitalLock).HasFlag(CoreVirtualKeyStates.Locked))
            state[0x14] = 0x01;

        var sb = new StringBuilder(8);
        int n = Native.ToUnicodeEx((uint)e.Key, e.KeyStatus.ScanCode, state, sb, sb.Capacity, 0, Native.GetKeyboardLayout(0));
        return n > 0 ? sb.ToString(0, n) : "";   // n < 0 is a dead key: the accent combines with the next key
    }

    private async void OnKeyDown(object sender, KeyRoutedEventArgs e)
    {
        bool ctrl = IsDown(VirtualKey.Control), shift = IsDown(VirtualKey.Shift);
        var sel = Document.Selection;
        int active = sel.ActivePosition;
        bool handled = true;
        bool vertical = false;

        void MoveTo(int pos) => sel.Move(pos, shift);

        switch (e.Key)
        {
            case VirtualKey.Left:
                if (!shift && !sel.IsCaret) MoveTo(sel.StartPosition);
                else MoveTo(ctrl ? WordBoundary(active, -1) : active - 1);
                break;
            case VirtualKey.Right:
                if (!shift && !sel.IsCaret) MoveTo(sel.EndPosition);
                else MoveTo(ctrl ? WordBoundary(active, 1) : active + 1);
                break;
            case VirtualKey.Up:
            case VirtualKey.Down:
            case VirtualKey.PageUp:
            case VirtualKey.PageDown:
            {
                vertical = true;
                var r = CaretRect(active);
                _desiredX ??= r.X;
                double step = e.Key is VirtualKey.PageUp or VirtualKey.PageDown ? Math.Max(100, _scroll.ViewportHeight - 40) : r.Height;
                bool up = e.Key is VirtualKey.Up or VirtualKey.PageUp;
                MoveTo(HitTestDoc(_desiredX.Value, up ? r.Y - step + r.Height / 2 : r.Y + step + r.Height / 2));
                break;
            }
            case VirtualKey.Home:
                MoveTo(ctrl ? 0 : HitTestDoc(-100000, CaretRect(active).Y + 2));
                break;
            case VirtualKey.End:
                MoveTo(ctrl ? Document.Length : HitTestDoc(100000, CaretRect(active).Y + 2));
                break;

            case VirtualKey.Back: if (IsReadOnly) return; sel.Delete(-1); break;
            case VirtualKey.Delete: if (IsReadOnly) return; sel.Delete(+1); break;
            case VirtualKey.Enter: if (IsReadOnly) return; sel.SetText("\r"); break;
            case VirtualKey.Tab: if (IsReadOnly) return; sel.SetText("\t"); break;

            case VirtualKey.A when ctrl: sel.SelectAll(); break;
            case VirtualKey.C when ctrl: CopySelection(); break;
            case VirtualKey.X when ctrl: if (IsReadOnly) return; CopySelection(); sel.SetText(""); break;
            case VirtualKey.V when ctrl: if (IsReadOnly) return; await PasteAsync(); break;
            case VirtualKey.Z when ctrl: if (IsReadOnly) return; Document.Undo(); break;
            case VirtualKey.Y when ctrl: if (IsReadOnly) return; Document.Redo(); break;
            case VirtualKey.B when ctrl: if (IsReadOnly) return; sel.ToggleBold(); break;
            case VirtualKey.I when ctrl: if (IsReadOnly) return; sel.ToggleItalic(); break;
            case VirtualKey.U when ctrl: if (IsReadOnly) return; sel.ToggleUnderline(); break;

            default:
                handled = false;
                // Plain typing, or AltGr (reported as Ctrl+Alt). Other Ctrl/Alt combinations are shortcuts, not text.
                if (!IsReadOnly && ctrl == IsDown(VirtualKey.Menu))
                {
                    var text = TranslateKey(e);
                    if (text.Length > 0 && text.All(c => c >= 32 && c != 127))
                    {
                        sel.SetText(text, "type");
                        handled = true;
                    }
                }
                break;
        }

        if (!vertical && handled) _desiredX = null;
        e.Handled = handled;
    }

    private int WordBoundary(int pos, int dir)
    {
        var text = Document.GetText();
        pos = Math.Clamp(pos, 0, text.Length);
        if (dir < 0)
        {
            while (pos > 0 && char.IsWhiteSpace(text[pos - 1])) pos--;
            while (pos > 0 && !char.IsWhiteSpace(text[pos - 1])) pos--;
        }
        else
        {
            while (pos < text.Length && !char.IsWhiteSpace(text[pos])) pos++;
            while (pos < text.Length && char.IsWhiteSpace(text[pos]) && text[pos] != '\r') pos++;
            if (pos < text.Length && text[pos] == '\r' && pos == 0) pos++;
        }
        return pos;
    }

    // ---- clipboard (plain text only for now) -----------------------------------------------

    private void CopySelection()
    {
        var sel = Document.Selection;
        if (sel.IsCaret) return;
        var text = sel.Text.Replace(DocRun.OpaqueChar.ToString(), "").Replace("\r", "\r\n");
        var dp = new DataPackage();
        dp.SetText(text);
        Clipboard.SetContent(dp);
    }

    private async Task PasteAsync()
    {
        var view = Clipboard.GetContent();
        if (!view.Contains(StandardDataFormats.Text)) return;
        var text = await view.GetTextAsync();
        if (!string.IsNullOrEmpty(text)) Document.Selection.SetText(text);
    }
}
