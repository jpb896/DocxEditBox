# DocxEditBox

A RichEditBox-style DOCX viewer/editor for WinUI 3 / Windows App SDK, with its own document model, layout and rendering
(so features like WordArt can be added later). **Status: first scaffold. It has not been compiled or run** (written
without a .NET SDK available), so expect a round of compile fixes, especially around Win2D calls.

## Projects

| Project | Target | Purpose |
|---|---|---|
| `DocxEditBox.Core` | net8.0 | Document model, DOCX reader/writer (Open XML SDK, MIT), undo/redo, RichEdit-style `Document` / `Selection` API. No UI dependencies, so it can be unit-tested anywhere. |
| `DocxEditBox.WinUI` | net8.0-windows10.0.19041.0 | `DocxEditBox` control: Win2D layout and drawing, caret, selection, keyboard and pointer input, plain-text clipboard. |

Create the solution yourself:

```
dotnet new sln -n DocxEditBox
dotnet sln add src/DocxEditBox.Core src/DocxEditBox.WinUI
```

## Usage

```xml
<local:DocxEditBox x:Name="Editor" />
```

```csharp
Editor.Document.LoadFromFile(path);          // .docx (use IsLegacyDoc to detect .doc, convert first)
Editor.Document.Selection.ToggleBold();
Editor.Document.Selection.ApplyCharacterFormat(new RunFormat { FontSizePt = 14, ColorHex = "C00000" });
Editor.Document.Selection.ApplyParagraphFormat(new ParagraphFormat { Alignment = ParagraphAlignment.Center });
Editor.Document.SaveToFile(outPath);
Editor.TextChanged += ...; Editor.SelectionChanged += ...;
Editor.IsReadOnly = true;                     // viewer mode
```

## RichEditBox mapping

| RichEditBox / ITextDocument | DocxEditBox |
|---|---|
| `Document.GetText / SetText` | `Document.GetText() / SetText()` |
| `Document.LoadFromStream / SaveToStream` | `LoadFromStream / SaveToStream` (+ `...File`) |
| `Document.Selection.StartPosition/EndPosition/Text` | same names |
| `Selection.CharacterFormat` / `ParagraphFormat` | `Selection.CharacterFormat` (null member = mixed) / `ParagraphFormat` |
| `Document.Undo / Redo / CanUndo / CanRedo` | same |
| `TextChanged`, `SelectionChanged`, `IsReadOnly` | same |

Positions are linear character offsets; a paragraph break counts as one character, like RichEdit.

## How round-tripping works

The reader keeps the original package bytes and the original XML of every block. On save, a copy of the package is
patched: unmodified paragraphs and unsupported blocks (tables, content controls, ...) are written back verbatim;
edited paragraphs are rebuilt from the model on top of their original paragraph/run properties. Headers, footers,
comments, numbering, theme, section properties and so on are never touched. Drawings, fields and similar inline
content are kept as opaque one-character objects inside the paragraph.

## Known limitations

- Rendering: one continuous page (no pagination), 1in margins, no tables (shown as a placeholder block), no images,
  no list numbering, no first-line/hanging indent drawing, no headers/footers.
- Editing: no IME/TSF composition, no UI Automation peer (screen readers), plain-text clipboard only, no mouse
  double/triple-click selection, no drag and drop.
- Styles: only paragraph styles (basedOn chain + docDefaults); theme fonts map to Calibri; no character or table styles.
- Edited paragraphs lose hyperlink wrappers and tracked-change markup; unedited ones keep everything.
- `.doc`: not parsed. Convert to `.docx` first.
- Undo stores whole-document snapshots (capped at 200); fine for modest documents, to be replaced by deltas later.

## Suggested next steps

1. Get both projects compiling; add a small WinUI test app and an xUnit project for Core (read/write round trip, edit ops).
2. Tables and images (read-only first), then list numbering.
3. Pagination and section page size/margins.
4. TSF/IME support and an `AutomationPeer`.
5. Drawing layer for shapes/WordArt, with the opaque-run mechanism as the hook.
