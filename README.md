# DocxEditBox

A RichEditBox-style DOCX viewer/editor for WinUI 3 / Windows App SDK, with its own document model, layout and rendering, which allows for feature development flexibility. 

**Status: first scaffold, very early development. Expect things to break.**

## Projects

| Project | Target | Purpose |
|---|---|---|
| `src/DocxEditBox.Core` | net8.0 | Document model, DOCX reader/writer (Open XML SDK, MIT), undo/redo, RichEditBox-style `Document` / `Selection` API. No UI dependencies, so it can be unit-tested anywhere. |
| `src/DocxEditBox.WinUI` | net8.0-windows10.0.19041.0 | `DocxEditBox` control: Win2D layout and drawing, caret, selection, keyboard and pointer input, plain-text clipboard. |
| `samples/DocxEditBox.Sample` | net8.0-windows10.0.19041.0 | Unpackaged WinUI 3 sample app: open/save .docx, undo/redo, bold/italic/underline, alignment, read-only toggle, status bar. References the two projects above. |

## Usage guide

```xml
<local:DocxEditBox x:Name="Editor" />
```

```csharp
Editor.Document.LoadFromFile(path);          // Assuming your file is a .docx (use IsLegacyDoc to detect whether the file is a .doc, if so, then convert first)
Editor.Document.Selection.ToggleBold();
Editor.Document.Selection.ApplyCharacterFormat(new RunFormat { FontSizePt = 14, ColorHex = "C00000" });
Editor.Document.Selection.ApplyParagraphFormat(new ParagraphFormat { Alignment = ParagraphAlignment.Center });
Editor.Document.SaveToFile(outPath);
Editor.TextChanged += ...; Editor.SelectionChanged += ...;
Editor.IsReadOnly = true;                     // Viewer mode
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

Positions are linear character offsets; a paragraph break counts as one character, like in a RichEditBox.

## How it edits

The reader keeps the original package bytes and the original XML of every block. On save, a copy of the package is
patched: unmodified paragraphs and unsupported blocks (tables, content controls, ...) are written back verbatim;
edited paragraphs are rebuilt from the model on top of their original paragraph/run properties. Headers, footers,
comments, numbering, theme, section properties and so on are never touched. Drawings, fields and similar inline
content are kept as opaque one-character objects inside the paragraph.

## Known limitations, as of this development stage

- Rendering: one continuous page (no pagination), 1in margins, no tables (shown as a placeholder block), no images,
  no list numbering, no first-line/hanging indent drawing, no headers/footers.
- Editing: no IME/TSF composition, no UI Automation peer (screen readers), plain-text clipboard only, no mouse
  double/triple-click selection, no drag and drop.
- Styles: only paragraph styles (basedOn chain + docDefaults); theme fonts map to Calibri; no character or table styles.
- Edited paragraphs lose hyperlink wrappers and tracked-change markup; unedited ones keep everything.
- `.doc`: not parsed. Convert to `.docx` first.
- Undo stores whole-document snapshots (capped at 200); fine for modest documents, to be replaced by deltas later.

## AI/LLM usage

Claude Sonnet 5.5 helped massively with the initial creation of this project (the initial push is almost entirely authored by it). 

Any AI/LLM-assisted commits after the initial push commit are clearly marked with an 'Assisted-by' trailer and the LLM used.

Any AI/LLM-authored PRs/contributions are accepted, given that they follow the same rule regarding 'Assisted-by' as my own commits.

## License

This project is licensed under the MIT License.
