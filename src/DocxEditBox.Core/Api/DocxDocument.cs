using DocxEditBox.Core.Io;
using DocxEditBox.Core.Model;

namespace DocxEditBox.Core.Api;

/// <summary>
/// RichEdit-style document API (modelled on Windows.UI.Text.ITextDocument). Exposed by the control as <c>Document</c>.
/// </summary>
public sealed class DocxDocument
{
    internal DocumentModel Model { get; } = new();

    public DocxDocument()
    {
        Selection = new DocxSelection(this);
        Model.Changed += (_, _) => { Selection.Clamp(); Changed?.Invoke(this, EventArgs.Empty); };
    }

    public DocxSelection Selection { get; }

    /// <summary>Raised after any content or formatting change, including undo/redo and load.</summary>
    public event EventHandler? Changed;

    public bool CanUndo => Model.CanUndo;
    public bool CanRedo => Model.CanRedo;
    public int Length => Model.Length;

    public bool Undo() => Model.Undo();
    public bool Redo() => Model.Redo();

    /// <summary>Plain text; paragraphs are separated by '\r'. Objects we cannot edit appear as U+FFFC.</summary>
    public string GetText() => Model.GetText();
    public string GetRange(int start, int end) => Model.GetText(start, end);

    /// <summary>Replaces the entire content with plain text, dropping the original package (a later save writes a fresh .docx).</summary>
    public void SetText(string text)
    {
        var blocks = new List<DocBlock>();
        foreach (var line in text.Replace("\r\n", "\r").Replace('\n', '\r').Split('\r'))
        {
            var p = new DocParagraph { Dirty = true };
            if (line.Length > 0) p.Runs.Add(new DocRun(line, new RunFormat()));
            blocks.Add(p);
        }
        // Same defaults the writer puts into a new package (8pt after each paragraph), so the editor matches Word.
        var styles = new StyleSheet { DefaultPara = new ParagraphFormat { Alignment = ParagraphAlignment.Left, SpaceBeforePt = 0, SpaceAfterPt = 8, LeftIndentPt = 0, FirstLineIndentPt = 0 } };
        Model.Load(blocks, styles, null);
        Selection.SetRange(0, 0);
    }

    // ---- load / save -----------------------------------------------------------------------

    public void LoadFromStream(Stream stream)
    {
        DocxReader.ReadInto(Model, stream);
        Selection.SetRange(0, 0);
    }

    public void LoadFromFile(string path)
    {
        using var fs = File.OpenRead(path);
        LoadFromStream(fs);
    }

    public void SaveToStream(Stream stream) => DocxWriter.Write(Model, stream);

    public void SaveToFile(string path)
    {
        using var fs = File.Create(path);
        DocxWriter.Write(Model, fs);
    }

    /// <summary>
    /// Legacy .doc is not parsed here. Convert to .docx first (e.g. LibreOffice headless, or a converter you license),
    /// then call <see cref="LoadFromStream"/>.
    /// </summary>
    public static bool IsLegacyDoc(Stream stream)
    {
        var pos = stream.Position;
        Span<byte> magic = stackalloc byte[8];
        int n = stream.Read(magic);
        stream.Position = pos;
        return n == 8 && magic.SequenceEqual(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });
    }
}
