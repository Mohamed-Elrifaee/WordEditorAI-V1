namespace WordAiAddin.Models;

public sealed class DocumentContext
{
    public int WindowHandle { get; set; }

    public int SelectionStart { get; set; }

    public int SelectionEnd { get; set; }

    public string DocumentName { get; set; } = string.Empty;

    public string DocumentPath { get; set; } = string.Empty;

    public string SelectedText { get; set; } = string.Empty;

    public string CurrentParagraphText { get; set; } = string.Empty;

    public bool HasSelection { get; set; }

    public bool IsReadOnly { get; set; }

    public bool IsProtected { get; set; }
}
