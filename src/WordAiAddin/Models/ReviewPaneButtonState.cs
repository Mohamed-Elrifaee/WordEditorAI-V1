namespace WordAiAddin.Models;

public sealed class ReviewPaneButtonState
{
    public bool ReplaceSelectionEnabled { get; set; }

    public bool InsertBelowEnabled { get; set; }

    public bool CopyEnabled { get; set; }

    public bool OpenInNewDocumentEnabled { get; set; }

    public bool RetryEnabled { get; set; }

    public bool CancelEnabled { get; set; }
}
