namespace WordAiAddin.Models;

public sealed class ReviewSessionState
{
    public AiPromptMode PromptMode { get; set; } = AiPromptMode.ImproveWriting;

    public string ActionName { get; set; } = "Review Result";

    public string ModelName { get; set; } = string.Empty;

    public string SourcePreview { get; set; } = string.Empty;

    public string GeneratedPreview { get; set; } = string.Empty;

    public string StatusMessage { get; set; } = string.Empty;

    public string ContextMessage { get; set; } = string.Empty;

    public string SourceDocumentName { get; set; } = string.Empty;

    public string SourceScopeLabel { get; set; } = string.Empty;

    public string LastUpdatedLabel { get; set; } = string.Empty;

    public string CustomInstruction { get; set; } = string.Empty;

    public string LastErrorCode { get; set; } = string.Empty;

    public bool IsBusy { get; set; }

    public bool HasGeneratedResult { get; set; }

    public bool CanRetry { get; set; }

    public bool CanCancel { get; set; }

    public bool CanApplyToSourceContext { get; set; } = true;

    public bool UsesEquationWorkflow { get; set; }

    public DocumentContext? SourceContext { get; set; }
}
