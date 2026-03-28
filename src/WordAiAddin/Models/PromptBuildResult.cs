namespace WordAiAddin.Models;

public sealed class PromptBuildResult
{
    public AiPromptMode PromptMode { get; set; } = AiPromptMode.ImproveWriting;

    public string ActionName { get; set; } = string.Empty;

    public string SystemPrompt { get; set; } = string.Empty;

    public string UserPrompt { get; set; } = string.Empty;
}
