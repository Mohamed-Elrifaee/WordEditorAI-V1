namespace WordAiAddin.Models;

public sealed class AiRequestOptions
{
    public AiPromptMode PromptMode { get; set; } = AiPromptMode.ImproveWriting;
    public string CustomInstruction { get; set; } = string.Empty;
}
