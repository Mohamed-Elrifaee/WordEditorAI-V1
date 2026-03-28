using System.Net;

namespace WordAiAddin.Models;

public sealed class AiResult
{
    public bool Success { get; set; }

    public string OutputText { get; set; } = string.Empty;

    public string RawResponseSnippet { get; set; } = string.Empty;

    public string ErrorCode { get; set; } = string.Empty;

    public string ErrorMessage { get; set; } = string.Empty;

    public string ModelUsed { get; set; } = string.Empty;

    public string ProviderUsed { get; set; } = string.Empty;

    public HttpStatusCode? StatusCode { get; set; }
}
