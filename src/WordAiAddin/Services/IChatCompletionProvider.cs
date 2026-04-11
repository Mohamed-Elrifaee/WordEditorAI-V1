using System.Threading;
using System.Threading.Tasks;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public interface IChatCompletionProvider
{
    AiProviderType ProviderType { get; }

    Task<AiResult> TestConnectionAsync(AppSettings settings, string apiKey, CancellationToken cancellationToken);

    Task<AiResult> SendChatCompletionAsync(
        AppSettings settings,
        string apiKey,
        string systemPrompt,
        string userPrompt,
        CancellationToken cancellationToken);
}
