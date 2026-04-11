using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class ChatCompletionService
{
    private readonly Dictionary<AiProviderType, IChatCompletionProvider> _providers;

    public ChatCompletionService(params IChatCompletionProvider[] providers)
    {
        _providers = new Dictionary<AiProviderType, IChatCompletionProvider>();

        foreach (IChatCompletionProvider provider in providers)
        {
            _providers[provider.ProviderType] = provider;
        }
    }

    public Task<AiResult> TestConnectionAsync(AppSettings settings, string apiKey, CancellationToken cancellationToken)
    {
        return ResolveProvider(settings).TestConnectionAsync(settings, apiKey, cancellationToken);
    }

    public Task<AiResult> SendChatCompletionAsync(
        AppSettings settings,
        string apiKey,
        string systemPrompt,
        string userPrompt,
        CancellationToken cancellationToken)
    {
        return ResolveProvider(settings).SendChatCompletionAsync(settings, apiKey, systemPrompt, userPrompt, cancellationToken);
    }

    private IChatCompletionProvider ResolveProvider(AppSettings settings)
    {
        if (!_providers.TryGetValue(settings.Provider, out IChatCompletionProvider provider))
        {
            throw new InvalidOperationException("No chat-completion provider is registered for " + settings.Provider + ".");
        }

        return provider;
    }
}
