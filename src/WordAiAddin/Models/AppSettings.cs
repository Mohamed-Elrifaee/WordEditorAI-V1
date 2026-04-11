using System;
using System.Xml.Serialization;

namespace WordAiAddin.Models;

public sealed class AppSettings
{
    public AiProviderType Provider { get; set; } = AiProviderType.OpenRouter;

    public string BaseUrl { get; set; } = "https://openrouter.ai/api/v1";

    public string ChatCompletionsPath { get; set; } = "/chat/completions";

    public string ModelName { get; set; } = string.Empty;

    public int TimeoutSeconds { get; set; } = 60;

    public int MaxInputCharacters { get; set; } = 12000;

    public string HttpReferer { get; set; } = string.Empty;

    public string XTitle { get; set; } = "WordAiAddin";

    public AiPromptMode DefaultMode { get; set; } = AiPromptMode.ImproveWriting;

    public double Temperature { get; set; } = 0.2D;

    public double TopP { get; set; } = 1.0D;

    public int MaxTokens { get; set; }

    public bool DebugLoggingEnabled { get; set; }

    public bool PrivacyNoticeAcknowledged { get; set; }

    [XmlIgnore]
    public bool HasStoredApiKey { get; set; }

    [XmlIgnore]
    public string MaskedApiKey { get; set; } = string.Empty;

    [XmlIgnore]
    public bool HasOpenRouterStoredApiKey { get; set; }

    [XmlIgnore]
    public string MaskedOpenRouterApiKey { get; set; } = string.Empty;

    [XmlIgnore]
    public bool HasLocalStoredApiKey { get; set; }

    [XmlIgnore]
    public string MaskedLocalApiKey { get; set; } = string.Empty;

    [XmlIgnore]
    public string OpenRouterBaseUrl
    {
        get => BaseUrl;
        set => BaseUrl = value;
    }

    [XmlIgnore]
    public string DefaultModel
    {
        get => ModelName;
        set => ModelName = value;
    }

    [XmlIgnore]
    public bool RequiresApiKey => Provider == AiProviderType.OpenRouter;

    [XmlIgnore]
    public bool UsesOpenRouterHeaders => Provider == AiProviderType.OpenRouter;

    public string GetProviderDisplayName()
    {
        return Provider == AiProviderType.Local ? "Local" : "OpenRouter";
    }

    public static AppSettings CreateDefaults()
    {
        return new AppSettings();
    }

    public AppSettings Clone()
    {
        return new AppSettings
        {
            Provider = Provider,
            BaseUrl = BaseUrl,
            ChatCompletionsPath = ChatCompletionsPath,
            ModelName = ModelName,
            TimeoutSeconds = TimeoutSeconds,
            MaxInputCharacters = MaxInputCharacters,
            HttpReferer = HttpReferer,
            XTitle = XTitle,
            DefaultMode = DefaultMode,
            Temperature = Temperature,
            TopP = TopP,
            MaxTokens = MaxTokens,
            DebugLoggingEnabled = DebugLoggingEnabled,
            PrivacyNoticeAcknowledged = PrivacyNoticeAcknowledged,
            HasStoredApiKey = HasStoredApiKey,
            MaskedApiKey = MaskedApiKey,
            HasOpenRouterStoredApiKey = HasOpenRouterStoredApiKey,
            MaskedOpenRouterApiKey = MaskedOpenRouterApiKey,
            HasLocalStoredApiKey = HasLocalStoredApiKey,
            MaskedLocalApiKey = MaskedLocalApiKey,
        };
    }
}
