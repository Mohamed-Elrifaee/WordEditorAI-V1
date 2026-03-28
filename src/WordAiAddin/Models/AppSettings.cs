using System;
using System.Xml.Serialization;

namespace WordAiAddin.Models;

public sealed class AppSettings
{
    public string OpenRouterBaseUrl { get; set; } = "https://openrouter.ai/api/v1";

    public string ChatCompletionsPath { get; set; } = "/chat/completions";

    public string DefaultModel { get; set; } = string.Empty;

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

    public static AppSettings CreateDefaults()
    {
        return new AppSettings();
    }

    public AppSettings Clone()
    {
        return new AppSettings
        {
            OpenRouterBaseUrl = OpenRouterBaseUrl,
            ChatCompletionsPath = ChatCompletionsPath,
            DefaultModel = DefaultModel,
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
        };
    }
}
