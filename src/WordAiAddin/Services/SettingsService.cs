using System;
using System.Globalization;
using System.IO;
using System.Xml.Linq;
using System.Xml.Serialization;
using WordAiAddin.Infrastructure;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class SettingsService
{
    private const string OpenRouterApiKeySecretName = "openrouter-api-key";
    private const string LocalApiKeySecretName = "local-provider-api-key";
    private readonly LoggingService _loggingService;
    private readonly SecureStorage _secureStorage;
    private readonly string _settingsDirectory;
    private readonly string _settingsPath;

    public SettingsService(
        LoggingService loggingService,
        SecureStorage secureStorage,
        string? settingsDirectory = null)
    {
        _loggingService = loggingService;
        _secureStorage = secureStorage;
        _settingsDirectory = ResolveSettingsDirectory(settingsDirectory);
        _settingsPath = Path.Combine(_settingsDirectory, "app-settings.xml");
    }

    public OperationResult<AppSettings> LoadSettings()
    {
        try
        {
            Directory.CreateDirectory(_settingsDirectory);

            AppSettings settings = File.Exists(_settingsPath)
                ? DeserializeSettings()
                : AppSettings.CreateDefaults();

            settings = Sanitize(settings);
            PopulateSecretMetadata(settings);
            _loggingService.SetDebugLoggingEnabled(settings.DebugLoggingEnabled);
            _loggingService.LogInfo(
                string.Format(
                    CultureInfo.InvariantCulture,
                    "Settings loaded. Provider={0}; BaseUrl={1}; ModelConfigured={2}; ApiKeyConfigured={3}; TimeoutSeconds={4}; MaxInputCharacters={5}; DebugLogging={6}; PrivacyNoticeAcknowledged={7}.",
                    settings.GetProviderDisplayName(),
                    settings.BaseUrl,
                    !string.IsNullOrWhiteSpace(settings.ModelName),
                    settings.HasStoredApiKey,
                    settings.TimeoutSeconds,
                    settings.MaxInputCharacters,
                    settings.DebugLoggingEnabled,
                    settings.PrivacyNoticeAcknowledged));

            return CreateSuccess(settings, "Settings loaded.");
        }
        catch (Exception exception)
        {
            _loggingService.LogError("Failed to load settings.", exception);
            return CreateFailure<AppSettings>("The settings could not be loaded. Reset them to defaults and try again.");
        }
    }

    public OperationResult SaveSettings(AppSettings candidate, string? newApiKey, bool replaceStoredApiKey)
    {
        AppSettings settings = Sanitize(candidate);
        bool hasExistingApiKey = HasStoredApiKey(settings.Provider);
        bool apiKeyWillExist = replaceStoredApiKey
            ? !string.IsNullOrWhiteSpace(newApiKey)
            : hasExistingApiKey;

        OperationResult validationResult = Validate(settings, apiKeyWillExist);
        if (!validationResult.Success)
        {
            return validationResult;
        }

        try
        {
            Directory.CreateDirectory(_settingsDirectory);
            SerializeSettings(settings);

            if (replaceStoredApiKey)
            {
                string replacementApiKey = newApiKey!.Trim();
                OperationResult secureSaveResult = _secureStorage.SaveSecret(GetApiKeySecretName(settings.Provider), replacementApiKey);
                if (!secureSaveResult.Success)
                {
                    _loggingService.LogError("Failed to save API key securely: " + secureSaveResult.Message);
                    return secureSaveResult;
                }
            }

            _loggingService.SetDebugLoggingEnabled(settings.DebugLoggingEnabled);
            _loggingService.LogInfo(
                string.Format(
                    CultureInfo.InvariantCulture,
                    "Settings saved. Provider={0}; BaseUrl={1}; Path={2}; Model={3}; TimeoutSeconds={4}; MaxInputCharacters={5}; DefaultMode={6}; Temperature={7}; TopP={8}; MaxTokens={9}; DebugLogging={10}; ApiKeyUpdated={11}; ApiKeyConfigured={12}; PrivacyNoticeAcknowledged={13}.",
                    settings.GetProviderDisplayName(),
                    settings.BaseUrl,
                    settings.ChatCompletionsPath,
                    settings.ModelName,
                    settings.TimeoutSeconds,
                    settings.MaxInputCharacters,
                    settings.DefaultMode,
                    settings.Temperature,
                    settings.TopP,
                    settings.MaxTokens,
                    settings.DebugLoggingEnabled,
                    replaceStoredApiKey,
                    apiKeyWillExist,
                    settings.PrivacyNoticeAcknowledged));

            return CreateSuccess("Settings saved successfully.");
        }
        catch (Exception exception)
        {
            _loggingService.LogError("Failed to save settings.", exception);
            return CreateFailure("The settings could not be saved. Check the values and try again.");
        }
    }

    public OperationResult ResetToDefaults()
    {
        try
        {
            Directory.CreateDirectory(_settingsDirectory);
            AppSettings defaults = AppSettings.CreateDefaults();
            SerializeSettings(defaults);

            OperationResult deleteOpenRouterResult = _secureStorage.DeleteSecret(OpenRouterApiKeySecretName);
            if (!deleteOpenRouterResult.Success)
            {
                _loggingService.LogError("Failed to remove stored OpenRouter API key during reset: " + deleteOpenRouterResult.Message);
                return deleteOpenRouterResult;
            }

            OperationResult deleteLocalResult = _secureStorage.DeleteSecret(LocalApiKeySecretName);
            if (!deleteLocalResult.Success)
            {
                _loggingService.LogError("Failed to remove stored Local API key during reset: " + deleteLocalResult.Message);
                return deleteLocalResult;
            }

            _loggingService.SetDebugLoggingEnabled(false);
            _loggingService.LogInfo("Settings reset to defaults. Stored provider API keys cleared.");
            return CreateSuccess("Settings were reset to defaults.");
        }
        catch (Exception exception)
        {
            _loggingService.LogError("Failed to reset settings.", exception);
            return CreateFailure("The settings could not be reset to defaults.");
        }
    }

    public OperationResult<string> GetApiKey()
    {
        OperationResult<AppSettings> settingsResult = LoadSettings();
        if (!settingsResult.Success || settingsResult.Data == null)
        {
            return CreateFailure<string>(settingsResult.Message);
        }

        return GetApiKey(settingsResult.Data);
    }

    public OperationResult<string> GetApiKey(AppSettings settings)
    {
        return _secureStorage.LoadSecret(GetApiKeySecretName(settings.Provider));
    }

    public OperationResult AcknowledgePrivacyNotice()
    {
        try
        {
            Directory.CreateDirectory(_settingsDirectory);

            AppSettings settings = File.Exists(_settingsPath)
                ? DeserializeSettings()
                : AppSettings.CreateDefaults();

            settings = Sanitize(settings);
            settings.PrivacyNoticeAcknowledged = true;
            SerializeSettings(settings);
            _loggingService.LogInfo("First-use privacy notice acknowledged.");
            return CreateSuccess("Privacy notice acknowledged.");
        }
        catch (Exception exception)
        {
            _loggingService.LogError("Failed to persist the privacy-notice acknowledgment.", exception);
            return CreateFailure("The privacy acknowledgment could not be saved. Close the request and try again.");
        }
    }

    public OperationResult Validate(AppSettings candidate, bool apiKeyAvailable)
    {
        AppSettings settings = Sanitize(candidate);

        if (!Enum.IsDefined(typeof(AiProviderType), settings.Provider))
        {
            return CreateFailure("Provider selection is invalid.");
        }

        if (settings.RequiresApiKey && !apiKeyAvailable)
        {
            return CreateFailure(settings.GetProviderDisplayName() + " API key is missing. Enter it before saving settings.");
        }

        if (string.IsNullOrWhiteSpace(settings.BaseUrl))
        {
            return CreateFailure("Base URL is required.");
        }

        if (!Uri.TryCreate(settings.BaseUrl, UriKind.Absolute, out Uri? baseUri) ||
            (baseUri.Scheme != Uri.UriSchemeHttp && baseUri.Scheme != Uri.UriSchemeHttps))
        {
            return CreateFailure("Base URL must be a valid http or https URL.");
        }

        if (string.IsNullOrWhiteSpace(settings.ChatCompletionsPath))
        {
            return CreateFailure("Chat completions path is required.");
        }

        if (string.IsNullOrWhiteSpace(settings.ModelName))
        {
            return CreateFailure("Model name is required.");
        }

        if (!Enum.IsDefined(typeof(AiPromptMode), settings.DefaultMode))
        {
            return CreateFailure("Default mode is invalid.");
        }

        if (settings.TimeoutSeconds < 5 || settings.TimeoutSeconds > 600)
        {
            return CreateFailure("HTTP timeout seconds must be between 5 and 600.");
        }

        if (settings.MaxInputCharacters < 1 || settings.MaxInputCharacters > 500000)
        {
            return CreateFailure("Max input characters must be between 1 and 500000.");
        }

        if (double.IsNaN(settings.Temperature) || settings.Temperature < 0D || settings.Temperature > 2D)
        {
            return CreateFailure("Temperature must be between 0 and 2.");
        }

        if (double.IsNaN(settings.TopP) || settings.TopP <= 0D || settings.TopP > 1D)
        {
            return CreateFailure("Top P must be greater than 0 and less than or equal to 1.");
        }

        if (settings.MaxTokens < 0)
        {
            return CreateFailure("Max tokens must be zero or greater.");
        }

        return CreateSuccess("Settings validation passed.");
    }

    private bool HasStoredApiKey(AiProviderType provider)
    {
        OperationResult<string> apiKeyResult = _secureStorage.LoadSecret(GetApiKeySecretName(provider));
        return apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data);
    }

    private void PopulateSecretMetadata(AppSettings settings)
    {
        PopulateSecretMetadata(settings, AiProviderType.OpenRouter);
        PopulateSecretMetadata(settings, AiProviderType.Local);

        if (settings.Provider == AiProviderType.Local)
        {
            settings.HasStoredApiKey = settings.HasLocalStoredApiKey;
            settings.MaskedApiKey = settings.MaskedLocalApiKey;
            return;
        }

        settings.HasStoredApiKey = settings.HasOpenRouterStoredApiKey;
        settings.MaskedApiKey = settings.MaskedOpenRouterApiKey;
    }

    private void PopulateSecretMetadata(AppSettings settings, AiProviderType provider)
    {
        OperationResult<string> apiKeyResult = _secureStorage.LoadSecret(GetApiKeySecretName(provider));
        bool hasKey = apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data);
        string maskedKey = hasKey ? MaskApiKey(apiKeyResult.Data!) : string.Empty;

        if (provider == AiProviderType.Local)
        {
            settings.HasLocalStoredApiKey = hasKey;
            settings.MaskedLocalApiKey = maskedKey;
            return;
        }

        settings.HasOpenRouterStoredApiKey = hasKey;
        settings.MaskedOpenRouterApiKey = maskedKey;
    }

    private AppSettings DeserializeSettings()
    {
        XDocument document = XDocument.Load(_settingsPath);
        XElement? root = document.Root;
        if (root == null)
        {
            return AppSettings.CreateDefaults();
        }

        AppSettings settings = AppSettings.CreateDefaults();
        settings.Provider = ReadEnum(root, "Provider", settings.Provider);
        settings.BaseUrl = ReadString(root, "BaseUrl", ReadString(root, "OpenRouterBaseUrl", settings.BaseUrl));
        settings.ChatCompletionsPath = ReadString(root, "ChatCompletionsPath", settings.ChatCompletionsPath);
        settings.ModelName = ReadString(root, "ModelName", ReadString(root, "DefaultModel", settings.ModelName));
        settings.TimeoutSeconds = ReadInt(root, "TimeoutSeconds", settings.TimeoutSeconds);
        settings.MaxInputCharacters = ReadInt(root, "MaxInputCharacters", settings.MaxInputCharacters);
        settings.HttpReferer = ReadString(root, "HttpReferer", settings.HttpReferer);
        settings.XTitle = ReadString(root, "XTitle", settings.XTitle);
        settings.DefaultMode = ReadEnum(root, "DefaultMode", settings.DefaultMode);
        settings.Temperature = ReadDouble(root, "Temperature", settings.Temperature);
        settings.TopP = ReadDouble(root, "TopP", settings.TopP);
        settings.MaxTokens = ReadInt(root, "MaxTokens", settings.MaxTokens);
        settings.DebugLoggingEnabled = ReadBool(root, "DebugLoggingEnabled", settings.DebugLoggingEnabled);
        settings.PrivacyNoticeAcknowledged = ReadBool(root, "PrivacyNoticeAcknowledged", settings.PrivacyNoticeAcknowledged);
        return settings;
    }

    private void SerializeSettings(AppSettings settings)
    {
        var serializer = new XmlSerializer(typeof(AppSettings));
        using var stream = File.Create(_settingsPath);
        serializer.Serialize(stream, settings);
    }

    private static string ResolveSettingsDirectory(string? settingsDirectory)
    {
        if (!string.IsNullOrWhiteSpace(settingsDirectory))
        {
            return settingsDirectory!;
        }

        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(localAppData, "WordAiAddin", "Config");
    }

    private static AppSettings Sanitize(AppSettings source)
    {
        AppSettings settings = source.Clone();
        if (!Enum.IsDefined(typeof(AiProviderType), settings.Provider))
        {
            settings.Provider = AiProviderType.OpenRouter;
        }

        settings.BaseUrl = (settings.BaseUrl ?? string.Empty).Trim().TrimEnd('/');
        settings.ChatCompletionsPath = NormalizePath(settings.ChatCompletionsPath);
        settings.ModelName = (settings.ModelName ?? string.Empty).Trim();
        settings.HttpReferer = (settings.HttpReferer ?? string.Empty).Trim();
        settings.XTitle = (settings.XTitle ?? string.Empty).Trim();
        settings.MaskedApiKey = (settings.MaskedApiKey ?? string.Empty).Trim();
        return settings;
    }

    private static string NormalizePath(string? value)
    {
        string path = (value ?? string.Empty).Trim();
        if (string.IsNullOrWhiteSpace(path))
        {
            return "/chat/completions";
        }

        return path.StartsWith("/", StringComparison.Ordinal) ? path : "/" + path;
    }

    private static string MaskApiKey(string apiKey)
    {
        if (apiKey.Length <= 4)
        {
            return new string('*', apiKey.Length);
        }

        int suffixLength = Math.Min(4, apiKey.Length);
        return new string('*', apiKey.Length - suffixLength) + apiKey.Substring(apiKey.Length - suffixLength, suffixLength);
    }

    private static string GetApiKeySecretName(AiProviderType provider)
    {
        return provider == AiProviderType.Local
            ? LocalApiKeySecretName
            : OpenRouterApiKeySecretName;
    }

    private static string ReadString(XElement root, string elementName, string fallback)
    {
        string? value = root.Element(elementName)?.Value;
        return string.IsNullOrWhiteSpace(value) ? (fallback ?? string.Empty) : value!;
    }

    private static int ReadInt(XElement root, string elementName, int fallback)
    {
        string? value = root.Element(elementName)?.Value;
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedValue)
            ? parsedValue
            : fallback;
    }

    private static double ReadDouble(XElement root, string elementName, double fallback)
    {
        string? value = root.Element(elementName)?.Value;
        return double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double parsedValue)
            ? parsedValue
            : fallback;
    }

    private static bool ReadBool(XElement root, string elementName, bool fallback)
    {
        string? value = root.Element(elementName)?.Value;
        return bool.TryParse(value, out bool parsedValue)
            ? parsedValue
            : fallback;
    }

    private static TEnum ReadEnum<TEnum>(XElement root, string elementName, TEnum fallback)
        where TEnum : struct
    {
        string? value = root.Element(elementName)?.Value;
        if (!string.IsNullOrWhiteSpace(value) && Enum.TryParse(value, true, out TEnum parsedValue))
        {
            return parsedValue;
        }

        return fallback;
    }

    private static OperationResult CreateFailure(string message)
    {
        return new OperationResult
        {
            Success = false,
            Message = message
        };
    }

    private static OperationResult<T> CreateFailure<T>(string message)
    {
        return new OperationResult<T>
        {
            Success = false,
            Message = message
        };
    }

    private static OperationResult CreateSuccess(string message)
    {
        return new OperationResult
        {
            Success = true,
            Message = message
        };
    }

    private static OperationResult<T> CreateSuccess<T>(T data, string message)
    {
        return new OperationResult<T>
        {
            Success = true,
            Message = message,
            Data = data
        };
    }
}
