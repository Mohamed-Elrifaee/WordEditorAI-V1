using System;
using System.Globalization;
using System.IO;
using System.Xml.Serialization;
using WordAiAddin.Infrastructure;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class SettingsService
{
    private const string ApiKeySecretName = "openrouter-api-key";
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
                    "Settings loaded. ModelConfigured={0}; ApiKeyConfigured={1}; TimeoutSeconds={2}; MaxInputCharacters={3}; DebugLogging={4}; PrivacyNoticeAcknowledged={5}.",
                    !string.IsNullOrWhiteSpace(settings.DefaultModel),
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
        bool hasExistingApiKey = HasStoredApiKey();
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
                OperationResult secureSaveResult = _secureStorage.SaveSecret(ApiKeySecretName, replacementApiKey);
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
                    "Settings saved. BaseUrl={0}; Path={1}; Model={2}; TimeoutSeconds={3}; MaxInputCharacters={4}; DefaultMode={5}; Temperature={6}; TopP={7}; MaxTokens={8}; DebugLogging={9}; ApiKeyUpdated={10}; ApiKeyConfigured={11}; PrivacyNoticeAcknowledged={12}.",
                    settings.OpenRouterBaseUrl,
                    settings.ChatCompletionsPath,
                    settings.DefaultModel,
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

            OperationResult deleteResult = _secureStorage.DeleteSecret(ApiKeySecretName);
            if (!deleteResult.Success)
            {
                _loggingService.LogError("Failed to remove stored API key during reset: " + deleteResult.Message);
                return deleteResult;
            }

            _loggingService.SetDebugLoggingEnabled(false);
            _loggingService.LogInfo("Settings reset to defaults. Stored API key cleared.");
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
        return _secureStorage.LoadSecret(ApiKeySecretName);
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

        if (!apiKeyAvailable)
        {
            return CreateFailure("OpenRouter API key is missing. Enter it before saving settings.");
        }

        if (string.IsNullOrWhiteSpace(settings.OpenRouterBaseUrl))
        {
            return CreateFailure("OpenRouter Base URL is required.");
        }

        if (!Uri.TryCreate(settings.OpenRouterBaseUrl, UriKind.Absolute, out Uri? baseUri) ||
            (baseUri.Scheme != Uri.UriSchemeHttp && baseUri.Scheme != Uri.UriSchemeHttps))
        {
            return CreateFailure("OpenRouter Base URL must be a valid http or https URL.");
        }

        if (string.IsNullOrWhiteSpace(settings.ChatCompletionsPath))
        {
            return CreateFailure("Chat completions path is required.");
        }

        if (string.IsNullOrWhiteSpace(settings.DefaultModel))
        {
            return CreateFailure("Default model is required.");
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

    private bool HasStoredApiKey()
    {
        OperationResult<string> apiKeyResult = _secureStorage.LoadSecret(ApiKeySecretName);
        return apiKeyResult.Success && !string.IsNullOrWhiteSpace(apiKeyResult.Data);
    }

    private void PopulateSecretMetadata(AppSettings settings)
    {
        OperationResult<string> apiKeyResult = _secureStorage.LoadSecret(ApiKeySecretName);
        if (!apiKeyResult.Success || string.IsNullOrWhiteSpace(apiKeyResult.Data))
        {
            settings.HasStoredApiKey = false;
            settings.MaskedApiKey = string.Empty;
            return;
        }

        string apiKey = apiKeyResult.Data!;
        settings.HasStoredApiKey = true;
        settings.MaskedApiKey = MaskApiKey(apiKey);
    }

    private AppSettings DeserializeSettings()
    {
        var serializer = new XmlSerializer(typeof(AppSettings));
        using var stream = File.OpenRead(_settingsPath);
        object? result = serializer.Deserialize(stream);
        return result as AppSettings ?? AppSettings.CreateDefaults();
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
        var settings = source.Clone();
        settings.OpenRouterBaseUrl = (settings.OpenRouterBaseUrl ?? string.Empty).Trim().TrimEnd('/');
        settings.ChatCompletionsPath = NormalizePath(settings.ChatCompletionsPath);
        settings.DefaultModel = (settings.DefaultModel ?? string.Empty).Trim();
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



