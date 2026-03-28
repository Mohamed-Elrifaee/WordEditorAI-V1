using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class LoggingService
{
    private const int MaxPreviewCharacters = 240;
    private const int MaxRetainedSessionLogs = 20;
    private static readonly Regex BearerTokenRegex = new Regex("(Bearer\\s+)([^\\s\"']+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private readonly object _writeSyncRoot = new object();
    private readonly string? _configuredLogDirectoryPath;
    private string _logDirectoryPath = string.Empty;
    private string _sessionLogPath = string.Empty;
    private bool _debugLoggingEnabled;

    public LoggingService(string? logDirectoryPath = null)
    {
        _configuredLogDirectoryPath = logDirectoryPath;
    }

    public string LogDirectoryPath => _logDirectoryPath;

    public string SessionLogPath => _sessionLogPath;

    public bool DebugLoggingEnabled => _debugLoggingEnabled;

    public int MaxRetainedLogFiles => MaxRetainedSessionLogs;

    public LoggingInitializationResult Initialize()
    {
        _logDirectoryPath = ResolveLogDirectoryPath();
        Directory.CreateDirectory(_logDirectoryPath);

        int deletedLogFileCount = ApplyLogRetention(_logDirectoryPath);
        int retainedLogFileCount = CountRetainedSessionLogs(_logDirectoryPath);

        _sessionLogPath = Path.Combine(
            _logDirectoryPath,
            string.Format(
                CultureInfo.InvariantCulture,
                "session-{0:yyyyMMdd-HHmmss}.log",
                DateTime.UtcNow));

        _debugLoggingEnabled = false;
        WriteLine(
            "INFO",
            string.Format(
                CultureInfo.InvariantCulture,
                "Logging initialized. Directory={0}; SessionLog={1}; MaxRetainedLogs={2}; DeletedOldLogs={3}; ExistingLogs={4}.",
                _logDirectoryPath,
                _sessionLogPath,
                MaxRetainedSessionLogs,
                deletedLogFileCount,
                retainedLogFileCount));

        return new LoggingInitializationResult(_logDirectoryPath, _sessionLogPath, deletedLogFileCount, retainedLogFileCount);
    }

    public void SetDebugLoggingEnabled(bool enabled)
    {
        if (_debugLoggingEnabled == enabled)
        {
            return;
        }

        _debugLoggingEnabled = enabled;
        WriteLine("INFO", "Debug logging " + (enabled ? "enabled" : "disabled") + ".");
    }

    public void LogInfo(string message)
    {
        WriteLine("INFO", message);
    }

    public void LogDebug(string message)
    {
        if (!_debugLoggingEnabled)
        {
            return;
        }

        WriteLine("DEBUG", message);
    }

    public void LogError(string message, Exception? exception = null)
    {
        string errorMessage = exception == null
            ? message
            : string.Format(CultureInfo.InvariantCulture, "{0}{1}{2}", message, Environment.NewLine, exception);

        WriteLine("ERROR", errorMessage);
    }

    public void LogAiRequestStarted(
        string actionName,
        string scope,
        string model,
        int sourceCharacters,
        int systemPromptCharacters,
        int userPromptCharacters,
        string? sourcePreview,
        string? userPromptPreview)
    {
        LogInfo(
            string.Format(
                CultureInfo.InvariantCulture,
                "AI request started. Action={0}; Scope={1}; Model={2}; SourceCharacters={3}; SystemPromptCharacters={4}; UserPromptCharacters={5}.",
                actionName,
                scope,
                model,
                sourceCharacters,
                systemPromptCharacters,
                userPromptCharacters));

        if (!_debugLoggingEnabled)
        {
            return;
        }

        LogDebug("AI request source preview: " + CreatePreview(sourcePreview));
        LogDebug("AI request prompt preview: " + CreatePreview(userPromptPreview));
    }

    public void LogAiRequestCompleted(string actionName, string scope, string model, TimeSpan duration, AiResult result)
    {
        string resolvedModel = string.IsNullOrWhiteSpace(result.ModelUsed) ? model : result.ModelUsed;
        string provider = string.IsNullOrWhiteSpace(result.ProviderUsed) ? "n/a" : result.ProviderUsed;
        string outcome = result.Success ? "Success" : "Failure";
        string errorCode = string.IsNullOrWhiteSpace(result.ErrorCode) ? "none" : result.ErrorCode;
        string statusCode = result.StatusCode.HasValue
            ? ((int)result.StatusCode.Value).ToString(CultureInfo.InvariantCulture)
            : "n/a";
        int outputCharacters = string.IsNullOrWhiteSpace(result.OutputText) ? 0 : result.OutputText.Length;

        LogInfo(
            string.Format(
                CultureInfo.InvariantCulture,
                "AI request completed. Action={0}; Scope={1}; Model={2}; Provider={3}; Outcome={4}; ErrorCode={5}; StatusCode={6}; DurationMs={7}; OutputCharacters={8}.",
                actionName,
                scope,
                resolvedModel,
                provider,
                outcome,
                errorCode,
                statusCode,
                Math.Round(duration.TotalMilliseconds, MidpointRounding.AwayFromZero),
                outputCharacters));

        if (!_debugLoggingEnabled)
        {
            return;
        }

        if (result.Success)
        {
            LogDebug("AI response preview: " + CreatePreview(result.OutputText));
            return;
        }

        LogDebug("AI failure preview: " + CreatePreview(result.ErrorMessage));
        LogDebug("AI raw response preview: " + CreatePreview(result.RawResponseSnippet));
    }

    public string CreatePreview(string? value)
    {
        string text = NormalizePreviewText(value);
        if (text.Length <= MaxPreviewCharacters)
        {
            return text;
        }

        return text.Substring(0, MaxPreviewCharacters) + "...";
    }

    private string ResolveLogDirectoryPath()
    {
        if (!string.IsNullOrWhiteSpace(_configuredLogDirectoryPath))
        {
            return _configuredLogDirectoryPath!;
        }

        return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "WordAiAddin",
            "Logs");
    }

    private static int ApplyLogRetention(string logDirectoryPath)
    {
        FileInfo[] existingLogs = new DirectoryInfo(logDirectoryPath)
            .GetFiles("session-*.log", SearchOption.TopDirectoryOnly)
            .OrderByDescending(file => file.CreationTimeUtc)
            .ThenByDescending(file => file.LastWriteTimeUtc)
            .ToArray();

        int deletedCount = 0;
        for (int index = MaxRetainedSessionLogs - 1; index < existingLogs.Length; index++)
        {
            try
            {
                existingLogs[index].Delete();
                deletedCount++;
            }
            catch
            {
                // Logging initialization should not fail because an old log could not be deleted.
            }
        }

        return deletedCount;
    }

    private static int CountRetainedSessionLogs(string logDirectoryPath)
    {
        return Directory.GetFiles(logDirectoryPath, "session-*.log", SearchOption.TopDirectoryOnly).Length;
    }

    private void WriteLine(string level, string message)
    {
        if (string.IsNullOrWhiteSpace(_sessionLogPath))
        {
            return;
        }

        string sanitizedMessage = RedactSensitiveContent(message);
        string line = string.Format(
            CultureInfo.InvariantCulture,
            "{0:O} [{1}] {2}",
            DateTime.UtcNow,
            level,
            sanitizedMessage);

        lock (_writeSyncRoot)
        {
            try
            {
                File.AppendAllText(_sessionLogPath, line + Environment.NewLine);
            }
            catch
            {
                Debug.WriteLine(line);
            }
        }
    }

    private static string NormalizePreviewText(string? value)
    {
        return (value ?? string.Empty)
            .Replace("\r", " ")
            .Replace("\n", " ")
            .Trim();
    }

    private static string RedactSensitiveContent(string message)
    {
        string sanitized = message ?? string.Empty;
        sanitized = BearerTokenRegex.Replace(sanitized, "$1[REDACTED]");
        sanitized = Regex.Replace(sanitized, "<OPENROUTER_API_KEY>", "[REDACTED]", RegexOptions.IgnoreCase);
        return sanitized;
    }
}

