namespace WordAiAddin.Models;

public sealed class LoggingInitializationResult
{
    public LoggingInitializationResult(string logDirectoryPath, string sessionLogPath, int deletedLogFileCount, int retainedLogFileCount)
    {
        LogDirectoryPath = logDirectoryPath;
        SessionLogPath = sessionLogPath;
        DeletedLogFileCount = deletedLogFileCount;
        RetainedLogFileCount = retainedLogFileCount;
    }

    public string LogDirectoryPath { get; }

    public string SessionLogPath { get; }

    public int DeletedLogFileCount { get; }

    public int RetainedLogFileCount { get; }
}
