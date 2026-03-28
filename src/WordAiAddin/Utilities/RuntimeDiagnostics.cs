using System;
using System.Globalization;
using System.IO;

namespace WordAiAddin.Utilities;

public static class RuntimeDiagnostics
{
    private static readonly string DiagnosticsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "WordAiAddin",
        "Logs",
        "runtime-diagnostics.log");

    public static void Write(string message)
    {
        string? directory = Path.GetDirectoryName(DiagnosticsPath);
        if (string.IsNullOrWhiteSpace(directory))
        {
            return;
        }

        Directory.CreateDirectory(directory);

        string line = string.Format(
            CultureInfo.InvariantCulture,
            "{0:O} {1}",
            DateTime.UtcNow,
            message);

        File.AppendAllText(DiagnosticsPath, line + Environment.NewLine);
    }
}
