using System;

namespace WordAiAddin.Utilities;

public static class TextCleaner
{
    public static string Normalize(string? input)
    {
        if (string.IsNullOrWhiteSpace(input))
        {
            return string.Empty;
        }

        string normalized = input!
            .Replace("\r\a", Environment.NewLine)
            .Replace('\a', ' ')
            .Replace("\r", Environment.NewLine)
            .Replace("\v", Environment.NewLine);

        return normalized.Trim();
    }

    public static string ToSingleLinePreview(string? input, int maxLength = 120)
    {
        string normalized = Normalize(input).Replace(Environment.NewLine, " ");
        if (normalized.Length <= maxLength)
        {
            return normalized;
        }

        return normalized.Substring(0, maxLength).TrimEnd() + "...";
    }
}
