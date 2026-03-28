using Microsoft.Office.Interop.Word;

namespace WordAiAddin.Utilities;

public static class WordInteropHelpers
{
    public static string NormalizeWordText(string? text)
    {
        return TextCleaner.Normalize(text);
    }

    public static bool HasMeaningfulText(string? text)
    {
        return !string.IsNullOrWhiteSpace(NormalizeWordText(text));
    }

    public static bool IsDocumentEditable(Document document)
    {
        return string.IsNullOrEmpty(GetEditBlockedMessage(document));
    }

    public static string GetEditBlockedMessage(Document document)
    {
        if (document.ReadOnly)
        {
            return "This document is read-only, so the result can be previewed but not inserted.";
        }

        if (document.ProtectionType != WdProtectionType.wdNoProtection)
        {
            return "This document is protected, so the result can be previewed but not inserted.";
        }

        return string.Empty;
    }

    public static string GetDocumentName(Document document)
    {
        return string.IsNullOrWhiteSpace(document.Name)
            ? "Untitled Document"
            : document.Name;
    }
}
