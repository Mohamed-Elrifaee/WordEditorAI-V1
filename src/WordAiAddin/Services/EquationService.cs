using System;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using WordAiAddin.Models;
using WordAiAddin.Utilities;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddin.Services;

public sealed class EquationService
{
    private const string EquationSystemPrompt =
        "You convert selected content into a single-line LaTeX equation for Microsoft Word. " +
        "Return only the LaTeX equation. Do not include explanation, commentary, labels, numbering, code fences, Markdown, or surrounding math delimiters.";

    private static readonly Regex LatexCommandRegex = new Regex(
        @"\\(frac|sqrt|sum|int|alpha|beta|gamma|delta|theta|lambda|mu|pi|sigma|omega|times|cdot|left|right|begin|end)",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    private static readonly Regex GreekCharacterRegex = new Regex(
        @"[\u0370-\u03FF]",
        RegexOptions.Compiled);

    private static readonly Regex FractionPatternRegex = new Regex(
        @"\b\w+\s*/\s*\w+\b",
        RegexOptions.Compiled);

    private static readonly Regex CodeFenceRegex = new Regex(
        @"^\s*```(?:latex|tex)?\s*(.*?)\s*```\s*$",
        RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);

    private readonly Word.Application _application;
    private readonly LoggingService _loggingService;
    private readonly WordDocumentService _wordDocumentService;
    private readonly ChatCompletionService _chatCompletionService;

    public EquationService(
        Word.Application application,
        LoggingService loggingService,
        WordDocumentService wordDocumentService,
        ChatCompletionService chatCompletionService)
    {
        _application = application;
        _loggingService = loggingService;
        _wordDocumentService = wordDocumentService;
        _chatCompletionService = chatCompletionService;
    }

    public string BuildEquationUserPrompt(string sourceText)
    {
        return
            "Task: Convert the selected content into a single-line LaTeX equation." + Environment.NewLine +
            Environment.NewLine +
            "Rules:" + Environment.NewLine +
            "- Return only the LaTeX equation." + Environment.NewLine +
            "- Keep the result on a single line." + Environment.NewLine +
            "- Do not include explanation, commentary, code fences, Markdown, labels, or extra text." + Environment.NewLine +
            "- Do not wrap the result in $, $$, \\(...\\), or \\[...\\]." + Environment.NewLine +
            Environment.NewLine +
            "Selected content:" + Environment.NewLine +
            sourceText;
    }

    public async Task<AiResult> GenerateEquationFromSelectionAsync(
        AppSettings settings,
        string apiKey,
        string sourceText,
        CancellationToken cancellationToken)
    {
        AiResult aiResult = await _chatCompletionService.SendChatCompletionAsync(
            settings,
            apiKey,
            EquationSystemPrompt,
            BuildEquationUserPrompt(sourceText),
            cancellationToken).ConfigureAwait(false);

        if (!aiResult.Success)
        {
            return aiResult;
        }

        string cleanedOutput = CleanEquationOutput(aiResult.OutputText);
        if (string.IsNullOrWhiteSpace(cleanedOutput))
        {
            return new AiResult
            {
                Success = false,
                ErrorCode = "empty_equation_output",
                ErrorMessage = "The model returned an empty equation.",
                ModelUsed = string.IsNullOrWhiteSpace(aiResult.ModelUsed) ? settings.DefaultModel : aiResult.ModelUsed,
                ProviderUsed = aiResult.ProviderUsed,
                RawResponseSnippet = aiResult.RawResponseSnippet,
                StatusCode = aiResult.StatusCode,
            };
        }

        aiResult.OutputText = cleanedOutput;
        return aiResult;
    }

    public EquationDetectionResult DetectEquationLikeText(string? text)
    {
        string sourceText = string.IsNullOrWhiteSpace(text)
            ? string.Empty
            : text!.Trim();

        if (string.IsNullOrWhiteSpace(sourceText))
        {
            return new EquationDetectionResult
            {
                SourceText = string.Empty,
                IsEquationLike = false,
                IsPossiblyEquationLike = false,
                Score = 0,
                Reason = "No text is available for equation detection.",
            };
        }

        int score = 0;
        string reason = "The text does not contain clear equation markers.";

        if (LatexCommandRegex.IsMatch(sourceText))
        {
            score += 4;
            reason = "Detected LaTeX-style math commands.";
        }

        if (sourceText.IndexOf('^') >= 0 || sourceText.IndexOf('_') >= 0)
        {
            score += 2;
            reason = "Detected superscript or subscript notation.";
        }

        if ((sourceText.IndexOf('{') >= 0 && sourceText.IndexOf('}') >= 0) || sourceText.IndexOf('\\') >= 0)
        {
            score += 2;
            reason = "Detected brace-delimited or escaped math syntax.";
        }

        if (sourceText.IndexOf('=') >= 0 || sourceText.IndexOf('±') >= 0 || sourceText.IndexOf('∑') >= 0 || sourceText.IndexOf('∫') >= 0)
        {
            score += 2;
            reason = "Detected equation operators or math symbols.";
        }

        if (FractionPatternRegex.IsMatch(sourceText))
        {
            score += 1;
            reason = "Detected a fraction-style expression.";
        }

        if (GreekCharacterRegex.IsMatch(sourceText))
        {
            score += 1;
            reason = "Detected Greek math symbols.";
        }

        int symbolCount = 0;
        foreach (char character in sourceText)
        {
            if ("^_{}\\=+-/*()[]<>".IndexOf(character) >= 0)
            {
                symbolCount++;
            }
        }

        double symbolRatio = sourceText.Length == 0 ? 0D : (double)symbolCount / sourceText.Length;
        if (symbolRatio >= 0.18D)
        {
            score += 1;
            reason = "Detected symbol-heavy text that resembles an equation.";
        }

        return new EquationDetectionResult
        {
            SourceText = sourceText,
            IsEquationLike = score >= 4,
            IsPossiblyEquationLike = score >= 2,
            Score = score,
            Reason = reason,
        };
    }

    public OperationResult ConvertActiveSelectionToEquation()
    {
        try
        {
            Word.Document document = GetActiveDocument();
            Word.Selection selection = GetSelection();
            string editBlockedMessage = WordInteropHelpers.GetEditBlockedMessage(document);
            if (!string.IsNullOrWhiteSpace(editBlockedMessage))
            {
                return CreateFailure(editBlockedMessage, null);
            }

            string selectedText = WordInteropHelpers.NormalizeWordText(selection.Range.Text);
            if (string.IsNullOrWhiteSpace(selectedText))
            {
                return CreateFailure("Please select equation-like text first.", null);
            }

            EquationDetectionResult detection = DetectEquationLikeText(selectedText);
            if (!detection.IsPossiblyEquationLike)
            {
                return CreateFailure("The selected text does not appear to be equation content.", null);
            }

            OperationResult<string> equationTextResult = GetEquationText(selectedText, "The selected text could not be prepared as a LaTeX equation.");
            if (!equationTextResult.Success || string.IsNullOrWhiteSpace(equationTextResult.Data))
            {
                return CreateFailure(equationTextResult.Message, null);
            }

            Word.Range targetRange = selection.Range.Duplicate;
            string normalizedEquationText = equationTextResult.Data!;
            targetRange.Text = normalizedEquationText;
            Word.Range updatedRange = document.Range(targetRange.Start, targetRange.Start + normalizedEquationText.Length);
            return BuildUpEquation(document, updatedRange, "Selected text converted to a Word equation.", "Equation conversion could not be completed.");
        }
        catch (Exception exception)
        {
            return CreateFailure("Equation conversion could not be completed.", exception);
        }
    }

    public OperationResult ReplaceCapturedSelectionWithEquation(DocumentContext? context, string equationText)
    {
        OperationResult<string> equationTextResult = GetEquationText(equationText, "No equation text is available to insert.");
        if (!equationTextResult.Success || string.IsNullOrWhiteSpace(equationTextResult.Data))
        {
            return CreateFailure(equationTextResult.Message, null);
        }

        if (!TryResolveCapturedSelection(context, out Word.Document document, out Word.Window window, out Word.Range selectionRange, out string blockedMessage))
        {
            return CreateFailure(blockedMessage, null);
        }

        try
        {
            window.Activate();
            string normalizedEquationText = equationTextResult.Data!;
            selectionRange.Text = normalizedEquationText;
            Word.Range equationRange = document.Range(context!.SelectionStart, context.SelectionStart + normalizedEquationText.Length);
            return BuildUpEquation(document, equationRange, "Selection replaced with a Word equation.", "Failed to create Word equation object.");
        }
        catch (Exception exception)
        {
            return CreateFailure("Failed to create Word equation object.", exception);
        }
    }

    public OperationResult InsertEquationBelowCapturedSelection(DocumentContext? context, string equationText)
    {
        OperationResult<string> equationTextResult = GetEquationText(equationText, "No equation text is available to insert.");
        if (!equationTextResult.Success || string.IsNullOrWhiteSpace(equationTextResult.Data))
        {
            return CreateFailure(equationTextResult.Message, null);
        }

        if (!TryResolveCapturedSelection(context, out Word.Document document, out Word.Window window, out Word.Range selectionRange, out string blockedMessage))
        {
            return CreateFailure(blockedMessage, null);
        }

        try
        {
            window.Activate();
            Word.Range insertionRange = selectionRange.Duplicate;
            insertionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            insertionRange.InsertParagraphAfter();
            insertionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            int insertionStart = insertionRange.Start;
            string normalizedEquationText = equationTextResult.Data!;
            insertionRange.Text = normalizedEquationText;
            Word.Range equationRange = document.Range(insertionStart, insertionStart + normalizedEquationText.Length);
            return BuildUpEquation(document, equationRange, "Inserted a Word equation below the original selection.", "Failed to create Word equation object.");
        }
        catch (Exception exception)
        {
            return CreateFailure("Failed to create Word equation object.", exception);
        }
    }

    public string CleanEquationOutput(string? text)
    {
        string normalized = string.IsNullOrWhiteSpace(text)
            ? string.Empty
            : text!.Trim();

        if (string.IsNullOrWhiteSpace(normalized))
        {
            return string.Empty;
        }

        Match codeFenceMatch = CodeFenceRegex.Match(normalized);
        if (codeFenceMatch.Success)
        {
            normalized = codeFenceMatch.Groups[1].Value.Trim();
        }

        normalized = UnwrapDelimiter(normalized, "$$", "$$");
        normalized = UnwrapDelimiter(normalized, "$", "$");
        normalized = UnwrapDelimiter(normalized, "\\[", "\\]");
        normalized = UnwrapDelimiter(normalized, "\\(", "\\)");

        normalized = normalized
            .Replace("\r", " ")
            .Replace("\n", " ")
            .Trim();
        normalized = Regex.Replace(normalized, @"\s{2,}", " ");

        if (normalized.Length >= 2 &&
            ((normalized.StartsWith("\"", StringComparison.Ordinal) && normalized.EndsWith("\"", StringComparison.Ordinal)) ||
             (normalized.StartsWith("'", StringComparison.Ordinal) && normalized.EndsWith("'", StringComparison.Ordinal))))
        {
            normalized = normalized.Substring(1, normalized.Length - 2).Trim();
        }

        return normalized;
    }

    private OperationResult BuildUpEquation(Word.Document document, Word.Range textRange, string successMessage, string failureMessage)
    {
        try
        {
            document.OMaths.Add(textRange);
            Word.OMath equation = textRange.OMaths[1];
            equation.BuildUp();
            equation.Range.Select();
            _wordDocumentService.CaptureSelectionSnapshot(_application.Selection);
            _loggingService.LogInfo(successMessage + " Document='" + WordInteropHelpers.GetDocumentName(document) + "'.");
            return CreateSuccess(successMessage);
        }
        catch (Exception exception)
        {
            return CreateFailure(failureMessage, exception);
        }
    }

    private bool TryResolveCapturedSelection(
        DocumentContext? context,
        out Word.Document document,
        out Word.Window window,
        out Word.Range selectionRange,
        out string message)
    {
        document = null!;
        window = null!;
        selectionRange = null!;
        message = string.Empty;

        if (context == null || !context.HasSelection || context.SelectionEnd <= context.SelectionStart)
        {
            message = "The original source selection is no longer available. Generate the result again before applying it.";
            return false;
        }

        if (context.WindowHandle <= 0 || !TryGetWindowByHandle(context.WindowHandle, out window) || window.Document == null)
        {
            message = "The original Word window is no longer available. Generate the result again before applying changes.";
            return false;
        }

        document = window.Document;
        bool sameDocument = string.Equals(context.DocumentName, WordInteropHelpers.GetDocumentName(document), StringComparison.Ordinal) &&
            string.Equals(context.DocumentPath, GetDocumentPath(document), StringComparison.Ordinal);
        if (!sameDocument)
        {
            message = "The original document context changed. Generate the result again before applying it.";
            return false;
        }

        string editBlockedMessage = WordInteropHelpers.GetEditBlockedMessage(document);
        if (!string.IsNullOrWhiteSpace(editBlockedMessage))
        {
            message = editBlockedMessage;
            return false;
        }

        int documentEnd = document.Content.End;
        if (context.SelectionStart < 0 || context.SelectionEnd > documentEnd)
        {
            message = "The original selection range is no longer valid. Generate the result again before applying it.";
            return false;
        }

        selectionRange = document.Range(context.SelectionStart, context.SelectionEnd);
        string currentSelectionText = WordInteropHelpers.NormalizeWordText(selectionRange.Text);
        if (!string.Equals(currentSelectionText, context.SelectedText, StringComparison.Ordinal))
        {
            message = "The original selection changed after the AI result was generated. Review the latest text and run the equation command again before applying it.";
            return false;
        }

        return true;
    }

    private bool TryGetWindowByHandle(int windowHandle, out Word.Window window)
    {
        foreach (Word.Window candidate in _application.Windows)
        {
            if (candidate.Hwnd == windowHandle)
            {
                window = candidate;
                return true;
            }
        }

        window = null!;
        return false;
    }

    private Word.Document GetActiveDocument()
    {
        Word.Document document = _application.ActiveDocument;
        if (document == null)
        {
            throw new InvalidOperationException("No active Word document is available.");
        }

        return document;
    }

    private Word.Selection GetSelection()
    {
        Word.Selection selection = _application.Selection;
        if (selection == null)
        {
            throw new InvalidOperationException("No active Word selection is available.");
        }

        return selection;
    }

    private static string GetDocumentPath(Word.Document document)
    {
        return string.IsNullOrWhiteSpace(document.Path)
            ? string.Empty
            : document.FullName;
    }

    private OperationResult<string> GetEquationText(string? text, string missingMessage)
    {
        string normalizedText = CleanEquationOutput(text);

        if (string.IsNullOrWhiteSpace(normalizedText))
        {
            return new OperationResult<string>
            {
                Success = false,
                Message = missingMessage,
            };
        }

        return new OperationResult<string>
        {
            Success = true,
            Message = "Equation text available.",
            Data = normalizedText,
        };
    }

    private static string UnwrapDelimiter(string text, string prefix, string suffix)
    {
        string normalized = text.Trim();
        if (normalized.StartsWith(prefix, StringComparison.Ordinal) &&
            normalized.EndsWith(suffix, StringComparison.Ordinal) &&
            normalized.Length > prefix.Length + suffix.Length)
        {
            return normalized.Substring(prefix.Length, normalized.Length - prefix.Length - suffix.Length).Trim();
        }

        return normalized;
    }

    private OperationResult CreateFailure(string message, Exception? exception)
    {
        if (exception == null)
        {
            _loggingService.LogInfo("Equation workflow blocked: " + message);
        }
        else
        {
            _loggingService.LogError(message, exception);
        }

        return new OperationResult
        {
            Success = false,
            Message = message,
        };
    }

    private OperationResult CreateSuccess(string message)
    {
        return new OperationResult
        {
            Success = true,
            Message = message,
        };
    }
}
