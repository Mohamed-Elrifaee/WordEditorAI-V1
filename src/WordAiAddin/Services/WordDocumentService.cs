using System;
using System.Collections.Generic;
using WordAiAddin.Models;
using WordAiAddin.Utilities;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddin.Services;

public sealed class WordDocumentService
{
    private readonly Word.Application _application;
    private readonly LoggingService _loggingService;
    private readonly SelectionService _selectionService;
    private readonly Dictionary<int, DocumentContext> _selectionSnapshotsByWindowHandle = new Dictionary<int, DocumentContext>();

    public WordDocumentService(Word.Application application, LoggingService loggingService)
    {
        _application = application;
        _loggingService = loggingService;
        _selectionService = new SelectionService();
    }

    public void CaptureSelectionSnapshot(Word.Selection selection)
    {
        if (selection == null || selection.Document == null)
        {
            return;
        }

        try
        {
            Word.Document document = selection.Document;
            int windowHandle = GetWindowHandle(selection.Application.ActiveWindow);
            DocumentContext context = CreateDocumentContext(document, selection);
            if (!context.HasSelection && string.IsNullOrWhiteSpace(context.CurrentParagraphText))
            {
                return;
            }

            _selectionSnapshotsByWindowHandle[windowHandle] = context;
            _loggingService.LogInfo(
                "Captured selection snapshot for window " +
                windowHandle +
                ". Selection chars=" +
                context.SelectedText.Length +
                ", paragraph chars=" +
                context.CurrentParagraphText.Length +
                ".");
        }
        catch (Exception exception)
        {
            _loggingService.LogError("Failed to capture selection snapshot.", exception);
        }
    }

    public OperationResult<DocumentContext> GetActiveDocumentContext()
    {
        try
        {
            Word.Document document = GetActiveDocument();
            Word.Selection selection = GetSelection();
            DocumentContext liveContext = CreateDocumentContext(document, selection);
            if (liveContext.HasSelection || !string.IsNullOrWhiteSpace(liveContext.CurrentParagraphText))
            {
                _loggingService.LogInfo(
                    "Captured active document context for '" +
                    liveContext.DocumentName +
                    "'. Selection chars=" +
                    liveContext.SelectedText.Length +
                    ", paragraph chars=" +
                    liveContext.CurrentParagraphText.Length +
                    ".");

                return CreateSuccess(liveContext, "Active document context captured.");
            }

            int windowHandle = GetWindowHandle(_application.ActiveWindow);
            if (_selectionSnapshotsByWindowHandle.TryGetValue(windowHandle, out DocumentContext cachedContext) &&
                string.Equals(cachedContext.DocumentName, WordInteropHelpers.GetDocumentName(document), StringComparison.Ordinal))
            {
                _loggingService.LogInfo(
                    "Using cached selection snapshot for '" +
                    cachedContext.DocumentName +
                    "' because the live selection was not available while the ribbon command was executing.");
                return CreateSuccess(cachedContext, "Active document context captured from cached selection snapshot.");
            }

            return CreateSuccess(liveContext, "Active document context captured.");
        }
        catch (Exception exception)
        {
            return CreateFailure<DocumentContext>("No active Word document found.", exception);
        }
    }

    public OperationResult<string> GetSelectedText()
    {
        try
        {
            Word.Document document = GetActiveDocument();
            Word.Selection selection = GetSelection();
            string selectedText = _selectionService.GetSelectedTextOrEmpty(selection);
            if (string.IsNullOrWhiteSpace(selectedText))
            {
                if (TryGetCachedSelectedText(document, out string cachedSelectedText))
                {
                    _loggingService.LogInfo(
                        "Using cached selected text from '" +
                        WordInteropHelpers.GetDocumentName(document) +
                        "' (chars=" +
                        cachedSelectedText.Length +
                        ").");
                    return CreateSuccess(cachedSelectedText, "Selected text captured from cached selection snapshot.");
                }

                return CreateFailure<string>(
                    "Please select some text first, or choose Current Paragraph.",
                    null);
            }

            _loggingService.LogInfo(
                "Captured selected text from '" +
                WordInteropHelpers.GetDocumentName(document) +
                "' (chars=" +
                selectedText.Length +
                ").");

            return CreateSuccess(selectedText, "Selected text captured.");
        }
        catch (Exception exception)
        {
            return CreateFailure<string>("No active Word document found.", exception);
        }
    }

    public OperationResult<string> GetCurrentParagraphText()
    {
        try
        {
            Word.Document document = GetActiveDocument();
            Word.Selection selection = GetSelection();
            string paragraphText = _selectionService.GetCurrentParagraphTextOrEmpty(selection);
            if (string.IsNullOrWhiteSpace(paragraphText))
            {
                if (TryGetCachedParagraphText(document, out string cachedParagraphText))
                {
                    _loggingService.LogInfo(
                        "Using cached current paragraph from '" +
                        WordInteropHelpers.GetDocumentName(document) +
                        "' (chars=" +
                        cachedParagraphText.Length +
                        ").");
                    return CreateSuccess(cachedParagraphText, "Current paragraph captured from cached selection snapshot.");
                }

                return CreateFailure<string>("The current paragraph is empty.", null);
            }

            _loggingService.LogInfo(
                "Captured current paragraph from '" +
                WordInteropHelpers.GetDocumentName(document) +
                "' (chars=" +
                paragraphText.Length +
                ").");

            return CreateSuccess(paragraphText, "Current paragraph captured.");
        }
        catch (Exception exception)
        {
            return CreateFailure<string>("No active Word document found.", exception);
        }
    }

    public OperationResult ValidateCapturedSelection(DocumentContext? context)
    {
        if (context == null)
        {
            return CreateFailure("The original source context is no longer available.", null);
        }

        if (!TryResolveCapturedSelection(context, out _, out _, out _, out string blockedMessage))
        {
            return CreateFailure(blockedMessage, null);
        }

        return CreateSuccess("The original source selection is still available.");
    }

    public OperationResult ReplaceSelectedText(string replacementText)
    {
        if (string.IsNullOrWhiteSpace(replacementText))
        {
            return CreateFailure("There is no replacement text to apply.", null);
        }

        try
        {
            Word.Document document = GetActiveDocument();
            Word.Selection selection = GetSelection();
            DocumentContext context = CreateDocumentContext(document, selection);
            if (!context.HasSelection)
            {
                return CreateFailure(
                    "Please select some text first before using Replace Selection.",
                    null);
            }

            return ReplaceCapturedSelection(context, replacementText);
        }
        catch (Exception exception)
        {
            return CreateFailure("The selected text could not be replaced.", exception);
        }
    }

    public OperationResult ReplaceCapturedSelection(DocumentContext context, string replacementText)
    {
        if (string.IsNullOrWhiteSpace(replacementText))
        {
            return CreateFailure("There is no replacement text to apply.", null);
        }

        if (!TryResolveCapturedSelection(context, out Word.Document document, out Word.Window window, out Word.Range selectionRange, out string blockedMessage))
        {
            return CreateFailure(blockedMessage, null);
        }

        try
        {
            window.Activate();
            selectionRange.Select();
            selectionRange.Text = replacementText;
            Word.Range replacedRange = document.Range(context.SelectionStart, context.SelectionStart + replacementText.Length);
            replacedRange.Select();
            CaptureSelectionSnapshot(_application.Selection);
            _loggingService.LogInfo(
                "Replaced captured selection in '" +
                WordInteropHelpers.GetDocumentName(document) +
                "' with " +
                replacementText.Length +
                " characters.");
            return CreateSuccess("Selection replaced with the generated text.");
        }
        catch (Exception exception)
        {
            return CreateFailure("The selected text could not be replaced.", exception);
        }
    }

    public OperationResult InsertTextBelowSelection(string textToInsert)
    {
        if (string.IsNullOrWhiteSpace(textToInsert))
        {
            return CreateFailure("There is no text to insert below the selection.", null);
        }

        try
        {
            Word.Document document = GetActiveDocument();
            Word.Selection selection = GetSelection();
            DocumentContext context = CreateDocumentContext(document, selection);
            if (!context.HasSelection)
            {
                return CreateFailure(
                    "Please select some text first before using Insert Below.",
                    null);
            }

            return InsertTextBelowCapturedSelection(context, textToInsert);
        }
        catch (Exception exception)
        {
            return CreateFailure("The text could not be inserted below the selection.", exception);
        }
    }

    public OperationResult InsertTextBelowCapturedSelection(DocumentContext context, string textToInsert)
    {
        if (string.IsNullOrWhiteSpace(textToInsert))
        {
            return CreateFailure("There is no text to insert below the selection.", null);
        }

        if (!TryResolveCapturedSelection(context, out Word.Document document, out Word.Window window, out Word.Range selectionRange, out string blockedMessage))
        {
            return CreateFailure(blockedMessage, null);
        }

        try
        {
            window.Activate();
            selectionRange.Select();
            Word.Range insertionRange = selectionRange.Duplicate;
            insertionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            insertionRange.InsertParagraphAfter();
            insertionRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            int insertionStart = insertionRange.Start;
            insertionRange.Text = textToInsert;
            Word.Range insertedRange = document.Range(insertionStart, insertionStart + textToInsert.Length);
            insertedRange.Select();
            CaptureSelectionSnapshot(_application.Selection);
            _loggingService.LogInfo(
                "Inserted text below the captured selection in '" +
                WordInteropHelpers.GetDocumentName(document) +
                "' with " +
                textToInsert.Length +
                " characters.");
            return CreateSuccess("Generated text inserted below the original selection.");
        }
        catch (Exception exception)
        {
            return CreateFailure("The text could not be inserted below the selection.", exception);
        }
    }

    public OperationResult<DocumentContext> CreateNewDocumentWithText(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return CreateFailure<DocumentContext>("There is no text to place in a new document.", null);
        }

        try
        {
            Word.Document newDocument = _application.Documents.Add();
            newDocument.Range(0, 0).Text = text;

            var context = new DocumentContext
            {
                WindowHandle = GetWindowHandle(_application.ActiveWindow),
                SelectionStart = 0,
                SelectionEnd = 0,
                DocumentName = WordInteropHelpers.GetDocumentName(newDocument),
                DocumentPath = GetDocumentPath(newDocument),
                SelectedText = string.Empty,
                CurrentParagraphText = TextCleaner.Normalize(newDocument.Content.Text),
                HasSelection = false,
                IsReadOnly = newDocument.ReadOnly,
                IsProtected = newDocument.ProtectionType != Word.WdProtectionType.wdNoProtection,
            };

            _loggingService.LogInfo(
                "Created new Word document '" +
                context.DocumentName +
                "' with " +
                text.Length +
                " characters.");

            return CreateSuccess(context, "New document created.");
        }
        catch (Exception exception)
        {
            return CreateFailure<DocumentContext>("A new Word document could not be created.", exception);
        }
    }

    private DocumentContext CreateDocumentContext(Word.Document document, Word.Selection selection)
    {
        string selectedText = _selectionService.GetSelectedTextOrEmpty(selection);
        string currentParagraphText = _selectionService.GetCurrentParagraphTextOrEmpty(selection);
        Word.Range? selectionRange = selection.Range;
        int selectionStart = selectionRange?.Start ?? 0;
        int selectionEnd = selectionRange?.End ?? 0;

        return new DocumentContext
        {
            WindowHandle = GetWindowHandle(_application.ActiveWindow),
            SelectionStart = selectionStart,
            SelectionEnd = selectionEnd,
            DocumentName = WordInteropHelpers.GetDocumentName(document),
            DocumentPath = GetDocumentPath(document),
            SelectedText = selectedText,
            CurrentParagraphText = currentParagraphText,
            HasSelection = !string.IsNullOrWhiteSpace(selectedText),
            IsReadOnly = document.ReadOnly,
            IsProtected = document.ProtectionType != Word.WdProtectionType.wdNoProtection,
        };
    }

    private bool TryResolveCapturedSelection(
        DocumentContext context,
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
            message = "The original selection changed after the AI result was generated. Review the latest text and run Improve Writing again before applying it.";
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

    private bool TryGetCachedSelectedText(Word.Document document, out string selectedText)
    {
        selectedText = string.Empty;
        if (!TryGetCachedContext(document, out DocumentContext context) || !context.HasSelection)
        {
            return false;
        }

        selectedText = context.SelectedText;
        return !string.IsNullOrWhiteSpace(selectedText);
    }

    private bool TryGetCachedParagraphText(Word.Document document, out string paragraphText)
    {
        paragraphText = string.Empty;
        if (!TryGetCachedContext(document, out DocumentContext context))
        {
            return false;
        }

        paragraphText = context.CurrentParagraphText;
        return !string.IsNullOrWhiteSpace(paragraphText);
    }

    private bool TryGetCachedContext(Word.Document document, out DocumentContext context)
    {
        context = new DocumentContext();
        int windowHandle = GetWindowHandle(_application.ActiveWindow);
        if (!_selectionSnapshotsByWindowHandle.TryGetValue(windowHandle, out DocumentContext cachedContext))
        {
            return false;
        }

        bool sameDocument = string.Equals(cachedContext.DocumentName, WordInteropHelpers.GetDocumentName(document), StringComparison.Ordinal) &&
            string.Equals(cachedContext.DocumentPath, GetDocumentPath(document), StringComparison.Ordinal);
        if (!sameDocument)
        {
            return false;
        }

        context = cachedContext;
        return true;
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

    private static int GetWindowHandle(Word.Window? window)
    {
        if (window == null)
        {
            return 0;
        }

        return window.Hwnd;
    }

    private static string GetDocumentPath(Word.Document document)
    {
        return string.IsNullOrWhiteSpace(document.Path)
            ? string.Empty
            : document.FullName;
    }

    private OperationResult CreateFailure(string message, Exception? exception)
    {
        if (exception == null)
        {
            _loggingService.LogInfo("Word document operation blocked: " + message);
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

    private OperationResult<T> CreateFailure<T>(string message, Exception? exception)
    {
        if (exception == null)
        {
            _loggingService.LogInfo("Word document operation blocked: " + message);
        }
        else
        {
            _loggingService.LogError(message, exception);
        }

        return new OperationResult<T>
        {
            Success = false,
            Message = message,
        };
    }

    private static OperationResult CreateSuccess(string message)
    {
        return new OperationResult
        {
            Success = true,
            Message = message,
        };
    }

    private static OperationResult<T> CreateSuccess<T>(T data, string message)
    {
        return new OperationResult<T>
        {
            Success = true,
            Message = message,
            Data = data,
        };
    }
}



