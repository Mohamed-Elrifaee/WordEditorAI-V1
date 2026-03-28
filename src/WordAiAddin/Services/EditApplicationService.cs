using System;
using System.Windows.Forms;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class EditApplicationService
{
    private readonly LoggingService _loggingService;
    private readonly WordDocumentService _wordDocumentService;
    private readonly EquationService _equationService;

    public EditApplicationService(LoggingService loggingService, WordDocumentService wordDocumentService, EquationService equationService)
    {
        _loggingService = loggingService;
        _wordDocumentService = wordDocumentService;
        _equationService = equationService;
    }

    public OperationResult ReplaceSelection(ReviewSessionState? state)
    {
        OperationResult<string> generatedTextResult = GetGeneratedText(state);
        if (!generatedTextResult.Success || string.IsNullOrWhiteSpace(generatedTextResult.Data))
        {
            return CreateFailure(generatedTextResult.Message);
        }

        OperationResult<DocumentContext> sourceContextResult = GetSourceContext(state);
        if (!sourceContextResult.Success || sourceContextResult.Data == null)
        {
            return CreateFailure(sourceContextResult.Message);
        }

        OperationResult result = state != null && state.UsesEquationWorkflow
            ? _equationService.ReplaceCapturedSelectionWithEquation(sourceContextResult.Data, generatedTextResult.Data!)
            : _wordDocumentService.ReplaceCapturedSelection(sourceContextResult.Data, generatedTextResult.Data!);
        if (result.Success)
        {
            _loggingService.LogInfo(state != null && state.UsesEquationWorkflow
                ? "Applied AI equation result by replacing the original selection with a Word equation."
                : "Applied AI result by replacing the original selection.");
        }

        return result;
    }

    public OperationResult InsertBelow(ReviewSessionState? state)
    {
        OperationResult<string> generatedTextResult = GetGeneratedText(state);
        if (!generatedTextResult.Success || string.IsNullOrWhiteSpace(generatedTextResult.Data))
        {
            return CreateFailure(generatedTextResult.Message);
        }

        OperationResult<DocumentContext> sourceContextResult = GetSourceContext(state);
        if (!sourceContextResult.Success || sourceContextResult.Data == null)
        {
            return CreateFailure(sourceContextResult.Message);
        }

        OperationResult result = state != null && state.UsesEquationWorkflow
            ? _equationService.InsertEquationBelowCapturedSelection(sourceContextResult.Data, generatedTextResult.Data!)
            : _wordDocumentService.InsertTextBelowCapturedSelection(sourceContextResult.Data, generatedTextResult.Data!);
        if (result.Success)
        {
            _loggingService.LogInfo(state != null && state.UsesEquationWorkflow
                ? "Applied AI equation result below the original selection as a Word equation."
                : "Applied AI result by inserting text below the original selection.");
        }

        return result;
    }

    public OperationResult CopyToClipboard(ReviewSessionState? state)
    {
        OperationResult<string> generatedTextResult = GetGeneratedText(state);
        if (!generatedTextResult.Success || string.IsNullOrWhiteSpace(generatedTextResult.Data))
        {
            return CreateFailure(generatedTextResult.Message);
        }

        try
        {
            Clipboard.SetText(generatedTextResult.Data!);
            _loggingService.LogInfo("Copied AI result to the clipboard.");
            return CreateSuccess("Generated text copied to the clipboard.");
        }
        catch (Exception exception)
        {
            _loggingService.LogError("Failed to copy the AI result to the clipboard.", exception);
            return CreateFailure("The generated text could not be copied to the clipboard.");
        }
    }

    public OperationResult OpenInNewDocument(ReviewSessionState? state)
    {
        OperationResult<string> generatedTextResult = GetGeneratedText(state);
        if (!generatedTextResult.Success || string.IsNullOrWhiteSpace(generatedTextResult.Data))
        {
            return CreateFailure(generatedTextResult.Message);
        }

        OperationResult<DocumentContext> result = _wordDocumentService.CreateNewDocumentWithText(generatedTextResult.Data!);
        if (result.Success)
        {
            _loggingService.LogInfo("Opened AI result in a new Word document.");
            return CreateSuccess("Generated text opened in a new Word document.");
        }

        return CreateFailure(result.Message);
    }

    private static OperationResult<string> GetGeneratedText(ReviewSessionState? state)
    {
        if (state == null || string.IsNullOrWhiteSpace(state.GeneratedPreview))
        {
            return new OperationResult<string>
            {
                Success = false,
                Message = "There is no generated result to apply yet.",
            };
        }

        return new OperationResult<string>
        {
            Success = true,
            Message = "Generated result available.",
            Data = state.GeneratedPreview,
        };
    }

    private static OperationResult<DocumentContext> GetSourceContext(ReviewSessionState? state)
    {
        if (state?.SourceContext == null || !state.SourceContext.HasSelection)
        {
            return new OperationResult<DocumentContext>
            {
                Success = false,
                Message = "The original source selection is no longer available. Generate the result again before applying it.",
            };
        }

        return new OperationResult<DocumentContext>
        {
            Success = true,
            Message = "Original source selection available.",
            Data = state.SourceContext,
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

    private static OperationResult CreateFailure(string message)
    {
        return new OperationResult
        {
            Success = false,
            Message = message,
        };
    }
}
