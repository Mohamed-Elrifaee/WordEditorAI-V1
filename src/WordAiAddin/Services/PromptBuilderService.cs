using System;
using System.Collections.Generic;
using System.Text;
using WordAiAddin.Models;
using WordAiAddin.Utilities;

namespace WordAiAddin.Services;

public sealed class PromptBuilderService
{
    private const int MaxCustomInstructionCharacters = 1000;

    public string GetActionName(AiPromptMode promptMode)
    {
        return promptMode switch
        {
            AiPromptMode.ImproveWriting => "Improve Writing",
            AiPromptMode.AcademicRewrite => "Academic Rewrite",
            AiPromptMode.Shorten => "Shorten",
            AiPromptMode.Expand => "Expand",
            AiPromptMode.GrammarFix => "Grammar Fix",
            AiPromptMode.CustomPrompt => "Custom Prompt",
            _ => "AI Request",
        };
    }

    public OperationResult<PromptBuildResult> BuildPrompt(AiRequestOptions options, string sourceText)
    {
        string normalizedSource = TextCleaner.Normalize(sourceText);
        if (string.IsNullOrWhiteSpace(normalizedSource))
        {
            return CreateFailure<PromptBuildResult>("There is no source text to send to the AI model.");
        }

        string normalizedInstruction = TextCleaner.Normalize(options.CustomInstruction);
        if (options.PromptMode == AiPromptMode.CustomPrompt)
        {
            if (string.IsNullOrWhiteSpace(normalizedInstruction))
            {
                return CreateFailure<PromptBuildResult>("Enter a custom instruction before running Custom Prompt.");
            }

            if (normalizedInstruction.Length > MaxCustomInstructionCharacters)
            {
                return CreateFailure<PromptBuildResult>("The custom instruction is too long. Keep it under 1000 characters.");
            }
        }

        PromptBuildResult prompt = options.PromptMode switch
        {
            AiPromptMode.ImproveWriting => BuildImproveWritingPrompt(normalizedSource),
            AiPromptMode.AcademicRewrite => BuildAcademicRewritePrompt(normalizedSource),
            AiPromptMode.Shorten => BuildShortenPrompt(normalizedSource),
            AiPromptMode.Expand => BuildExpandPrompt(normalizedSource),
            AiPromptMode.GrammarFix => BuildGrammarFixPrompt(normalizedSource),
            AiPromptMode.CustomPrompt => BuildCustomPrompt(normalizedSource, normalizedInstruction),
            _ => null!,
        };

        if (prompt == null)
        {
            return CreateFailure<PromptBuildResult>("The selected prompt mode is not implemented yet.");
        }

        return CreateSuccess(prompt, "Prompt built successfully.");
    }

    private PromptBuildResult BuildImproveWritingPrompt(string sourceText)
    {
        return CreatePrompt(
            AiPromptMode.ImproveWriting,
            GetActionName(AiPromptMode.ImproveWriting),
            new[]
            {
                "Improve clarity, grammar, structure, and readability.",
                "Preserve meaning, tone, names, numbers, and technical terms.",
                "Keep the approximate length unless a clearer phrasing requires a small adjustment.",
                "Do not add citations, references, facts, or commentary.",
            },
            sourceText,
            "Revise the user's text to improve clarity, grammar, structure, and readability while preserving meaning.");
    }

    private PromptBuildResult BuildAcademicRewritePrompt(string sourceText)
    {
        return CreatePrompt(
            AiPromptMode.AcademicRewrite,
            GetActionName(AiPromptMode.AcademicRewrite),
            new[]
            {
                "Rewrite in polished academic prose suitable for thesis, journal, or research writing.",
                "Preserve technical meaning and domain-specific terminology.",
                "Do not invent citations, references, claims, data, or literature context.",
                "Improve coherence, transitions, and formal tone.",
            },
            sourceText,
            "Rewrite the text in a polished academic style while preserving the user's technical meaning.");
    }

    private PromptBuildResult BuildShortenPrompt(string sourceText)
    {
        return CreatePrompt(
            AiPromptMode.Shorten,
            GetActionName(AiPromptMode.Shorten),
            new[]
            {
                "Reduce verbosity and repetition.",
                "Keep the key meaning, evidence, and conclusions intact.",
                "Do not convert prose into bullets unless the source already uses bullets.",
                "Do not add facts, citations, or commentary.",
            },
            sourceText,
            "Condense the text while preserving the key meaning and structure.");
    }

    private PromptBuildResult BuildExpandPrompt(string sourceText)
    {
        return CreatePrompt(
            AiPromptMode.Expand,
            GetActionName(AiPromptMode.Expand),
            new[]
            {
                "Expand the text with clearer explanation and smoother transitions.",
                "Preserve the original intent and factual boundaries.",
                "Do not invent facts, citations, references, tables, or data.",
                "Keep the result grounded in the source text.",
            },
            sourceText,
            "Expand the text carefully to improve clarity and explanation without hallucinating facts.");
    }

    private PromptBuildResult BuildGrammarFixPrompt(string sourceText)
    {
        return CreatePrompt(
            AiPromptMode.GrammarFix,
            GetActionName(AiPromptMode.GrammarFix),
            new[]
            {
                "Apply a minimal rewrite focused on grammar, punctuation, spelling, and sentence flow.",
                "Do not substantially change wording unless needed to fix correctness or clarity.",
                "Preserve meaning, tone, names, numbers, and technical terms.",
                "Do not add commentary or extra content.",
            },
            sourceText,
            "Apply a minimal grammar and punctuation correction to the user's text.");
    }

    private PromptBuildResult BuildCustomPrompt(string sourceText, string customInstruction)
    {
        return CreatePrompt(
            AiPromptMode.CustomPrompt,
            GetActionName(AiPromptMode.CustomPrompt),
            new[]
            {
                "Follow the user's custom instruction while preserving factual safety.",
                "Do not invent citations, references, facts, tables, equations, or data.",
                "Keep names, numbers, and technical terms unchanged unless the user explicitly requests otherwise.",
                "Return only the requested revised text with no commentary.",
            },
            sourceText,
            "Apply the user's custom instruction to the source text while preserving factual integrity.",
            customInstruction);
    }

    private PromptBuildResult CreatePrompt(
        AiPromptMode promptMode,
        string actionName,
        IEnumerable<string> constraints,
        string sourceText,
        string modeSpecificBehavior,
        string customInstruction = "")
    {
        var userPromptBuilder = new StringBuilder();
        userPromptBuilder.AppendLine("Task: " + actionName);
        userPromptBuilder.AppendLine();
        userPromptBuilder.AppendLine("Constraints:");
        foreach (string constraint in constraints)
        {
            userPromptBuilder.AppendLine("- " + constraint);
        }

        if (!string.IsNullOrWhiteSpace(customInstruction))
        {
            userPromptBuilder.AppendLine();
            userPromptBuilder.AppendLine("User Instruction:");
            userPromptBuilder.AppendLine(customInstruction.Trim());
        }

        userPromptBuilder.AppendLine();
        userPromptBuilder.AppendLine("Return only the revised text.");
        userPromptBuilder.AppendLine();
        userPromptBuilder.AppendLine("Text to revise:");
        userPromptBuilder.AppendLine("<<<SOURCE_TEXT>>>");
        userPromptBuilder.AppendLine(sourceText);
        userPromptBuilder.AppendLine("<<<END_SOURCE_TEXT>>>");

        return new PromptBuildResult
        {
            PromptMode = promptMode,
            ActionName = actionName,
            SystemPrompt = CreateSystemPrompt(modeSpecificBehavior),
            UserPrompt = userPromptBuilder.ToString().Trim(),
        };
    }

    private static string CreateSystemPrompt(string modeSpecificBehavior)
    {
        return string.Join(
            Environment.NewLine,
            "You are an expert academic and professional editor working inside Microsoft Word.",
            modeSpecificBehavior,
            "Preserve meaning unless the user explicitly asks to change it.",
            "Do not invent facts, citations, references, tables, equations, or data.",
            "Keep names, numbers, and technical terms unchanged unless the user explicitly requests otherwise.",
            "Return plain revised text only with no commentary, no markdown, and no surrounding quotes.");
    }

    private static OperationResult<T> CreateFailure<T>(string message)
    {
        return new OperationResult<T>
        {
            Success = false,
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
