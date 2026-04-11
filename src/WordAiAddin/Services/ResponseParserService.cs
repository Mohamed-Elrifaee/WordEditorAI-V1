using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Web.Script.Serialization;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class ResponseParserService
{
    private const int ResponseSnippetLength = 400;
    private readonly JavaScriptSerializer _serializer = new JavaScriptSerializer();

    public AiResult ParseSuccessResponse(string rawResponse, string fallbackModelName)
    {
        var result = new AiResult
        {
            Success = false,
            RawResponseSnippet = CreateSnippet(rawResponse),
            ModelUsed = fallbackModelName ?? string.Empty,
        };

        try
        {
            Dictionary<string, object>? root = DeserializeRoot(rawResponse);
            if (root == null)
            {
                return CreateMalformedResponseResult(result, "The model returned a malformed response.");
            }

            result.ModelUsed = GetString(root, "model") ?? result.ModelUsed;
            result.ProviderUsed = GetProviderName(root);

            IList? choices = GetList(root, "choices");
            if (choices == null || choices.Count == 0)
            {
                return CreateMalformedResponseResult(result, "The model returned an empty response.");
            }

            Dictionary<string, object>? firstChoice = choices[0] as Dictionary<string, object>;
            Dictionary<string, object>? message = firstChoice != null
                ? GetDictionary(firstChoice, "message")
                : null;
            string? content = message != null
                ? GetString(message, "content")
                : null;

            if (string.IsNullOrWhiteSpace(content))
            {
                return CreateMalformedResponseResult(result, "The model returned an empty response.");
            }

            result.Success = true;
            result.OutputText = content!.Trim();
            result.ErrorCode = string.Empty;
            result.ErrorMessage = string.Empty;
            return result;
        }
        catch (Exception exception)
        {
            return new AiResult
            {
                Success = false,
                RawResponseSnippet = CreateSnippet(rawResponse),
                ErrorCode = "response_parse_failed",
                ErrorMessage = "The model response could not be parsed. " + exception.Message,
                ModelUsed = fallbackModelName ?? string.Empty,
            };
        }
    }

    public AiResult ParseErrorResponse(HttpStatusCode statusCode, string rawResponse, string fallbackModelName)
    {
        var result = new AiResult
        {
            Success = false,
            StatusCode = statusCode,
            RawResponseSnippet = CreateSnippet(rawResponse),
            ModelUsed = fallbackModelName ?? string.Empty,
            ErrorCode = "HTTP_" + ((int)statusCode).ToString(CultureInfo.InvariantCulture),
        };

        Dictionary<string, object>? root = DeserializeRoot(rawResponse);
        Dictionary<string, object>? error = root != null ? GetDictionary(root, "error") : null;
        string? providerMessage = error != null ? GetString(error, "message") : null;
        string? providerCode = error != null ? GetString(error, "code") : null;
        if (!string.IsNullOrWhiteSpace(providerCode))
        {
            result.ErrorCode = providerCode!;
        }

        result.ProviderUsed = root != null ? GetProviderName(root) : string.Empty;
        result.ModelUsed = root != null ? GetString(root, "model") ?? result.ModelUsed : result.ModelUsed;
        result.ErrorMessage = CreateHttpErrorMessage(statusCode, providerMessage, rawResponse);
        return result;
    }

    private static AiResult CreateMalformedResponseResult(AiResult baseResult, string message)
    {
        baseResult.Success = false;
        baseResult.ErrorCode = "empty_or_malformed_response";
        baseResult.ErrorMessage = message;
        return baseResult;
    }

    private Dictionary<string, object>? DeserializeRoot(string rawResponse)
    {
        if (string.IsNullOrWhiteSpace(rawResponse))
        {
            return null;
        }

        object? payload = _serializer.DeserializeObject(rawResponse);
        return payload as Dictionary<string, object>;
    }

    private static Dictionary<string, object>? GetDictionary(Dictionary<string, object> source, string key)
    {
        if (!source.TryGetValue(key, out object? value))
        {
            return null;
        }

        return value as Dictionary<string, object>;
    }

    private static IList? GetList(Dictionary<string, object> source, string key)
    {
        if (!source.TryGetValue(key, out object? value) || value == null)
        {
            return null;
        }

        return value as IList;
    }

    private static string? GetString(Dictionary<string, object> source, string key)
    {
        if (!source.TryGetValue(key, out object? value) || value == null)
        {
            return null;
        }

        return value as string ?? Convert.ToString(value, CultureInfo.InvariantCulture);
    }

    private static string GetProviderName(Dictionary<string, object> source)
    {
        if (!source.TryGetValue("provider", out object? provider) || provider == null)
        {
            return string.Empty;
        }

        if (provider is string providerName)
        {
            return providerName;
        }

        if (provider is Dictionary<string, object> providerDictionary)
        {
            return GetString(providerDictionary, "name") ?? string.Empty;
        }

        return Convert.ToString(provider, CultureInfo.InvariantCulture) ?? string.Empty;
    }

    private static string CreateHttpErrorMessage(HttpStatusCode statusCode, string? providerMessage, string rawResponse)
    {
        if (statusCode == HttpStatusCode.Unauthorized || statusCode == HttpStatusCode.Forbidden)
        {
            return string.IsNullOrWhiteSpace(providerMessage)
                ? "The configured API key was rejected. Check the provider settings and retry."
                : "The configured API key was rejected. " + providerMessage;
        }

        if ((int)statusCode == 429)
        {
            return string.IsNullOrWhiteSpace(providerMessage)
                ? "The configured provider rate-limited the request. Please retry shortly."
                : "The configured provider rate-limited the request. " + providerMessage;
        }

        if ((int)statusCode >= 500)
        {
            return string.IsNullOrWhiteSpace(providerMessage)
                ? "The configured provider returned a server error. Please retry shortly."
                : "The configured provider returned a server error. " + providerMessage;
        }

        if (statusCode == HttpStatusCode.NotFound)
        {
            return string.IsNullOrWhiteSpace(providerMessage)
                ? "The configured chat-completions endpoint was not found. Check the base URL and chat path."
                : "The configured chat-completions endpoint was not found. " + providerMessage;
        }

        if (!string.IsNullOrWhiteSpace(providerMessage))
        {
            return providerMessage!;
        }

        string rawSnippet = CreateSnippet(rawResponse);
        if (!string.IsNullOrWhiteSpace(rawSnippet))
        {
            return "The configured provider returned HTTP " + ((int)statusCode).ToString(CultureInfo.InvariantCulture) + ". " + rawSnippet;
        }

        return "The configured provider returned HTTP " + ((int)statusCode).ToString(CultureInfo.InvariantCulture) + ".";
    }

    private static string CreateSnippet(string? value)
    {
        string text = (value ?? string.Empty).Trim();
        if (text.Length <= ResponseSnippetLength)
        {
            return text;
        }

        return text.Substring(0, ResponseSnippetLength) + "...";
    }
}
