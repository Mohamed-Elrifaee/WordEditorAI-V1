using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using WordAiAddin.Infrastructure;
using WordAiAddin.Models;

namespace WordAiAddin.Services;

public sealed class LocalChatCompletionProvider : IChatCompletionProvider
{
    private const string TestSystemPrompt = "You are validating connectivity for a Microsoft Word add-in. Reply with the single word CONNECTED.";
    private const string TestUserPrompt = "Reply with CONNECTED only.";
    private readonly LoggingService _loggingService;
    private readonly ResponseParserService _responseParserService;
    private readonly JavaScriptSerializer _serializer = new JavaScriptSerializer();

    public LocalChatCompletionProvider(LoggingService loggingService, ResponseParserService responseParserService)
    {
        _loggingService = loggingService;
        _responseParserService = responseParserService;
    }

    public AiProviderType ProviderType => AiProviderType.Local;

    public Task<AiResult> TestConnectionAsync(AppSettings settings, string apiKey, CancellationToken cancellationToken)
    {
        return SendChatCompletionAsync(
            settings,
            apiKey,
            TestSystemPrompt,
            TestUserPrompt,
            cancellationToken);
    }

    public async Task<AiResult> SendChatCompletionAsync(
        AppSettings settings,
        string apiKey,
        string systemPrompt,
        string userPrompt,
        CancellationToken cancellationToken)
    {
        Uri requestUri = BuildRequestUri(settings);
        string requestJson = BuildRequestJson(settings, systemPrompt, userPrompt);
        TimeSpan timeout = TimeSpan.FromSeconds(settings.TimeoutSeconds);
        Stopwatch duration = Stopwatch.StartNew();

        _loggingService.LogInfo(
            string.Format(
                CultureInfo.InvariantCulture,
                "Local provider transport starting. Endpoint={0}; Model={1}; TimeoutSeconds={2}; PayloadCharacters={3}.",
                requestUri,
                settings.ModelName,
                settings.TimeoutSeconds,
                requestJson.Length));
        _loggingService.LogDebug("Local provider request body preview: " + _loggingService.CreatePreview(requestJson));

        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeoutCts.CancelAfter(timeout);
        CancellationToken effectiveToken = timeoutCts.Token;

        try
        {
            using HttpClient client = HttpClientFactory.Create(timeout);
            using var request = new HttpRequestMessage(HttpMethod.Post, requestUri)
            {
                Content = new StringContent(requestJson, Encoding.UTF8, "application/json")
            };
            request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            if (!string.IsNullOrWhiteSpace(apiKey))
            {
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey.Trim());
            }

            using HttpResponseMessage response = await client.SendAsync(request, HttpCompletionOption.ResponseContentRead, effectiveToken).ConfigureAwait(false);
            string rawResponse = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            _loggingService.LogDebug("Local provider response body preview: " + _loggingService.CreatePreview(rawResponse));

            if (response.IsSuccessStatusCode)
            {
                AiResult parsedSuccess = _responseParserService.ParseSuccessResponse(rawResponse, settings.ModelName);
                parsedSuccess.StatusCode = response.StatusCode;
                duration.Stop();
                if (parsedSuccess.Success)
                {
                    if (string.IsNullOrWhiteSpace(parsedSuccess.ProviderUsed))
                    {
                        parsedSuccess.ProviderUsed = "Local";
                    }

                    _loggingService.LogInfo(
                        string.Format(
                            CultureInfo.InvariantCulture,
                            "Local provider transport succeeded. StatusCode={0}; ModelUsed={1}; ProviderUsed={2}; OutputCharacters={3}; DurationMs={4}.",
                            (int)response.StatusCode,
                            parsedSuccess.ModelUsed,
                            parsedSuccess.ProviderUsed,
                            parsedSuccess.OutputText.Length,
                            Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero)));
                    return parsedSuccess;
                }

                _loggingService.LogError(
                    string.Format(
                        CultureInfo.InvariantCulture,
                        "Local provider response parsing failed after {0} ms: {1}",
                        Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero),
                        parsedSuccess.ErrorMessage));
                return parsedSuccess;
            }

            AiResult parsedFailure = _responseParserService.ParseErrorResponse(response.StatusCode, rawResponse, settings.ModelName);
            if (string.IsNullOrWhiteSpace(parsedFailure.ProviderUsed))
            {
                parsedFailure.ProviderUsed = "Local";
            }

            duration.Stop();
            _loggingService.LogError(
                string.Format(
                    CultureInfo.InvariantCulture,
                    "Local provider transport failed. StatusCode={0}; ErrorCode={1}; DurationMs={2}; Message={3}",
                    (int)response.StatusCode,
                    parsedFailure.ErrorCode,
                    Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero),
                    parsedFailure.ErrorMessage));
            return parsedFailure;
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            duration.Stop();
            _loggingService.LogError(
                "Local provider request timed out after " +
                settings.TimeoutSeconds.ToString(CultureInfo.InvariantCulture) +
                " seconds (DurationMs=" +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                ").");
            return new AiResult
            {
                Success = false,
                ErrorCode = "timeout",
                ErrorMessage = "The local provider request timed out. Please retry, reduce the selected text length, or increase the timeout in Settings.",
                ModelUsed = settings.ModelName,
                ProviderUsed = "Local",
            };
        }
        catch (OperationCanceledException)
        {
            duration.Stop();
            _loggingService.LogInfo(
                "Local provider request was cancelled by the caller after " +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                " ms.");
            return new AiResult
            {
                Success = false,
                ErrorCode = "cancelled",
                ErrorMessage = "The request was cancelled.",
                ModelUsed = settings.ModelName,
                ProviderUsed = "Local",
            };
        }
        catch (HttpRequestException exception)
        {
            duration.Stop();
            _loggingService.LogError(
                "Local provider request failed due to network or endpoint error after " +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                " ms.",
                exception);
            return new AiResult
            {
                Success = false,
                ErrorCode = "network_error",
                ErrorMessage = "Could not reach the local provider endpoint. Confirm the local OpenAI-compatible server is running and check the base URL and chat path.",
                ModelUsed = settings.ModelName,
                ProviderUsed = "Local",
            };
        }
        catch (Exception exception)
        {
            duration.Stop();
            _loggingService.LogError(
                "Local provider request failed unexpectedly after " +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                " ms.",
                exception);
            return new AiResult
            {
                Success = false,
                ErrorCode = "unexpected_error",
                ErrorMessage = "The local provider request failed unexpectedly. See the local logs for details.",
                ModelUsed = settings.ModelName,
                ProviderUsed = "Local",
            };
        }
    }

    private static Uri BuildRequestUri(AppSettings settings)
    {
        Uri baseUri = new Uri(settings.BaseUrl.TrimEnd('/') + "/", UriKind.Absolute);
        string relativePath = settings.ChatCompletionsPath.TrimStart('/');
        return new Uri(baseUri, relativePath);
    }

    private string BuildRequestJson(AppSettings settings, string systemPrompt, string userPrompt)
    {
        var payload = new Dictionary<string, object>
        {
            ["model"] = settings.ModelName,
            ["messages"] = new object[]
            {
                new Dictionary<string, object>
                {
                    ["role"] = "system",
                    ["content"] = systemPrompt,
                },
                new Dictionary<string, object>
                {
                    ["role"] = "user",
                    ["content"] = userPrompt,
                }
            },
            ["temperature"] = settings.Temperature,
            ["top_p"] = settings.TopP,
        };

        if (settings.MaxTokens > 0)
        {
            payload["max_tokens"] = settings.MaxTokens;
        }

        return _serializer.Serialize(payload);
    }
}
