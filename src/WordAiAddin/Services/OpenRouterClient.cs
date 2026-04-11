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

public sealed class OpenRouterClient : IChatCompletionProvider
{
    private const string TestSystemPrompt = "You are validating connectivity for a Microsoft Word add-in. Reply with the single word CONNECTED.";
    private const string TestUserPrompt = "Reply with CONNECTED only.";
    private readonly LoggingService _loggingService;
    private readonly ResponseParserService _responseParserService;
    private readonly JavaScriptSerializer _serializer = new JavaScriptSerializer();

    public OpenRouterClient(LoggingService loggingService, ResponseParserService responseParserService)
    {
        _loggingService = loggingService;
        _responseParserService = responseParserService;
    }

    public AiProviderType ProviderType => AiProviderType.OpenRouter;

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
                "OpenRouter transport starting. Endpoint={0}; Model={1}; TimeoutSeconds={2}; PayloadCharacters={3}.",
                requestUri,
                settings.ModelName,
                settings.TimeoutSeconds,
                requestJson.Length));
        _loggingService.LogDebug("OpenRouter request body preview: " + _loggingService.CreatePreview(requestJson));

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
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey.Trim());
            request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            AddOptionalHeader(request, "HTTP-Referer", settings.HttpReferer);
            AddOptionalHeader(request, "X-Title", settings.XTitle);

            using HttpResponseMessage response = await client.SendAsync(request, HttpCompletionOption.ResponseContentRead, effectiveToken).ConfigureAwait(false);
            string rawResponse = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            _loggingService.LogDebug("OpenRouter response body preview: " + _loggingService.CreatePreview(rawResponse));

            if (response.IsSuccessStatusCode)
            {
                AiResult parsedSuccess = _responseParserService.ParseSuccessResponse(rawResponse, settings.ModelName);
                parsedSuccess.StatusCode = response.StatusCode;
                duration.Stop();
                if (parsedSuccess.Success)
                {
                    _loggingService.LogInfo(
                        string.Format(
                            CultureInfo.InvariantCulture,
                            "OpenRouter transport succeeded. StatusCode={0}; ModelUsed={1}; ProviderUsed={2}; OutputCharacters={3}; DurationMs={4}.",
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
                        "OpenRouter response parsing failed after {0} ms: {1}",
                        Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero),
                        parsedSuccess.ErrorMessage));
                return parsedSuccess;
            }

            AiResult parsedFailure = _responseParserService.ParseErrorResponse(response.StatusCode, rawResponse, settings.ModelName);
            duration.Stop();
            _loggingService.LogError(
                string.Format(
                    CultureInfo.InvariantCulture,
                    "OpenRouter transport failed. StatusCode={0}; ErrorCode={1}; DurationMs={2}; Message={3}",
                    (int)response.StatusCode,
                    parsedFailure.ErrorCode,
                    Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero),
                    parsedFailure.ErrorMessage));
            return parsedFailure;
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            duration.Stop();
            string message = "The request timed out. Please retry or increase the timeout in Settings.";
            _loggingService.LogError(
                "OpenRouter request timed out after " +
                settings.TimeoutSeconds.ToString(CultureInfo.InvariantCulture) +
                " seconds (DurationMs=" +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                ").");
            return new AiResult
            {
                Success = false,
                ErrorCode = "timeout",
                ErrorMessage = message,
                ModelUsed = settings.ModelName,
            };
        }
        catch (OperationCanceledException)
        {
            duration.Stop();
            _loggingService.LogInfo(
                "OpenRouter request was cancelled by the caller after " +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                " ms.");
            return new AiResult
            {
                Success = false,
                ErrorCode = "cancelled",
                ErrorMessage = "The request was cancelled.",
                ModelUsed = settings.ModelName,
            };
        }
        catch (HttpRequestException exception)
        {
            duration.Stop();
            _loggingService.LogError(
                "OpenRouter request failed due to network or endpoint error after " +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                " ms.",
                exception);
            return new AiResult
            {
                Success = false,
                ErrorCode = DetectNetworkErrorCode(exception),
                ErrorMessage = BuildNetworkErrorMessage(exception),
                ModelUsed = settings.ModelName,
            };
        }
        catch (Exception exception)
        {
            duration.Stop();
            _loggingService.LogError(
                "OpenRouter request failed unexpectedly after " +
                Math.Round(duration.Elapsed.TotalMilliseconds, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) +
                " ms.",
                exception);
            return new AiResult
            {
                Success = false,
                ErrorCode = "unexpected_error",
                ErrorMessage = "The OpenRouter request failed unexpectedly. See the local logs for details.",
                ModelUsed = settings.ModelName,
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

    private static string DetectNetworkErrorCode(HttpRequestException exception)
    {
        return ContainsSslTlsFailure(exception)
            ? "tls_error"
            : "network_error";
    }

    private static string BuildNetworkErrorMessage(HttpRequestException exception)
    {
        if (ContainsSslTlsFailure(exception))
        {
            return "A secure TLS connection to OpenRouter could not be established. Check system date/time, proxy or antivirus SSL inspection, and try again.";
        }

        return "Could not reach OpenRouter. Check the internet connection, base URL, and chat path.";
    }

    private static bool ContainsSslTlsFailure(Exception exception)
    {
        Exception? current = exception;
        while (current != null)
        {
            string message = current.Message ?? string.Empty;
            if (message.IndexOf("SSL/TLS", StringComparison.OrdinalIgnoreCase) >= 0 ||
                message.IndexOf("secure channel", StringComparison.OrdinalIgnoreCase) >= 0 ||
                message.IndexOf("authentication failed", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return true;
            }

            current = current.InnerException;
        }

        return false;
    }

    private static void AddOptionalHeader(HttpRequestMessage request, string name, string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return;
        }

        request.Headers.Remove(name);
        request.Headers.TryAddWithoutValidation(name, value.Trim());
    }
}
