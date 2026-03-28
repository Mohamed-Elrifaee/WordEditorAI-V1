using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace WordAiAddin.Utilities;

public sealed class OpenRouterVerificationServer : IDisposable
{
    private readonly HttpListener _listener;
    private readonly Queue<QueuedResponse> _responses = new Queue<QueuedResponse>();
    private readonly List<CapturedRequest> _capturedRequests = new List<CapturedRequest>();
    private readonly CancellationTokenSource _shutdown = new CancellationTokenSource();
    private readonly object _syncRoot = new object();
    private Task? _serverTask;

    private OpenRouterVerificationServer(int port)
    {
        BaseUri = new Uri("http://127.0.0.1:" + port + "/", UriKind.Absolute);
        _listener = new HttpListener();
        _listener.Prefixes.Add(BaseUri.AbsoluteUri);
    }

    public Uri BaseUri { get; }

    public IReadOnlyList<CapturedRequest> CapturedRequests => _capturedRequests;

    public static OpenRouterVerificationServer StartNew()
    {
        int port = ReserveTcpPort();
        var server = new OpenRouterVerificationServer(port);
        server.Start();
        return server;
    }

    public void EnqueueJsonResponse(HttpStatusCode statusCode, string body, int delayMilliseconds = 0)
    {
        lock (_syncRoot)
        {
            _responses.Enqueue(new QueuedResponse(statusCode, body, delayMilliseconds));
        }
    }

    public void Dispose()
    {
        _shutdown.Cancel();
        if (_listener.IsListening)
        {
            _listener.Stop();
        }

        _listener.Close();
        try
        {
            _serverTask?.Wait(TimeSpan.FromSeconds(2));
        }
        catch
        {
        }

        _shutdown.Dispose();
    }

    private void Start()
    {
        _listener.Start();
        _serverTask = Task.Run(ProcessRequestsAsync);
    }

    private async Task ProcessRequestsAsync()
    {
        while (!_shutdown.IsCancellationRequested)
        {
            HttpListenerContext? context = null;
            try
            {
                context = await _listener.GetContextAsync().ConfigureAwait(false);
            }
            catch (Exception) when (_shutdown.IsCancellationRequested || !_listener.IsListening)
            {
                return;
            }
            catch (ObjectDisposedException)
            {
                return;
            }
            catch (HttpListenerException)
            {
                return;
            }

            if (context == null)
            {
                continue;
            }

            QueuedResponse response;
            lock (_syncRoot)
            {
                response = _responses.Count > 0
                    ? _responses.Dequeue()
                    : new QueuedResponse(HttpStatusCode.InternalServerError, "{\"error\":{\"message\":\"No queued verification response.\"}}", 0);
            }

            string body;
            using (var reader = new StreamReader(context.Request.InputStream, context.Request.ContentEncoding ?? Encoding.UTF8))
            {
                body = await reader.ReadToEndAsync().ConfigureAwait(false);
            }

            lock (_syncRoot)
            {
                _capturedRequests.Add(
                    new CapturedRequest(
                        context.Request.HttpMethod,
                        context.Request.RawUrl ?? string.Empty,
                        context.Request.Headers["Authorization"] ?? string.Empty,
                        context.Request.Headers["HTTP-Referer"] ?? string.Empty,
                        context.Request.Headers["X-Title"] ?? string.Empty,
                        body));
            }

            if (response.DelayMilliseconds > 0)
            {
                try
                {
                    await Task.Delay(response.DelayMilliseconds, _shutdown.Token).ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    return;
                }
            }

            byte[] payload = Encoding.UTF8.GetBytes(response.Body);
            context.Response.StatusCode = (int)response.StatusCode;
            context.Response.ContentType = "application/json";
            context.Response.ContentEncoding = Encoding.UTF8;
            context.Response.ContentLength64 = payload.Length;
            try
            {
                await context.Response.OutputStream.WriteAsync(payload, 0, payload.Length).ConfigureAwait(false);
            }
            catch
            {
            }
            finally
            {
                try
                {
                    context.Response.OutputStream.Close();
                    context.Response.Close();
                }
                catch
                {
                }
            }
        }
    }

    private static int ReserveTcpPort()
    {
        TcpListener listener = new TcpListener(IPAddress.Loopback, 0);
        try
        {
            listener.Start();
            return ((IPEndPoint)listener.LocalEndpoint).Port;
        }
        finally
        {
            listener.Stop();
        }
    }

    private sealed class QueuedResponse
    {
        public QueuedResponse(HttpStatusCode statusCode, string body, int delayMilliseconds)
        {
            StatusCode = statusCode;
            Body = body;
            DelayMilliseconds = delayMilliseconds;
        }

        public HttpStatusCode StatusCode { get; }

        public string Body { get; }

        public int DelayMilliseconds { get; }
    }

    public sealed class CapturedRequest
    {
        public CapturedRequest(
            string method,
            string rawUrl,
            string authorizationHeader,
            string httpRefererHeader,
            string xTitleHeader,
            string body)
        {
            Method = method;
            RawUrl = rawUrl;
            AuthorizationHeader = authorizationHeader;
            HttpRefererHeader = httpRefererHeader;
            XTitleHeader = xTitleHeader;
            Body = body;
        }

        public string Method { get; }

        public string RawUrl { get; }

        public string AuthorizationHeader { get; }

        public string HttpRefererHeader { get; }

        public string XTitleHeader { get; }

        public string Body { get; }
    }
}
