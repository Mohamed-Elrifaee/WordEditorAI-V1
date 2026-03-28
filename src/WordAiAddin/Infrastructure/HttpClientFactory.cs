using System;
using System.Net;
using System.Net.Http;
using System.Threading;

namespace WordAiAddin.Infrastructure;

public static class HttpClientFactory
{
    public static HttpClient Create(TimeSpan timeout)
    {
        // OpenRouter requires modern TLS. Some .NET Framework VSTO hosts do not negotiate it reliably without an explicit floor.
        ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
        ServicePointManager.Expect100Continue = false;

        return new HttpClient
        {
            Timeout = Timeout.InfiniteTimeSpan
        };
    }
}
