/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using Moq;
using Moq.Protected;
using System.Net.Http;

namespace HtmlToOpenXml.Tests.IO;

public class MockHttpMessageHandler
{
    private readonly Mock<HttpMessageHandler> mockMessageHandler;


    public MockHttpMessageHandler()
    {
        mockMessageHandler = new Mock<HttpMessageHandler>();
        mockMessageHandler.Protected()
            .Setup<Task<HttpResponseMessage>>("SendAsync", ItExpr.IsAny<HttpRequestMessage>(), ItExpr.IsAny<CancellationToken>())
            .ReturnsAsync(new HttpResponseMessage());
    }

    public MockHttpMessageHandler(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> handler)
    {
        mockMessageHandler = new Mock<HttpMessageHandler>();
        mockMessageHandler.Protected()
            .Setup<Task<HttpResponseMessage>>("SendAsync", ItExpr.IsAny<HttpRequestMessage>(), ItExpr.IsAny<CancellationToken>())
            .Returns((HttpRequestMessage request, CancellationToken ct)
                => handler(request, ct));
    }

    public HttpClient CreateHttpClient()
    {
        return new HttpClient(mockMessageHandler.Object);
    }

    public void AssertNeverCalled()
    {
        mockMessageHandler.Protected()
            .Verify("SendAsync", Times.Never(),
            ItExpr.IsAny<HttpRequestMessage>(), ItExpr.IsAny<CancellationToken>());
    }
}
