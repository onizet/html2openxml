using System.Net;
using System.Net.Http;
using HtmlToOpenXml.IO;
using NUnit.Framework;

namespace HtmlToOpenXml.Tests.IO;

/// <summary>
/// Tests the security safeguards on <see cref="DefaultWebRequest"/>.
/// </summary>
[TestFixture]
public class DefaultWebRequestTests
{
    private static readonly Uri ImageUri = new("https://example.com/image.png");

    [TestCase(512, 1024u, false)]
    [TestCase(1024, 1024u, false)]
    [TestCase(1025, 1024u, true)]
    [TestCase(2048, 0u, false)]
    public async Task FetchAsync_MaxResourceSize_ShouldEnforceLimit(
        int contentSize, ulong maxResourceSize, bool shouldThrow)
    {
        var content = new byte[contentSize];
        var httpMessageHandler = new MockHttpMessageHandler((_, _) =>
            Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new ByteArrayContent(content)
            }));

        using var httpClient = httpMessageHandler.CreateHttpClient();
        var webRequest = new DefaultWebRequest(httpClient) {
            MaxResourceSize = maxResourceSize
        };

        if (shouldThrow)
        {
            await Assert.ThrowsAsync<ResourceSizeLimitExceededException>(
                async () => await webRequest.FetchAsync(ImageUri, CancellationToken.None));
        }
        else
        {
            using var resource = await webRequest.FetchAsync(ImageUri, CancellationToken.None);

            Assert.That(resource, Is.Not.Null);
            Assert.That(resource!.Content, Is.Not.Null);
            using (Assert.EnterMultipleScope())
            {
                Assert.That(resource.Content!.Length, Is.EqualTo(contentSize));
                Assert.That(resource.Content.CanSeek, Is.True);
                Assert.That(resource.Content.Position, Is.Zero);
            }
        }
    }

    [Test]
    public async Task FetchAsync_TimeoutDuringHeaderDownload_ShouldReturnNull()
    {
        var httpMessageHandler = new MockHttpMessageHandler(async (_, ct) =>
        {
            await Task.Delay(System.Threading.Timeout.Infinite, ct);
            return new HttpResponseMessage(HttpStatusCode.OK);
        });

        using var httpClient = httpMessageHandler.CreateHttpClient();
        var webRequest = new DefaultWebRequest(httpClient) {
            Timeout = TimeSpan.FromMilliseconds(100)
        };

        using var resource = await webRequest.FetchAsync(
            ImageUri, CancellationToken.None);

        Assert.That(resource, Is.Null);
    }

    [Test]
    public async Task FetchAsync_TimeoutDuringBodyDownload_ShouldReturnNull()
    {
        var httpMessageHandler = new MockHttpMessageHandler((_, ct) =>
            Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StreamContent(new DelayedStream())
            }));

        using var httpClient = httpMessageHandler.CreateHttpClient();
        var webRequest = new DefaultWebRequest(httpClient) {
            Timeout = TimeSpan.FromMilliseconds(100)
        };

        using var resource = await webRequest.FetchAsync(
            ImageUri, CancellationToken.None);

        Assert.That(resource, Is.Null);
    }

    [Test]
    public async Task FetchAsync_CallerCancellation_ShouldPropagate()
    {
        var httpMessageHandler = new MockHttpMessageHandler(async (_, ct) =>
            {
                await Task.Delay(System.Threading.Timeout.Infinite, ct);
                return new HttpResponseMessage(HttpStatusCode.OK);
            });

        using var httpClient = httpMessageHandler.CreateHttpClient();
        var webRequest = new DefaultWebRequest(httpClient) {
            Timeout = TimeSpan.FromSeconds(30)
        };

        using var cts = new CancellationTokenSource();

        // the owner cancells converter.ParseBody(). The webRequest must bubbles up that errror
        cts.CancelAfter(TimeSpan.FromMilliseconds(100));

        await Assert.ThrowsAsync<TaskCanceledException>(
            async () => await webRequest.FetchAsync(ImageUri, cts.Token));
    }


    /// <summary>
    /// Stream which indefinitely await before reading.
    /// </summary>
    private sealed class DelayedStream : Stream
    {
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;

        public override async Task<int> ReadAsync(
            byte[] buffer, int offset, int count,
            CancellationToken cancellationToken)
        {
            await Task.Delay(System.Threading.Timeout.Infinite, cancellationToken);

            return 0;
        }

        public override int Read(byte[] buffer, int offset, int count)
            => throw new NotSupportedException();

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() { }

        public override long Seek(long offset, SeekOrigin origin)
            => throw new NotSupportedException();

        public override void SetLength(long value)
            => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count)
            => throw new NotSupportedException();
    }
}
