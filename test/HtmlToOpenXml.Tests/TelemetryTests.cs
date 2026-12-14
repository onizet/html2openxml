using NUnit.Framework;
using HtmlToOpenXml.Telemetry;
using System.Diagnostics;

namespace HtmlToOpenXml.Tests;

/// <summary>
/// Integration Tests on Telemetry public API.
/// </summary>
[TestFixture]
public class TelemetryTests : HtmlConverterTestBase
{
    [Test]
    public async Task InvalidImage_ShouldEmitDiagnostic()
    {
        var diagnostics = new List<ConversionDiagnostic>();
        var subscriptions = new List<IDisposable>();

        using var discovery = DiagnosticListener.AllListeners.Subscribe(
            new ActionObserver<DiagnosticListener>(listener =>
            {
                if (listener.Name != HtmlToOpenXmlTelemetry.DiagnosticListenerName)
                    return;

                subscriptions.Add(listener.Subscribe(
                    new ActionObserver<KeyValuePair<string, object?>>(evt =>
                    {
                        if (evt.Key == HtmlToOpenXmlTelemetry.Events.ImageFailed &&
                             evt.Value is ConversionDiagnostic diagnostic)
                        {
                            diagnostics.Add(diagnostic);
                        }
                    })
                ));
            })
        );

        await converter.ParseBody("<img id='broken' src='data:image/png;base64,INVALID!' />");

        Assert.That(diagnostics, Has.Count.EqualTo(1));
        using (Assert.EnterMultipleScope())
        {
            Assert.That(diagnostics[0].Outcome,
                Is.EqualTo(HtmlToOpenXmlTelemetry.Outcomes.InvalidData));

            Assert.That(diagnostics[0].ElementId, Is.EqualTo("broken"));
            Assert.That(diagnostics[0].ElementPath, Is.EqualTo("img#broken"));
            Assert.That(diagnostics[0].Message, Is.Not.Empty);
        }
    }

    sealed class ActionObserver<T>(Action<T> action) : IObserver<T>
    {
        public void OnCompleted() {}

        public void OnError(Exception error) {}

        public void OnNext(T value) => action(value);
    }
}