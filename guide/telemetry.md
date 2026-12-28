---
url: /html2openxml/guide/telemetry.md
description: >-
  Monitor image processing failures during HTML-to-Word conversion using
  diagnostic events.
---
HtmlToOpenXml emits diagnostic events for selected conversion failures that may otherwise go unnoticed. Diagnostics help identify missing or unsupported resources without interrupting document generation.

Telemetry is intended for troubleshooting conversion issues, not for validating HTML or CSS.

Diagnostics are published using .NET's `System.Diagnostics.DiagnosticListener` infrastructure. No additional logging framework is required.

## Subscribing to diagnostics

HtmlToOpenXml publishes diagnostic events through a listener named `HtmlToOpenXml`.

The following example subscribes to image processing failures:

```csharp
using System;
using System.Collections.Generic;
using System.Diagnostics;

using var observer = new DiagnosticObserver();
using var subscription = DiagnosticListener.AllListeners.Subscribe(observer);

// Perform HTML conversions here.

public sealed class DiagnosticObserver : IObserver<DiagnosticListener>, IDisposable
{
    private readonly List<IDisposable> subscriptions = new();
    private bool disposed;

    public void OnNext(DiagnosticListener listener)
    {
        if (disposed ||
            listener.Name != HtmlToOpenXmlTelemetry.DiagnosticListenerName)
            return;

        subscriptions.Add(listener.Subscribe(new ImageDiagnosticObserver()));
    }

    public void OnError(Exception error) { }
    public void OnCompleted() { }

    public void Dispose()
    {
        if (disposed)
            return;

        disposed = true;

        foreach (var subscription in subscriptions)
            subscription.Dispose();

        subscriptions.Clear();
    }
}

public sealed class ImageDiagnosticObserver : IObserver<KeyValuePair<string, object>>
{
    public void OnNext(KeyValuePair<string, object> evt)
    {
        if (evt.Key != HtmlToOpenXmlTelemetry.Events.ImageFailed ||
            evt.Value is not ConversionDiagnostic diagnostic)
            return;

        Console.WriteLine(
            $"Image failure: {diagnostic.Outcome} - {diagnostic.Message}");

        if (diagnostic.ElementPath != null)
            Console.WriteLine($"Element path: {diagnostic.ElementPath}");

        if (diagnostic.ElementId != null)
            Console.WriteLine($"Element ID: {diagnostic.ElementId}");

        if (diagnostic.TraceId != null)
            Console.WriteLine($"Trace: {diagnostic.TraceId}");

        if (diagnostic.Exception != null)
            Console.WriteLine(diagnostic.Exception);
    }

    public void OnError(Exception error) { }
    public void OnCompleted() { }
}

// Keep subscriptions alive while performing conversions.
// Dispose them when diagnostics are no longer needed.
```

The example uses the following reusable observer:

```csharp
public sealed class DiagnosticObserver<T> : IObserver<T>
{
    private readonly Action<T> onNext;

    public DiagnosticObserver(Action<T> onNext)
    {
        this.onNext = onNext;
    }

    public void OnNext(T value) => onNext(value);
    public void OnError(Exception error) { }
    public void OnCompleted() { }
}
```

::: tip
Subscribe before starting the conversion to capture all diagnostic events.

Dispose the subscriptions when they are no longer needed.
:::

## Image processing diagnostics

Image processing failures are reported through the `Image.Failed` event.

The following outcomes are available:

| Outcome | Description |
| :------ | :---------- |
| `ResourceUnavailable` | The image resource could not be retrieved. |
| `InvalidData` | The image resource contains invalid or malformed data. |
| `UnsupportedFormat` | The image format is unsupported or could not be identified. |
| `ProcessingFailed` | The image could not be processed or embedded in the Word document. |

Use the constants defined in `HtmlToOpenXmlTelemetry.Outcomes` when handling diagnostics programmatically.

The `Outcome` property provides a stable identifier, while `Message` provides additional information about the failure.

## Diagnostic information

Each diagnostic is represented by a `ConversionDiagnostic` instance.

| Property | Description |
| :------- | :---------- |
| `TraceId` | Identifier of the current .NET activity, when available. |
| `Outcome` | Identifies the failure category. |
| `Message` | Provides a human-readable description of the failure. |
| `ElementId` | The `id` attribute of the originating HTML element, when present. |
| `ElementPath` | Path identifying the affected element within the HTML document, if available. |
| `Exception` | The exception associated with the failure, when available. |

### Identifying the affected element

When an image fails to load or process, the diagnostic may include information identifying the originating HTML element.

* `ElementId` contains the element's HTML `id` attribute, when present.
* `ElementPath` provides a structural path to the element within the
  HTML document, allowing it to be located even without an `id` attribute.

These properties can help identify problematic resources in documents containing multiple images.

### Correlating diagnostics

The `TraceId` property contains the identifier of the current `System.Diagnostics.Activity`, when available.

Applications using distributed tracing can use this identifier to correlate conversion diagnostics with other operations.

If no activity is active, `TraceId` is `null`.

For example:

```csharp
using var activity = new Activity("DocumentConversion").Start();

// Perform the HTML-to-Word conversion here.
```

Diagnostics emitted during the conversion will include the activity's trace identifier.

## Diagnostic coverage

Not every conversion issue produces a diagnostic event.

Currently, telemetry focuses on image processing failures, including resource retrieval, unsupported formats, and image processing errors.

Invalid HTML, unsupported CSS properties, and other conversion limitations are not reported through this mechanism.

Applications requiring comprehensive HTML or CSS validation should perform it separately.
