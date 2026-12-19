---
url: /html2openxml/guide/composition.md
description: >-
  Control page breaks, orientation, paper size, and multi-column layouts in Word
  documents.
---
HtmlToOpenXml provides several ways to control the layout and flow of generated Word documents. You can insert page breaks, change page orientation and paper size, or arrange content into multiple columns using C# methods or CSS-like properties.

## Page Breaks

Page breaks allow you to start content on a new page, making them useful for separating chapters, appendices, or other document sections.

### Programmatic Page Breaks

Insert a page break at the current position in the document:

```csharp
converter.AddPageBreak();
```

### HTML-Driven Page Breaks

Page breaks can also be controlled directly from HTML using the `page-break-before` and `page-break-after` CSS properties.

To start an element on a new page:

```html
<div style="page-break-before: always">
  Appendix A
</div>
```

To insert a page break after an element:

```html
<div style="page-break-after: always">
  End of chapter
</div>
```

Both properties accept the value `always` and are supported on common HTML elements, including `div`, `p`, `pre`, `span`, `body`, and HTML5 semantic elements such as `section`, `article`, `header`, and `footer`.

***

## Multi-Column Layout

Multi-column layouts allow content to flow across two or more columns, similar to newspapers, newsletters, or magazine articles.

HtmlToOpenXml supports the following CSS properties:

* `column-count`: Specifies the number of columns.
* `column-gap`: Defines the spacing between columns.
* `break-before: column`: Starts content in the next column.

### Creating Columns

Use `column-count` to divide content into multiple columns:

```html
<div style="column-count: 2">
  <p>Content in the first column...</p>
  <p>Additional content flows automatically into the next column.</p>
</div>
```

The content flows naturally between columns according to Word's layout engine.

### Adjusting Column Spacing

Use `column-gap` to control the spacing between columns:

```html
<div style="column-count: 3; column-gap: 1cm">
  <p>First paragraph...</p>
  <p>Second paragraph...</p>
  <p>Third paragraph...</p>
</div>
```

The `column-gap` property accepts CSS length values.

### Inserting Column Breaks

To explicitly start content in the next column, use `break-before: column`:

```html
<div style="column-count: 2">
  <p>Content in the first column.</p>

  <p style="break-before: column">
    Content starts in the second column.
  </p>
</div>
```

This is useful when you want precise control over where a new column begins rather than relying on automatic content flow.

> **Note:** Unlike page breaks, which start a new page, column breaks move content to the next column within a multi-column layout. Column breaks are intended for use with `column-count`.

### Limitations

Unlike CSS multi-column layouts in web browsers, Word implements columns at the document section level.

Consequently:

* **Nested columns are not supported.** A multi-column layout cannot contain another independent multi-column layout.
* Column layouts apply to the document's main body.
* Column distribution and pagination are handled by Word and may vary depending on content and page dimensions.

For predictable results, use separate, non-nested elements when switching between column layouts.

***

## Page Orientation and Paper Size

Documents often require a mixture of portrait and landscape pages.

Typical scenarios include:

* Wide tables
* Financial statements
* Large diagrams and charts
* Technical appendices

### Adding a Landscape Page

```csharp
converter.AddPage(PageOrientation.Landscape);
```

### Adding a Portrait Page

```csharp
converter.AddPage(PageOrientation.Portrait);
```

A new page is always created, even when the requested orientation matches the current page orientation.

### Specifying a Paper Size

When creating a new page, you can also specify its paper size:

```csharp
converter.AddPage(
    PageOrientation.Landscape,
    PaperSize.A3);
```

### Supported Paper Sizes

The following paper sizes are available:

```csharp
PaperSize.A3
PaperSize.A4
PaperSize.A5
PaperSize.A6
PaperSize.B3
PaperSize.B4
PaperSize.B5
PaperSize.B6
PaperSize.Letter
PaperSize.Legal
```

***

## Creating a New Document

`WordDocumentFactory.Create()` allows you to initialize a document with a specific paper size and orientation.

### A4 Portrait

```csharp
using var document = WordDocumentFactory.Create(
    stream,
    PageOrientation.Portrait,
    PaperSize.A4);
```

### Letter Landscape

```csharp
using var document = WordDocumentFactory.Create(
    stream,
    PageOrientation.Landscape,
    PaperSize.Letter);
```
