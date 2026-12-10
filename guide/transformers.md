---
url: /html2openxml/guide/transformers.md
description: Guide for variable replacement and document transformers.
---
The `VariableTransformer` replaces template variables enclosed in double curly braces before the HTML is converted into OpenXML.

This makes it easy to build reusable document templates while keeping the content in HTML.

## Basic Usage

Register a `VariableTransformer` on the converter and provide the variables to replace:

```csharp
converter.Transformers.Add(
    new VariableTransformer(
        ("ReportTitle", "Annual Report"),
        ("ClientName", "Contoso"),
        ("ReportDate", DateTime.Today)
    )
);
```

HTML:

```html
<h1>{{ ReportTitle }}</h1>
<p>Prepared for {{ ClientName }}</p>
```

Output:

```text
Annual Report
Prepared for Contoso
```

## Formatting Values

Variables can optionally specify a .NET format string.

HTML:

```html
<p>{{ ReportDate:dd MMM yyyy }}</p>
<p>{{ Amount:C }}</p>
<p>{{ Percentage:P1 }}</p>
```

Variables:

```csharp
converter.Transformers.Add(
    new VariableTransformer(
        ("ReportDate", DateTime.Today),
        ("Amount", 1234.56m),
        ("Percentage", 0.875)
    )
);
```

Output:

```text
21 Nov 2026
€1,234.56
87.5 %
```

Formatting is applied when the variable value implements `IFormattable`.

## Escaping Variables

Prefix the opening braces with `\` to prevent replacement.

HTML:

```html
<p>\{{ ReportTitle }}</p>
```

Output:

```text
{{ ReportTitle }}
```

This is useful when documenting the variable syntax itself.

## Variable Locations

By default, variables are replaced only in text content.

```csharp
var transformer = new VariableTransformer(
    ("ClientName", "Contoso")
);
```

HTML:

```html
<p>Hello {{ ClientName }}</p>
```

Output:

```text
Hello Contoso
```

### Replace Text Content

```csharp
transformer.Mode = VariableTransformerMode.Content;
```

Replaces variables found in text nodes.

### Replace Attributes

```csharp
transformer.Mode = VariableTransformerMode.Attributes;
```

Replaces variables found in HTML attributes.

HTML:

```html
<img src="{{ LogoUrl }}" />
```

### Replace Content and Attributes

```csharp
transformer.Mode = VariableTransformerMode.All;
```

Replaces variables in both text content and attributes.

## Missing Variables

Variables that cannot be resolved are left unchanged.

HTML:

```html
<p>{{ UnknownVariable }}</p>
```

Output:

```text
{{ UnknownVariable }}
```

## Example

```csharp
converter.Transformers.Add(
    new VariableTransformer(
        ("CompanyName", "Contoso"),
        ("ReportDate", DateTime.Today),
        ("Author", "John Doe")
    )
);

converter.Parse("""
    <h1>{{ CompanyName }}</h1>
    <p>Generated on {{ ReportDate:dd MMM yyyy }}</p>
    <p>Author: {{ Author }}</p>
    """);
```

Result:

```text
Contoso
Generated on 21 Nov 2026
Author: John Doe
```
