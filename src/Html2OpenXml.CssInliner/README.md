
# HtmlToOpenXml.CssInliner

An extension for [HtmlToOpenXml](https://www.nuget.org/packages/HtmlToOpenXml) that applies CSS rules from external stylesheets and `<style>` tags as inline styles before converting HTML to Word documents.

## Usage

Enable CSS inlining on your converter:

```csharp
converter.UseCssInliner();
````

By default, both external stylesheets and internal `<style>` are processed.

To process only internal `<style>` tags and ignore external stylesheets:

```csharp
converter.UseCssInliner(CssProcessingMode.InternalOnly);
````
