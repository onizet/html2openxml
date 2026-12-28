# Changelog

## 4.5.1

- Fix a crash when a `rowSpan` exceeds the remaining row count.
- Exclude processing of those html tags which don't have OpenXml equivalent: `object`, `embed`, `map`, `area`

## 4.5.0

- Add `OfflineWebRequest` to disable external resource retrieval.
- Harden `DefaultWebRequest` with `AllowLocalFiles`, `MaxResourceSize`, and per-request `Timeout`.
  - **[BREAKING CHANGE]** Local file access is now disabled by default. Set `AllowLocalFiles=true` to enable it.
  - **[BREAKING CHANGE]** When `AllowLocalFiles` is enabled with a local `BaseImageUrl`, file access (including absolute paths) is restricted to the base directory and its subdirectories.
- Add telemetry for monitoring image retrieval.
- Fix MIME type validation to reject unrecognized image resources.
- Remove orphaned `ImagePart` when image persistence fails.
- Stop exposing source URLs in image metadata.
- Add support for CSS `table-layout: fixed`.
- Improve column width inference for automatic table layout (`table-layout: auto`) #38.
- Fix incorrect handling of combined `rowspan` and `colspan` in carried row spans.

## 4.4.0

- Add VariableTransformer for HTML templating
- Add MathML Core support
- Add Multi-column section support through the CSS attribute `column-count`.

## 4.3.0

- New `WordDocumentFactory.Create(orientation, paperSize)` helper.
- New `WordDocumentFactory.AddPage(orientation, paperSize)` helper.
- New `WordDocumentFactory.AddPageBreak()` helper.
- Add extensibility capabilities to the converter: `Transformers`, `ParserConfigurators` and `NodeProcessors`.
- New `LoadDocumentAsync(html)` which allow parsing once and converting multiple times.
- Image size expressed in percentage (max-width) consider the current page width (orientation and different paper size than A4).
- Image widths are automatically constrained to prevent overflow of the page.
- Fix SVG appended to the body rather than in the footer/header.

- **[BREAKING CHANGE]** Remove the non-standard attribute `page-orientation` on the body to change the orientation. Use `AddPage()` instead.
- Stop mutating the `HttpClient` in `DefaultWebRequest`.
- Remove `ILogger` from `DefaultWebRequest` which removes one extra package dependency.
- Prefer `converter.UseCssInliner()` rather than creating a new instance of `CssStyleHtmlConverter`.

## 4.2.0

Ease of Use Improvements:

- New `WordDocumentFactory.Create()` helper.
- New `HtmlConverter(WordProcessingDocument)` constructor overload.
- Automatic creation of missing document structure (`MainDocumentPart`, `Body`).
- New `PageOrientation` support for document creation.
- Introduce a new companion library: `HtmlToOpenXml.CssInliner`

- Improve numbering list items which do not inherit styling from the parent list #252
- Fix text-align: left being ignored- #263, thanks to @cyril265
- Numbering list now support border style.
- Fix indentation and hanging of nested paragraph in numbering list.
- Improve code robustness and quality

## 4.1.0

- Support CSS shorthand for `border` style, co-authored with @AyUsH18102001.
- Indent listnode elements to compensate for margin-left in list elements (#250, another thanks to @AyUsH18102001)
- Rewriting of the parsing `style` attribute to reduce memory pressure and a faster execution. This is the hotest class of this library.
- Rewriting of the Data URI (inline base64 images) to use optimised parsing and short-circuit if the URI is not an image.

## 4.0.0

- **New official NuGet feed**: Please update your bookmark to: [HtmlToOpenXml](https://www.nuget.org/packages/HtmlToOpenXml) (removing the .dll suffix)

- **[BREAKING CHANGE]** We have introduced Styling Isolation for predictable, robust output for `table` tags.
Consequently, direct styles (e.g., font color, size) applied to the container of the table will no longer automatically cascade into the converted table structure.
- **[BREAKING CHANGE]** Remove the obsolete ParseAsync() public methods, marked 2 years ago
- **[BREAKING CHANGE]** Code clarification. Renaming of those properties:
  - `DefaultStyles.FooterStyle` -> `ParagraphFooterStyle`
  - `DefaultStyles.HeaderStyle` -> `ParagraphHeaderStyle`
  - `DefaultStyles.Paragraph` -> `ParagraphBodyStyle`.
- Prevent Table Elements Shading Style from Parent Styles Cascading - #241
- Fix parsing css styles with encoded quote #239
- Fixed XML corruption when converting border-styled paragraphs containing multiple runs
- Integrate NuSpec.AI to generate an AI-context-optimized map of this library.
- Improve the overall XML comment for the public API
- Improve the technical documentation (replacing the wiki)
- Fix whitespace-only sandwichwed between two runs #240
- Table border=0 now correctly suppresses outside borders #238

Many thanks to @AyUsH18102001 for all his support and PRs.

## 3.5.0

- Support css margin/padding inline/block
- Bump AngleSharp to 1.5 due to CVE

## 3.4.0

- Numbering list now support `list-style-type: dash`
- Add support for custom bullet symbols `list-style-type: '✅'` thanks to @AlexAbd1990
- Minor internal optimisations

## 3.3.2

- Supports Greek numbering in ordered lists (upper-greek / lower-greek) #227
- Fix nested table in list not filing the full width space #225
- Fix remove extra whitespace when parsing nested span #224

## 3.3.1

- Improve parsing to correctly handle spaces in css style #222

## 3.3.0

- Rewriting of parsing to use `Span<char>` instead of Regex for +25% performance gain 🚀
- Set Timeout on remaining Regex to prevent any DoS attack
- Remove extra border space in table #156
- Added .NET 10 as an explicit target
- Fix page break. Add support for `break-before` and `break-after` css style #220
- Support registering custom bookmark with `data-bookmark` #219

## 3.2.8

- Fix a fatal crash when trying to convert multiple images #215
- New feature to allow to reference external image instead of embedding them #216
- Fix a potential issue on image streams that are disposed too early.
- Support table col with percentage width #206

## 3.2.7

- Fix handling Uri with an anchor #209
- New option DefaultStyles.NumberedHeadingStyle to support an alternate heading style #210

## 3.2.6

(wrong packaging, same code as 3.2.5)

## 3.2.5

- Fix a crash with the new whitespace handling introduced in 3.2.3 #191
- Fix crash when the html contains 2 images with identical source path #193
- Support margin auto for table alignment #194
- Fix handling whitespace between runs #195
- Whitelist more mime-types as specified by the IANA standard #196
- Support EMF file #196
- Correct handling of `figcaption` (allow nested phrasings) #197
- Numbering list now supports type attribute `<ol type="1|a|A|i|I">` #198
- Always restart nested numbering list #198
- Fix table borders being removed even when the specified word table style has borders #199
- Defensive code when download image stream is truncated #201
- Table inside list is constrained to not exceed page margin #202
- Table now supports width:auto for auto-fit content #202

## 3.2.4

- Fix a crash with the new whitespace handling introduced in 3.2.3 #191
- Table inside list must be aligned with the list item #192

## 3.2.3

- Improve support of table alignment #187
- Fix a crash if a span is empty
- Heading with only digits should not be considered as a numbering #189
- Fix whitespaces inserted between spans #179 and #185
- Support percentage size (typically width:100%) for img node #188

## 3.2.2

- Supports a feature to disable heading numbering #175
- Support center image with margin auto #171
- Support deprecrated align attribute for block #171
- Fix parsing of style attribute with a key with no value
- Improve parsing of style attribute to avoid an extra call to HtmlDecode
- Extend support of nested list for non-W3C compliant html #173
- Change way to apply table 100% width
- Allow to apply percentage widths cells

## 3.2.1

- Fix indentation of numbering list #166
- Bordered container must render its content with one bordered frame #168
- Fix serialisation of the "Harvard" style for lower-roman list
- Fix ParseHeader/Footer where input with multiple paragraphs output only the latest
- Ensure to apply default style for paragraphs, to avoid a paragraph between 2 list is mis-guessed

## 3.2.0

- Add new public API to allow parsing into Header and Footer #162. Some API methods as been flagged as obsolete with a clear message of what to use instead.
  This is not a breaking changes as it keep existing behaviour.
- Add support for `SVG` format (either from img src or the SVG node tag)
- Automatically create the `_top` bookmark if needed
- Fix a crash when a hyperlink contains both `img` and `figcation`
- Fix a crash when `li` is empty #161

## 3.1.1

- Fix respecting layout with `div`/`p` ending with line break #158
- Prevent crash when header/footer is incomplete and parsing image #159
- Fix combining 2 runs separated by a break, 2nd line should not be prefixed by a space

## 3.1.0

- Fix table Cell borders are wrongly applied on the run #156
- Correctly handle RTL layout for text, list, table and document scope #86 #66
- Support property line-height #52
- Fallback to `background` style attribute as many users use this simplified attribute version
- In `HtmlDomExpression.CreateFromHtmlNode`, use the correct casting to `IElement` rather than `IHtmlElement`, to prevent crash if `svg` node is encountered

## 3.0.1

- Ensure to count existing images from header and footer too #113
- Preserve line break pre for OSX/Windows
- Prevent a crash when the provided style is missing its type
- Defensive code to avoid 2 rowSpan+colSpan with a cell in between to crash #59

## 3.0.0

- AngleSharp is now the backend parser for Html
- Refactoring to use the Interpreter/Composite design pattern, which ease the code maintenance
- Lots of new unit test cases (190+)
- Rewriting of `list` (correct handling of nested style, restarting numbers and consecutive)
- Rewriting of `table` (row span, col span, col tags driving styles)
- Parallel download of images at early stage of the parsing.

## 2.4.2

- Fix signing the assembly
- Enable Nullable reference types
- support latest version of OpenXML SDK (3.1.0) which introduces breaking changes, but also support embedding SVG and JPEG2000 files.
- fix caching the provisioned images
- drop support for .Net Standard 1.3

## 2.4.0 and 2.4.1

do not use as the signing assembly was in failure #138

## 2.3.0

- better table border style
- keep processing html even if downloading image generates an error
- support for styling OL, UL and LI elements

## 2.2.0

- support latest version of OpenXML SDK (2.12.0) which introduces an API to add an OpenXmlElement to the correct XSD order
- restore support for .NET 4.6+, Net Standard 1.3+
- use cleaner name for base-64 images description

## 2.1.0

- support latest version of OpenXML SDK (2.11.0+) which fix fatal issue
- drop support for .NET 4.0, .Net Standard 1.4

## 2.0.3

- optimize number of nested list numbering (thanks to BenGraf)
- fix an issue where some styles weren't being applied
- fix reading JPEG images with SOF2 progressive DCT encoding

## 2.0.2

- fix nested list numbering

## 2.0.1

- fix manual provisioning of images
- img respect both border attribute and border style attribute

## 2.0.0

This brings .Net Core support:

- better inline styling
- numbering list with nested list is more stable
- allow parsing unit with decimals
- color can be either rgb(a), hsl(a), hex or named color.
- parser is more stable

## Pre 1.6.0

- imported from codeplex.com
