---
url: /html2openxml/guide/mathml.md
description: Conversion of Math expressions into OMML
---
HtmlToOpenXml supports conversion of **MathML Core** expressions into native **OpenXML Math** (`oMath`) objects.

Unlike image-based approaches, equations are exported as real Microsoft Word equations and remain editable through Word's built-in equation editor.

## Example

### Input

```html
<math display="block">
<mrow>
  <munderover>
    <mo>∑</mo>
    <mi>i</mi>
    <mi>n</mi>
</munderover>
</mrow>
<msup>
    <mi>i</mi>
    <mn>2</mn>
</msup>
</math>
```

![Math Sample](/images/omml.png)

### Result

The MathML expression is converted into a native Word equation equivalent to:

```txt
a
─
b
```

The generated equation remains fully editable in Microsoft Word.

## Supported Elements

| Element | Description |
| :--- | :--- |
| `math` | Root math element |
| `mrow` | Group of expressions |
| `mi` | Mathematical identifier |
| `mn` | Number |
| `mo` | Operator |
| `mtext` | Text |
| `ms` | String literal |
| `msqrt` | Square root |
| `mroot` | Root with index |
| `mfrac` | Fraction |
| `msub` | Subscript |
| `msup` | Superscript |
| `msubsup` | Subscript and superscript |
| `munder` | Under limit |
| `mover` | Over limit |
| `munderover` | Under and over limits |
| `mfenced` | Fenced expression |
| `mspace` | Explicit spacing |
| `mstyle` | Style inheritance |
| `mphantom` | Invisible expression with preserved layout |
| `mtable` | Matrix and table layout |

## Display Modes

### Inline Equations

Inline equations are inserted into the current paragraph.

```html
<p>
  Einstein's equation:
  <math>
    <mi>E</mi>
    <mo>=</mo>
    <mi>m</mi>
    <msup>
      <mi>c</mi>
      <mn>2</mn>
    </msup>
  </math>
</p>
```

![Inline Math Run](/images/inline-omml.png)

### Block Equations

Block equations are emitted as standalone equation paragraphs.

```html
<math display="block">
  ...
</math>
```

## Styling

MathML style attributes are translated to the closest OpenXML equivalent.

### Example

```html
<mstyle mathcolor="red" mathsize="20pt">
  <mi>x</mi>
</mstyle>
```

### Supported Attributes

| Attribute | Description |
| :---------- | :----------- |
| `mathcolor` | Text color |
| `mathbackground` | Background color |
| `mathsize` | Font size |
| `mathvariant` | Normal, italic or bold variants |
| `style` | Standard CSS styling |

Common CSS properties such as `color`, `background-color`, and `font-size` are also supported.

Style definitions cascade through nested MathML structures using the same inheritance model used throughout the HTML conversion pipeline.

## N-ary Operators

The following operators are converted to native OpenXML n-ary constructs whenever possible:

* `∑` (Summation)
* `∏` (Product)
* `∐` (Coproduct)
* `∫` (Integral)
* `∬` (Double Integral)
* `∭` (Triple Integral)
* `∮` (Contour Integral)
* `∯`
* `∰`
* `⋃` (Union)
* `⋂` (Intersection)
* `⋁`
* `⋀`

### Example

```html
<munderover>
  <mo>∑</mo>
  <mi>i=0</mi>
  <mi>n</mi>
</munderover>
```

This is converted into a native Word summation operator with lower and upper limits.

## Extensibility

HtmlToOpenXml provides extension points that allow custom processors to participate in document generation.

These extension points can be used to add support for additional mathematical syntaxes. For example, a custom processor may translate TeX or LaTeX expressions into MathML before the content is converted to native OpenXml equations.

```text
TeX
  ↓
MathML Core
  ↓
OpenXML Math
```

This approach keeps HtmlToOpenXml focused on a single mathematical representation while allowing additional syntaxes to be supported through extensions.

## Limitations

The current implementation focuses on the MathML Core specification.

Elements outside of MathML Core may not yet be supported and will be added progressively based on user feedback and real-world usage.

If an unsupported element is encountered, HtmlToOpenXml will continue processing the surrounding document whenever possible.
