/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Matrix/Table <c>mtable</c>.
/// </summary>
sealed class MatrixExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        // align the matrix with the preceding operator (e.g., '=')
        var matrix = new mth.Matrix(
            new mth.MatrixProperties(
                new mth.BaseJustification { Val = mth.VerticalAlignmentValues.Center })
        );

        foreach (var row in node.ChildNodes.Where(c => c.NodeName.Is("MTR")))
        {
            var matrixRow = new mth.MatrixRow();

            foreach (var cell in row.ChildNodes.Where(c => c.NodeName.Is("MTD")))
            {
                var childElements = BuildChildren(context, cell.ChildNodes.OfType<IElement>()).ToList();
                if (childElements.Count == 0)
                {
                    // avoid an empty cell
                    childElements = [RunExpression.CreatePreservedSpaceRun(" ")];
                }

                matrixRow.AppendChild(
                    new mth.Base(childElements));
            }

            matrix.AppendChild(matrixRow);
        }

        return [matrix];
    }
}