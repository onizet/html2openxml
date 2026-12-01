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
        var matrix = new mth.Matrix();

        foreach (var row in node.ChildNodes.Where(c => c.NodeName == "MTR"))
        {
            var matrixRow = new mth.MatrixRow();

            foreach (var cell in row.ChildNodes.Where(c => c.NodeName == "MTD"))
            {
                var childElements = Build(context, cell.ChildNodes.OfType<IElement>()).ToList();
                if (childElements.Count == 0)
                    childElements = [RunExpression.CreatePreservedSpaceRun(string.Empty)];

                matrixRow.AppendChild(
                    new mth.Base(childElements));
            }

            matrix.AppendChild(matrixRow);
        }

        return [matrix];
    }
}