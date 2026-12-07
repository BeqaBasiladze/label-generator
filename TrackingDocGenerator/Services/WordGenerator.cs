using System;
using System.Collections.Generic;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackingDocGenerator.Models;

namespace TrackingDocGenerator.Services
{
    /// <summary>
    /// Builds a .docx file with parcel labels: a 2 x 8 table (16 labels) per A4 page.
    /// Uses the Open XML SDK (MIT license).
    /// </summary>
    public class WordGenerator
    {
        private const int Columns = 2;
        private const int Rows = 8;
        private const int PageSize = Columns * Rows;

        // Sizes in twentieths of a point (twips): A4 page, 0.5 inch margins.
        private const int PageWidth = 11906;
        private const int PageHeight = 16838;
        private const int Margin = 720;
        private const int ColumnWidth = (PageWidth - 2 * Margin) / Columns;

        private const string FontName = "Segoe UI";
        private const string FontSize = "28"; // half-points, i.e. 14 pt

        public void GenerateLabel(string outputPath, List<TrackingInfo> items)
        {
            using (var document = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document))
            {
                var mainPart = document.AddMainDocumentPart();
                var body = new Body();

                for (int i = 0; i < items.Count; i += PageSize)
                {
                    var pageItems = items.GetRange(i, Math.Min(PageSize, items.Count - i));
                    body.Append(CreateLabelTable(pageItems));

                    if (i + PageSize < items.Count)
                        body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page })));
                }

                // Word expects the body to end with a paragraph; keep it tiny so it never spills onto a new page.
                body.Append(new Paragraph(
                    new ParagraphProperties(
                        new SpacingBetweenLines { Before = "0", After = "0", Line = "20", LineRule = LineSpacingRuleValues.Exact })));

                body.Append(new SectionProperties(
                    new PageSize { Width = (UInt32Value)(uint)PageWidth, Height = (UInt32Value)(uint)PageHeight },
                    new PageMargin
                    {
                        Top = Margin,
                        Bottom = Margin,
                        Left = (UInt32Value)(uint)Margin,
                        Right = (UInt32Value)(uint)Margin,
                        Header = 0U,
                        Footer = 0U,
                        Gutter = 0U
                    }));

                mainPart.Document = new Document(body);
                mainPart.Document.Save();
            }
        }

        private static Table CreateLabelTable(List<TrackingInfo> pageItems)
        {
            var table = new Table(
                new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableJustification { Val = TableRowAlignmentValues.Center },
                    // Order of child elements matters for Word (it follows the Open XML schema).
                    new TableBorders(
                        new TopBorder { Val = BorderValues.Single, Size = 4U },
                        new LeftBorder { Val = BorderValues.Single, Size = 4U },
                        new BottomBorder { Val = BorderValues.Single, Size = 4U },
                        new RightBorder { Val = BorderValues.Single, Size = 4U },
                        new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4U },
                        new InsideVerticalBorder { Val = BorderValues.Single, Size = 4U }),
                    new TableLayout { Type = TableLayoutValues.Fixed }));

            var grid = new TableGrid();
            for (int c = 0; c < Columns; c++)
                grid.Append(new GridColumn { Width = ColumnWidth.ToString() });
            table.Append(grid);

            int current = 0;
            for (int r = 0; r < Rows; r++)
            {
                var row = new TableRow();
                for (int c = 0; c < Columns; c++)
                {
                    TrackingInfo item = current < pageItems.Count ? pageItems[current++] : null;
                    row.Append(CreateLabelCell(item));
                }
                table.Append(row);
            }

            return table;
        }

        private static TableCell CreateLabelCell(TrackingInfo item)
        {
            var paragraph = new Paragraph(
                new ParagraphProperties(new SpacingBetweenLines { Before = "0", After = "0" }));

            if (item != null)
            {
                string[] lines =
                {
                    $"Sender: {item.Sender}",
                    $"Receiver: {item.Receiver}",
                    $"Weight: {item.Weight}",
                    $"Order ref: {item.TrackingNumber}"
                };

                var run = new Run(new RunProperties(
                    new RunFonts { Ascii = FontName, HighAnsi = FontName, ComplexScript = FontName, EastAsia = FontName },
                    new FontSize { Val = FontSize },
                    new FontSizeComplexScript { Val = FontSize }));

                for (int i = 0; i < lines.Length; i++)
                {
                    if (i > 0)
                        run.Append(new Break());
                    run.Append(new Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve });
                }

                paragraph.Append(run);
            }

            return new TableCell(
                new TableCellProperties(new TableCellWidth { Width = ColumnWidth.ToString(), Type = TableWidthUnitValues.Dxa }),
                paragraph);
        }
    }
}
