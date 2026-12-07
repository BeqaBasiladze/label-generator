using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackingDocGenerator.Models;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace TrackingDocGenerator.Services
{
    /// <summary>
    /// Builds a .docx file for TANEX A4 label sheets: 3 x 7 labels of 70 x 42.4 mm,
    /// no gaps and no page margins. Each label has the parcel data and a Code 128
    /// barcode of the tracking number. Uses the Open XML SDK (MIT license).
    /// </summary>
    public class WordGenerator
    {
        private const int Columns = 3;
        private const int RowsPerPage = 7;
        public const int LabelsPerPage = Columns * RowsPerPage;

        // Word measures in twips (1/20 pt): 1 mm = 56.69 twips. A4 = 210 x 297 mm.
        private const int PageWidth = 11906;
        private const int PageHeight = 16838;
        private static readonly int[] ColumnWidths = { 3969, 3969, 3968 }; // 70 mm each, 210 mm in total
        // 42.4 mm would be 2404; 2402 leaves room for the hidden end-of-document paragraph,
        // so a full last sheet never creates an empty extra page (0.2 mm per sheet in total).
        private const uint RowHeight = 2402;
        private const short CellPaddingX = 170; // 3 mm: also the barcode quiet zone

        // Drawing sizes are in EMU: 1 mm = 36000 EMU.
        private const long EmuPerMm = 36000;
        private const double PreferredModuleMm = 0.254; // 10 mil: 6 dots on a 600 dpi printer
        private const double MaxBarcodeWidthMm = 62;
        private const double BarcodeHeightMm = 11;

        private const string FontName = "Segoe UI";
        private const string FontSize = "20"; // half-points, i.e. 10 pt

        public void GenerateLabel(string outputPath, List<TrackingInfo> items)
        {
            using (var document = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document))
            {
                var mainPart = document.AddMainDocumentPart();
                AddSettings(mainPart);

                int pages = Math.Max(1, (items.Count + LabelsPerPage - 1) / LabelsPerPage);
                var table = CreateTable();
                uint drawingId = 1;
                int index = 0;

                for (int r = 0; r < pages * RowsPerPage; r++)
                {
                    var row = new TableRow(new TableRowProperties(
                        new CantSplit(),
                        new TableRowHeight { Val = RowHeight, HeightType = HeightRuleValues.Exact }));

                    for (int c = 0; c < Columns; c++)
                    {
                        TrackingInfo item = index < items.Count ? items[index] : null;
                        index++;
                        row.Append(CreateLabelCell(mainPart, item, ColumnWidths[c], ref drawingId));
                    }

                    table.Append(row);
                }

                var body = new Body(
                    table,
                    // Word requires a paragraph after a table; make it hidden and tiny.
                    new Paragraph(new ParagraphProperties(
                        new SpacingBetweenLines { Before = "0", After = "0", Line = "12", LineRule = LineSpacingRuleValues.Exact },
                        new ParagraphMarkRunProperties(new Vanish(), new FontSize { Val = "2" }))),
                    new SectionProperties(
                        new PageSize { Width = (UInt32Value)(uint)PageWidth, Height = (UInt32Value)(uint)PageHeight },
                        new PageMargin { Top = 0, Bottom = 0, Left = 0U, Right = 0U, Header = 0U, Footer = 0U, Gutter = 0U }));

                mainPart.Document = new Document(body);
                mainPart.Document.Save();
            }
        }

        private static void AddSettings(MainDocumentPart mainPart)
        {
            var settingsPart = mainPart.AddNewPart<DocumentSettingsPart>();
            settingsPart.Settings = new Settings(
                // Word 2013+ layout mode, so the table starts exactly at the paper edge.
                new Compatibility(new CompatibilitySetting
                {
                    Name = CompatSettingNameValues.CompatibilityMode,
                    Uri = "http://schemas.microsoft.com/office/word",
                    Val = "15"
                }),
                // Keep barcode images sharp: Word must not recompress them on save or PDF export.
                new DoNotAutoCompressPictures());
            settingsPart.Settings.Save();
        }

        private static Table CreateTable()
        {
            // Child order follows the Open XML schema; Word rejects other orders.
            var table = new Table(new TableProperties(
                new TableWidth { Width = PageWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableIndentation { Width = 0, Type = TableWidthUnitValues.Dxa },
                new TableLayout { Type = TableLayoutValues.Fixed },
                new TableCellMarginDefault(
                    new TopMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new TableCellLeftMargin { Width = CellPaddingX, Type = TableWidthValues.Dxa },
                    new BottomMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new TableCellRightMargin { Width = CellPaddingX, Type = TableWidthValues.Dxa })));

            var grid = new TableGrid();
            foreach (int width in ColumnWidths)
                grid.Append(new GridColumn { Width = width.ToString() });
            table.Append(grid);

            return table;
        }

        private static TableCell CreateLabelCell(MainDocumentPart mainPart, TrackingInfo item, int width, ref uint drawingId)
        {
            var cell = new TableCell(new TableCellProperties(
                new TableCellWidth { Width = width.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }));

            if (item == null)
            {
                cell.Append(new Paragraph());
                return cell;
            }

            cell.Append(
                TextParagraph($"Sender: {item.Sender}", JustificationValues.Left, false),
                TextParagraph($"Receiver: {item.Receiver}", JustificationValues.Left, false),
                TextParagraph($"Weight: {item.Weight}", JustificationValues.Left, false));

            if (!string.IsNullOrEmpty(item.TrackingNumber))
            {
                cell.Append(BarcodeParagraph(mainPart, item.TrackingNumber, drawingId++));
                cell.Append(TextParagraph(item.TrackingNumber, JustificationValues.Center, true));
            }

            return cell;
        }

        private static Paragraph TextParagraph(string text, JustificationValues alignment, bool bold)
        {
            var runProperties = new RunProperties(
                new RunFonts { Ascii = FontName, HighAnsi = FontName, ComplexScript = FontName, EastAsia = FontName });
            if (bold)
                runProperties.Append(new Bold());
            runProperties.Append(new FontSize { Val = FontSize }, new FontSizeComplexScript { Val = FontSize });

            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { Before = "0", After = "0" },
                    new Justification { Val = alignment }),
                new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static Paragraph BarcodeParagraph(MainDocumentPart mainPart, string trackingNumber, uint drawingId)
        {
            byte[] png = BarcodeGenerator.CreateCode128Png(trackingNumber, out int moduleCount);

            var imagePart = mainPart.AddImagePart(ImagePartType.Png);
            using (var stream = new MemoryStream(png))
                imagePart.FeedData(stream);

            // Standard 0.254 mm bars when they fit; narrower bars for long tracking numbers.
            double widthMm = Math.Min(moduleCount * PreferredModuleMm, MaxBarcodeWidthMm);
            long cx = (long)(widthMm * EmuPerMm);
            long cy = (long)(BarcodeHeightMm * EmuPerMm);

            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { Before = "60", After = "20" },
                    new Justification { Val = JustificationValues.Center }),
                new Run(CreateInlineImage(mainPart.GetIdOfPart(imagePart), drawingId, cx, cy)));
        }

        private static Drawing CreateInlineImage(string relationshipId, uint id, long cx, long cy)
        {
            var picture = new PIC.Picture(
                new PIC.NonVisualPictureProperties(
                    new PIC.NonVisualDrawingProperties { Id = 0U, Name = $"barcode{id}.png" },
                    new PIC.NonVisualPictureDrawingProperties()),
                new PIC.BlipFill(
                    new A.Blip { Embed = relationshipId },
                    new A.Stretch(new A.FillRectangle())),
                new PIC.ShapeProperties(
                    new A.Transform2D(
                        new A.Offset { X = 0L, Y = 0L },
                        new A.Extents { Cx = cx, Cy = cy }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

            var inline = new DW.Inline(
                new DW.Extent { Cx = cx, Cy = cy },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = id, Name = $"Barcode {id}" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(new A.GraphicData(picture) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U
            };

            return new Drawing(inline);
        }
    }
}
