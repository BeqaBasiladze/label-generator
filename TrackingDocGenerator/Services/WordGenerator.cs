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
    /// Builds a .docx file for TANEX A4 label sheets 3 x 7 (same layout as Avery L7160):
    /// labels of 63.5 x 38.1 mm, 15.1 mm top margin, 7.2 mm left margin, 2.5 mm gap between
    /// columns, no gap between rows. Each label has the parcel data and a Code 128 barcode
    /// of the tracking number. Uses the Open XML SDK (MIT license).
    /// </summary>
    public class WordGenerator
    {
        private const int Columns = 3;
        private const int RowsPerPage = 7;
        public const int LabelsPerPage = Columns * RowsPerPage;

        // Word measures in twips (1/20 pt): 1 mm = 56.69 twips, 1 inch = 1440 twips. A4 = 210 x 297 mm.
        private const int PageWidth = 11906;
        private const int PageHeight = 16838;
        private const int LabelWidth = 3600;      // 63.5 mm (2.5 in)
        private const uint LabelHeight = 2160;    // 38.1 mm (1.5 in)
        private const int ColumnGap = 142;        // 2.5 mm
        private const int TopMargin = 859;        // 15.15 mm
        private const int TableWidth = Columns * LabelWidth + (Columns - 1) * ColumnGap;
        private const int LeftMargin = (PageWidth - TableWidth) / 2; // 7.25 mm
        // Smaller than the real 15 mm bottom margin, so the tiny end-of-document paragraph
        // still fits on the last sheet, while an 8th row of labels never does.
        private const int BottomMargin = 400;
        private const short CellPaddingX = 170;   // 3 mm: also the barcode quiet zone

        // Drawing sizes are in EMU: 1 mm = 36000 EMU.
        private const long EmuPerMm = 36000;
        private const double PreferredModuleMm = 0.254; // 10 mil: 6 dots on a 600 dpi printer
        private const double MaxBarcodeWidthMm = 56;
        private const double BarcodeHeightMm = 10;

        private const string FontName = "Segoe UI";
        // Font sizes in half-points.
        private const string DataFontSize = "16";     // 8 pt: sender, receiver, weight
        private const string TrackingFontSize = "18"; // 9 pt bold: tracking number under the barcode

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
                        new TableRowHeight { Val = LabelHeight, HeightType = HeightRuleValues.Exact }));

                    for (int c = 0; c < Columns; c++)
                    {
                        if (c > 0)
                            row.Append(CreateGapCell());

                        TrackingInfo item = index < items.Count ? items[index] : null;
                        index++;
                        row.Append(CreateLabelCell(mainPart, item, ref drawingId));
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
                        new PageMargin
                        {
                            Top = TopMargin,
                            Bottom = BottomMargin,
                            Left = (UInt32Value)(uint)LeftMargin,
                            Right = (UInt32Value)(uint)(PageWidth - TableWidth - LeftMargin),
                            Header = 0U,
                            Footer = 0U,
                            Gutter = 0U
                        }));

                mainPart.Document = new Document(body);
                mainPart.Document.Save();
            }
        }

        private static void AddSettings(MainDocumentPart mainPart)
        {
            var settingsPart = mainPart.AddNewPart<DocumentSettingsPart>();
            settingsPart.Settings = new Settings(
                // Word 2013+ layout mode, so the table starts exactly at the page margin.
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
                new TableWidth { Width = TableWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableIndentation { Width = 0, Type = TableWidthUnitValues.Dxa },
                new TableLayout { Type = TableLayoutValues.Fixed },
                new TableCellMarginDefault(
                    new TopMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new TableCellLeftMargin { Width = CellPaddingX, Type = TableWidthValues.Dxa },
                    new BottomMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                    new TableCellRightMargin { Width = CellPaddingX, Type = TableWidthValues.Dxa })));

            // Label, gap, label, gap, label.
            var grid = new TableGrid();
            for (int c = 0; c < Columns; c++)
            {
                if (c > 0)
                    grid.Append(new GridColumn { Width = ColumnGap.ToString() });
                grid.Append(new GridColumn { Width = LabelWidth.ToString() });
            }
            table.Append(grid);

            return table;
        }

        private static TableCell CreateGapCell()
        {
            return new TableCell(
                new TableCellProperties(
                    new TableCellWidth { Width = ColumnGap.ToString(), Type = TableWidthUnitValues.Dxa },
                    new TableCellMargin(
                        new LeftMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                        new RightMargin { Width = "0", Type = TableWidthUnitValues.Dxa })),
                new Paragraph());
        }

        private static TableCell CreateLabelCell(MainDocumentPart mainPart, TrackingInfo item, ref uint drawingId)
        {
            var cell = new TableCell(new TableCellProperties(
                new TableCellWidth { Width = LabelWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }));

            if (item == null)
            {
                cell.Append(new Paragraph());
                return cell;
            }

            cell.Append(
                TextParagraph($"Sender: {item.Sender}", JustificationValues.Left, false, DataFontSize),
                TextParagraph($"Receiver: {item.Receiver}", JustificationValues.Left, false, DataFontSize),
                TextParagraph($"Weight: {item.Weight}", JustificationValues.Left, false, DataFontSize));

            if (!string.IsNullOrEmpty(item.TrackingNumber))
            {
                cell.Append(BarcodeParagraph(mainPart, item.TrackingNumber, drawingId++));
                cell.Append(TextParagraph(item.TrackingNumber, JustificationValues.Center, true, TrackingFontSize));
            }

            return cell;
        }

        private static Paragraph TextParagraph(string text, JustificationValues alignment, bool bold, string fontSize)
        {
            var runProperties = new RunProperties(
                new RunFonts { Ascii = FontName, HighAnsi = FontName, ComplexScript = FontName, EastAsia = FontName });
            if (bold)
                runProperties.Append(new Bold());
            runProperties.Append(new FontSize { Val = fontSize }, new FontSizeComplexScript { Val = fontSize });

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
