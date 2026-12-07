# Label Generator (TrackingDocGenerator)

A Windows desktop application built with **C# and WPF** that turns an Excel list of parcels into a ready-to-print Word document with labels, and sends it to the printer.

I built it to solve a real problem in my daily work in logistics: parcel labels used to be prepared by hand, which was slow and led to mistakes. Now a whole list of parcels becomes a sheet of labels in a few clicks.

## Features

- Load parcel data from an Excel file (`.xlsx`)
- Generate a Word document (`.docx`) laid out for **TANEX A4 label sheets 3 × 7** (21 labels of 63.5 × 38.1 mm per sheet: 15.1 mm top margin, 7.2 mm side margins, 2.5 mm gap between columns — same layout as Avery L7160)
- Each label shows the sender, receiver and weight, plus a **Code 128 barcode** of the tracking number with the number printed under it
- Save the labels as a PDF, to print from any computer
- Print the generated document straight from the app

## Excel file format

The first sheet of the workbook is used. The first row is a header and is skipped; every next row is one parcel:

| A | B | C | D |
|---|---|---|---|
| Tracking number | Weight | Sender | Receiver |

## Tech stack

- C# / .NET Framework 4.7.2
- WPF (Windows Presentation Foundation) with [Material Design in XAML](https://github.com/MaterialDesignInXAML/MaterialDesignInXamlToolkit) theme
- [ClosedXML](https://github.com/ClosedXML/ClosedXML) — reading Excel files
- [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) — creating Word documents
- [ZXing.Net](https://github.com/micjahn/ZXing.Net) — Code 128 barcodes

## Getting started

### Requirements

- Windows 10 or 11
- Visual Studio 2022 (or newer) with the ".NET desktop development" workload
- Microsoft Word — for printing

### Run

```bash
git clone https://github.com/BeqaBasiladze/label-generator.git
cd label-generator
```

1. Open `TrackingDocGenerator.sln` in Visual Studio (NuGet packages are restored automatically).
2. Set `TrackingDocGenerator` as the startup project.
3. Press `F5` to build and run.

### Use

1. Click **Excel** and choose the file with parcel data.
2. Click **Generate** and choose where to save the Word document.
3. Put a TANEX 3 × 7 label sheet into the printer and click **Print**: the document goes to the default printer. In the printer settings, use A4 paper and 100% scale (no "fit to page").
4. Or click **PDF** to save the labels as a PDF file. When printing the PDF, choose **Actual size** (100%), not "Fit to page" — otherwise the labels will not line up with the sheet.

## Project structure

```
label-generator/
├── TrackingDocGenerator/
│   ├── Models/TrackingInfo.cs        # Parcel data model
│   ├── Services/ExcelReader.cs       # Reads parcels from Excel
│   ├── Services/WordGenerator.cs     # Builds the .docx for TANEX 3 × 7 sheets
│   ├── Services/BarcodeGenerator.cs  # Draws Code 128 barcodes
│   ├── Services/PrinterService.cs    # Sends the document to the printer
│   ├── Services/PdfExporter.cs       # Saves the document as PDF
│   ├── Services/WordAutomation.cs    # Runs a hidden Word for printing and PDF
│   └── MainWindow.xaml(.cs)          # User interface
└── TrackingDocGenerator.sln          # Visual Studio solution
```

## About this project

This is a learning and practical project. I wrote the application myself and used AI tools as an assistant. I am currently studying C#, .NET, ASP.NET, ADO.NET and SQL, and I plan to keep improving this project as I learn.

## Author

**Beqa Basiladze** — logistics professional moving into .NET development
[LinkedIn](https://www.linkedin.com/in/beqabasiladze) · Tbilisi, Georgia
