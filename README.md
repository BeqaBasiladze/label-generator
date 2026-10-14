# Label Generator (TrackingDocGenerator)

A Windows desktop application built with **C# and WPF** that generates and prints parcel labels with a tracking number and the recipient's information.

I built it to solve a real problem in my daily work in logistics: [WRITE 1-2 SENTENCES — e.g. "labels were prepared by hand, which was slow and caused mistakes"].

## Features

- Enter or load parcel data: tracking number, recipient name, [address / phone / other fields]
- Generate a ready-to-print label from the entered data
- Print the label directly from the app [or: export to PDF — keep only what is true]
- [Add or remove items so the list matches what the app really does]

## Tech stack

- C#
- .NET [version, e.g. .NET 8]
- WPF (Windows Presentation Foundation)
- [Libraries / NuGet packages, if any — e.g. barcode or PDF library]

## Getting started

### Requirements

- Windows 10 or 11
- [.NET SDK, matching version](https://dotnet.microsoft.com/download)
- Visual Studio 2022 (or newer) with the ".NET desktop development" workload

### Run

```bash
git clone https://github.com/BeqaBasiladze/label-generator.git
cd label-generator
```

1. Open `TrackingDocGenerator.sln` in Visual Studio.
2. Set `TrackingDocGenerator` as the startup project.
3. Press `F5` to build and run.

## Project structure

```
label-generator/
├── TrackingDocGenerator/        # WPF application source code
└── TrackingDocGenerator.sln     # Visual Studio solution
```

## About this project

This is a learning and practical project. I wrote the application myself and used AI tools as an assistant for [e.g. UI layout, debugging, printing code]. I am currently studying C#, .NET, ASP.NET, ADO.NET and SQL, and I plan to keep improving this project as I learn.

## Author

**Beqa Basiladze** — logistics professional moving into .NET development
[LinkedIn](https://www.linkedin.com/in/beqabasiladze) · Tbilisi, Georgia
