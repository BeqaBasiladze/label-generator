using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using TrackingDocGenerator.Models;
using TrackingDocGenerator.Services;

namespace TrackingDocGenerator
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private string _excelPath;
        private string _lastGeneratedPath;
        private readonly ExcelReader _excelReader = new ExcelReader();
        private readonly WordGenerator _wordGenerator = new WordGenerator();
        private readonly PrinterService _printerService = new PrinterService();

        public MainWindow()
        {
            InitializeComponent();
        }

        private void btnSelectExcel_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*",
                Title = "Select Excel File"
            };

            if (dialog.ShowDialog() == true)
            {
                _excelPath = dialog.FileName;
                txtStatus.Text = $"Selected Excel file: {_excelPath}";
            }
        }

        private void btnGenerate_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_excelPath))
            {
                MessageBox.Show("Please select an Excel file first.", "Error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            try
            {
                List<TrackingInfo> data = _excelReader.ReadTrackingData(_excelPath);
                if (data.Count == 0)
                {
                    MessageBox.Show("The Excel file has no data rows.", "Error",
                        MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                var saveDialog = new SaveFileDialog
                {
                    Filter = "Word Documents (*.docx)|*.docx",
                    Title = "Save Generated Document"
                };

                if (saveDialog.ShowDialog() == true)
                {
                    _wordGenerator.GenerateLabel(saveDialog.FileName, data);
                    _lastGeneratedPath = saveDialog.FileName;
                    int sheets = (data.Count + WordGenerator.LabelsPerPage - 1) / WordGenerator.LabelsPerPage;
                    txtStatus.Text += $"\nGenerated {data.Count} label(s) on {sheets} TANEX sheet(s): {saveDialog.FileName}";
                    MessageBox.Show("Document generated successfully!", "Success",
                        MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void btnPrint_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_lastGeneratedPath) || !File.Exists(_lastGeneratedPath))
            {
                MessageBox.Show("The document has not been generated yet or was not found.", "Error",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                _printerService.Print(_lastGeneratedPath);
                MessageBox.Show("The document was sent to the printer.", "Print",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Could not print the document: {ex.Message}", "Print error",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
