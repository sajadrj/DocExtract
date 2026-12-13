
using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using Microsoft.Win32;
using UglyToad.PdfPig;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using ClosedXML.Excel;
using Tesseract;
namespace DocExtract
{
    public partial class MainWindow : Window
    {
        private string selectedFile = string.Empty;

        public MainWindow()
        {
            InitializeComponent();

            SelectFileButton.Click += SelectFile_Click;
            ExtractButton.Click += Extract_Click;
            SaveButton.Click += Save_Click;
        }

        // انتخاب فایل
        private void SelectFile_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog();

            dialog.Title = "انتخاب سند";

            dialog.Filter =
                "Supported Documents|*.pdf;*.docx;*.txt|" +
                "PDF Files|*.pdf|" +
                "Word Files|*.docx|" +
                "Text Files|*.txt";

            if (dialog.ShowDialog() == true)
            {
                selectedFile = dialog.FileName;

                FileNameText.Text =
                    Path.GetFileName(selectedFile) +
                    "\n\n" + selectedFile;

                ExtractedTextBox.Clear();

                ExtractButton.IsEnabled = true;
                SaveButton.IsEnabled = false;

                StatusText.Text = "فایل با موفقیت انتخاب شد.";
            }
        }

        // شروع استخراج
        private async void Extract_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(selectedFile))
                return;

            SelectFileButton.IsEnabled = false;
            ExtractButton.IsEnabled = false;
            SaveButton.IsEnabled = false;

            StatusText.Text = "در حال استخراج متن...";

            try
            {
                string file = selectedFile;

                string result = await Task.Run(
                    () => ExtractDocument(file));

                ExtractedTextBox.Text = result;

                if (string.IsNullOrWhiteSpace(result))
                {
                    StatusText.Text =
                        "متنی پیدا نشد. ممکن است سند اسکن شده باشد.";

                    return;
                }

                SaveButton.IsEnabled = true;

                StatusText.Text =
                    "استخراج متن با موفقیت انجام شد.";
            }
            catch (Exception ex)
            {
                StatusText.Text = "خطا در استخراج متن";

                MessageBox.Show(
                    ex.Message,
                    "خطا",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                SelectFileButton.IsEnabled = true;
                ExtractButton.IsEnabled = true;
            }
        }


        // تشخیص نوع سند
        private string ExtractDocument(string filePath)
        {
            string extension =
                Path.GetExtension(filePath).ToLowerInvariant();

            return extension switch
            {
                ".pdf" => ExtractPdf(filePath),
                ".docx" => ExtractWord(filePath),
                ".txt" => File.ReadAllText(filePath),

                ".jpg" => ExtractImage(filePath),
                ".jpeg" => ExtractImage(filePath),
                ".png" => ExtractImage(filePath),
                ".bmp" => ExtractImage(filePath),
                ".tif" => ExtractImage(filePath),
                ".tiff" => ExtractImage(filePath),

                _ => throw new NotSupportedException(
                    "این نوع فایل پشتیبانی نمی‌شود.")
            };
        }

        // استخراج متن PDF
        private string ExtractPdf(string filePath)
        {
            StringBuilder result = new StringBuilder();

            using var document = PdfDocument.Open(filePath);

            foreach (var page in document.GetPages())
            {
                result.AppendLine(
                    $"---------- صفحه {page.Number} ----------");

                result.AppendLine(
                    UglyToad.PdfPig.DocumentLayoutAnalysis
                        .TextExtractor.ContentOrderTextExtractor
                        .GetText(page));

                result.AppendLine();
            }

            // بررسی وجود متن واقعی
            if (!document.GetPages().Any(
                p => !string.IsNullOrWhiteSpace(p.Text)))
            {
                return string.Empty;
            }

            return result.ToString();
        }

        // استخراج متن Word
        private string ExtractWord(string filePath)
        {
            using var document =
                WordprocessingDocument.Open(filePath, false);

            var body =
                document.MainDocumentPart?.Document.Body;

            if (body == null)
                return string.Empty;

            return string.Join(
                Environment.NewLine,
                body.Descendants<Paragraph>()
                    .Select(p => p.InnerText));
        }

        // ذخیره خروجی
        private void Save_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(ExtractedTextBox.Text))
                return;

            SaveFileDialog dialog = new SaveFileDialog();

            dialog.Title = "ذخیره متن استخراج شده";

            dialog.Filter =
                "Text File|*.txt|" +
                "Word Document|*.docx|" +
                "Excel Workbook|*.xlsx";

            dialog.FileName =
                Path.GetFileNameWithoutExtension(selectedFile)
                + "_Extracted";

            dialog.AddExtension = true;

            if (dialog.ShowDialog() != true)
                return;

            try
            {
                string text = ExtractedTextBox.Text;

                string extension =
                    Path.GetExtension(dialog.FileName)
                        .ToLowerInvariant();

                switch (extension)
                {
                    case ".txt":
                        File.WriteAllText(
                            dialog.FileName,
                            text,
                            Encoding.UTF8);
                        break;

                    case ".docx":
                        SaveWord(dialog.FileName, text);
                        break;

                    case ".xlsx":
                        SaveExcel(dialog.FileName, text);
                        break;

                    default:
                        throw new NotSupportedException(
                            "فرمت خروجی پشتیبانی نمی‌شود.");
                }

                StatusText.Text =
                    "فایل خروجی با موفقیت ذخیره شد.";

                MessageBox.Show(
                    "فایل با موفقیت ذخیره شد.",
                    "DocExtract",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                StatusText.Text = "خطا در ذخیره فایل";

                MessageBox.Show(
                    ex.Message,
                    "خطا",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private string ExtractImage(string filePath)
        {
            string tessDataPath = Path.Combine(
                AppContext.BaseDirectory,
                "tessdata");

            if (!Directory.Exists(tessDataPath))
            {
                throw new DirectoryNotFoundException(
                    "پوشه tessdata پیدا نشد.");
            }

            using var engine = new TesseractEngine(
                tessDataPath,
                "fas+eng",
                EngineMode.LstmOnly);

            using var image = Pix.LoadFromFile(filePath);

            using var page = engine.Process(
                image,
                PageSegMode.Auto);

            return page.GetText();
        }

        // ساخت فایل Word
        private void SaveWord(string filePath, string text)
        {
            using var document =
                WordprocessingDocument.Create(
                    filePath,
                    DocumentFormat.OpenXml
                        .WordprocessingDocumentType.Document);

            var mainPart =
                document.AddMainDocumentPart();

            var body = new Body();

            mainPart.Document = new Document(body);

            foreach (string line in text.Split('\n'))
            {
                body.AppendChild(
                    new Paragraph(
                        new Run(
                            new Text(line.TrimEnd('\r'))
                            {
                                Space = DocumentFormat.OpenXml
                                    .SpaceProcessingModeValues.Preserve
                            })));
            }

            mainPart.Document.Save();
        }

        // ساخت فایل Excel
        private void SaveExcel(string filePath, string text)
        {
            using var workbook = new XLWorkbook();

            var sheet =
                workbook.Worksheets.Add("Extracted Text");

            sheet.Cell(1, 1).Value = "ردیف";
            sheet.Cell(1, 2).Value = "متن استخراج شده";

            sheet.Range("A1:B1").Style.Font.Bold = true;

            sheet.Range("A1:B1").Style.Fill.BackgroundColor =
                XLColor.LightBlue;

            string[] lines = text.Split('\n');

            int row = 2;

            foreach (string line in lines)
            {
                string value = line.TrimEnd('\r');

                if (string.IsNullOrWhiteSpace(value))
                    continue;

                // محدودیت تعداد کاراکتر هر سلول اکسل
                for (int offset = 0;
                     offset < value.Length;
                     offset += 32000)
                {
                    sheet.Cell(row, 1).Value = row - 1;

                    sheet.Cell(row, 2).Value =
                        value.Substring(
                            offset,
                            Math.Min(32000,
                                value.Length - offset));

                    row++;
                }
            }

            sheet.Column(1).Width = 10;
            sheet.Column(2).Width = 100;

            sheet.Column(2).Style.Alignment.WrapText = true;

            workbook.SaveAs(filePath);
        }
    }
}
