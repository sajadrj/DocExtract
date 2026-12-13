using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using ClosedXML.Excel;
using Tesseract;
using Windows.Storage;
using Windows.Storage.Streams;
using WinPdf = Windows.Data.Pdf.PdfDocument;
using Windows.Data.Pdf;

namespace DocExtract
{
 public partial class MainWindow : Window
 {
    private string selectedFile = "";
    private WinPdf? previewPdf;
    private int pageIndex;
    private bool busy;
    private static readonly string HistoryPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocExtract", "history.jsonl");
    private static readonly string Filter = "Documents|*.pdf;*.docx;*.txt;*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff|PDF|*.pdf|Word|*.docx|Images|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff|Text|*.txt";
    public MainWindow()
    {
        InitializeComponent();
        SelectFileButton.Click += SelectFile_Click;
        ExtractButton.Click += Extract_Click;
        SaveButton.Click += Save_Click;
        TablesButton.Click += Tables_Click;
        BatchButton.Click += Batch_Click;
        HistoryButton.Click += History_Click;
        PrevButton.Click += async (_, _) => await MovePage(-1);
        NextButton.Click += async (_, _) => await MovePage(1);
        ExtractedTextBox.TextChanged += (_, _) => UpdateButtons();
        UpdateButtons();
    }
    private string OcrLanguage => LanguageBox.SelectedIndex switch { 1 => "fas", 2 => "eng", _ => "fas+eng" };
    private void UpdateButtons()
    {
        SelectFileButton.IsEnabled = BatchButton.IsEnabled = HistoryButton.IsEnabled = !busy;
        ExtractButton.IsEnabled = !busy && selectedFile.Length > 0;
        TablesButton.IsEnabled = !busy && (Path.GetExtension(selectedFile).ToLowerInvariant() is ".docx" or ".pdf");
        SaveButton.IsEnabled = !busy && !string.IsNullOrWhiteSpace(ExtractedTextBox.Text);
        PrevButton.IsEnabled = !busy && previewPdf != null && pageIndex > 0;
        NextButton.IsEnabled = !busy && previewPdf != null && pageIndex + 1 < previewPdf.PageCount;
        LanguageBox.IsEnabled = ForceOcr.IsEnabled = !busy;
        BusyBar.IsIndeterminate = busy;
    }
    private void SetBusy(bool value) { busy = value; UpdateButtons(); }
    private void Error(Exception ex) { StatusText.Text = "خطا: " + ex.Message; MessageBox.Show(ex.Message, "DocExtract", MessageBoxButton.OK, MessageBoxImage.Error); }
    private static bool IsImage(string ext) => ext is ".jpg" or ".jpeg" or ".png" or ".bmp" or ".tif" or ".tiff";
    private async void SelectFile_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = Filter, Title = "انتخاب سند" };
        if (dialog.ShowDialog() != true) return;
        selectedFile = dialog.FileName;
        SetBusy(true);
        try {
            ExtractedTextBox.Clear(); DocumentPreview.Source = null; previewPdf = null; pageIndex = 0; PageText.Text = "—";
            FileNameText.Text = Path.GetFileName(selectedFile); ZoomSlider.Value = 0.5;
            var ext = Path.GetExtension(selectedFile).ToLowerInvariant();
            if (ext == ".pdf") { previewPdf = await OpenPdf(selectedFile); await ShowPdfPage(); }
            else if (IsImage(ext)) { using var stream = File.OpenRead(selectedFile); DocumentPreview.Source = Bitmap(stream); }
            else PageText.Text = "پیش‌نمایش تصویری برای این فرمت موجود نیست";
            StatusText.Text = "سند انتخاب شد";
        } catch (Exception ex) { Error(ex); } finally { SetBusy(false); }
    }
    private static async Task<WinPdf> OpenPdf(string path) => await WinPdf.LoadFromFileAsync(await StorageFile.GetFileFromPathAsync(path));
    private static async Task<byte[]> Render(WinPdf pdf, int index, uint width)
    {
        using var page = pdf.GetPage((uint)index);
        using var stream = new InMemoryRandomAccessStream();
        await page.RenderToStreamAsync(stream, new PdfPageRenderOptions { DestinationWidth = width });
        stream.Seek(0);
        using var reader = new DataReader(stream.GetInputStreamAt(0));
        uint size = checked((uint)stream.Size);
        await reader.LoadAsync(size);
        byte[] bytes = new byte[checked((int)size)]; reader.ReadBytes(bytes); return bytes;
    }
    private static BitmapImage Bitmap(Stream stream)
    {
        var image = new BitmapImage(); image.BeginInit(); image.CacheOption = BitmapCacheOption.OnLoad; image.StreamSource = stream; image.EndInit(); image.Freeze(); return image;
    }
    private async Task ShowPdfPage()
    {
        if (previewPdf == null || previewPdf.PageCount == 0) return;
        using var stream = new MemoryStream(await Render(previewPdf, pageIndex, 1400));
        DocumentPreview.Source = Bitmap(stream); PageText.Text = $"{pageIndex + 1} / {previewPdf.PageCount}";
    }
    private async Task MovePage(int delta)
    {
        if (busy || previewPdf == null) return;
        int next = pageIndex + delta; if (next < 0 || next >= previewPdf.PageCount) return;
        SetBusy(true); try { pageIndex = next; await ShowPdfPage(); } catch (Exception ex) { Error(ex); } finally { SetBusy(false); }
    }
    private static TesseractEngine Engine(string language)
    {
        string dir = Path.Combine(AppContext.BaseDirectory, "tessdata");
        foreach (string lang in language.Split('+')) if (!File.Exists(Path.Combine(dir, lang + ".traineddata"))) throw new FileNotFoundException("فایل زبان OCR موجود نیست: " + lang);
        return new TesseractEngine(dir, language, EngineMode.LstmOnly);
    }
    private static string Ocr(TesseractEngine engine, Pix pix) { using var page = engine.Process(pix, PageSegMode.Auto); return page.GetText(); }
    private static string ExtractImage(string path, string lang)
    {
        using var engine = Engine(lang);
        // WPF decodes all TIFF frames; PNG encoding normalizes input for Tesseract.
        using var input = File.OpenRead(path);
        var decoder = BitmapDecoder.Create(input, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
        var result = new StringBuilder();
        foreach (var frame in decoder.Frames) {
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(frame));
            using var buffer = new MemoryStream(); encoder.Save(buffer);
            using var pix = Pix.LoadFromMemory(buffer.ToArray()); result.AppendLine(Ocr(engine, pix));
        }
        return result.ToString();
    }
    private static async Task<string> ExtractDocument(string path, string lang, bool force)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        if (IsImage(ext)) return await Task.Run(() => ExtractImage(path, lang));
        if (ext == ".txt") return await File.ReadAllTextAsync(path);
        if (ext == ".docx") return await Task.Run(() => { using var doc = WordprocessingDocument.Open(path, false); return string.Join(Environment.NewLine, doc.MainDocumentPart?.Document.Body?.Descendants<Paragraph>().Select(p => p.InnerText) ?? Enumerable.Empty<string>()); });
        if (ext != ".pdf") throw new NotSupportedException(ext);
        var texts = await Task.Run(() => { using var doc = UglyToad.PdfPig.PdfDocument.Open(path); return doc.GetPages().Select(p => ContentOrderTextExtractor.GetText(p)).ToArray(); });
        WinPdf? pdf = null; var result = new StringBuilder();
        for (int i = 0; i < texts.Length; i++) {
            string text = texts[i];
            if (force || string.IsNullOrWhiteSpace(text)) {
                pdf ??= await OpenPdf(path);
                byte[] bytes = await Render(pdf, i, 2500);
                text = await Task.Run(() => { using var engine = Engine(lang); using var pix = Pix.LoadFromMemory(bytes); return Ocr(engine, pix); });
            }
            if (!string.IsNullOrWhiteSpace(text)) result.AppendLine($"--- صفحه {i+1} ---\n{text}\n");
        }
        return result.ToString();
    }
    private async void Extract_Click(object sender, RoutedEventArgs e)
    {
        if (busy || selectedFile.Length == 0) return;
        string lang = OcrLanguage; bool force = ForceOcr.IsChecked == true;
        SetBusy(true); StatusText.Text = "در حال استخراج...";
        try { ExtractedTextBox.Text = await ExtractDocument(selectedFile, lang, force); StatusText.Text = string.IsNullOrWhiteSpace(ExtractedTextBox.Text) ? "متنی یافت نشد" : "استخراج انجام شد"; Record(selectedFile, StatusText.Text); }
        catch (Exception ex) { Error(ex); } finally { SetBusy(false); }
    }
    private void Save_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog { Filter = "Text|*.txt|Word|*.docx|Excel|*.xlsx|JSON|*.json", FileName = Path.GetFileNameWithoutExtension(selectedFile) + "_Extracted", AddExtension = true, OverwritePrompt = true };
        if (dialog.ShowDialog() != true) return;
        try { if (selectedFile.Length > 0 && string.Equals(Path.GetFullPath(dialog.FileName), Path.GetFullPath(selectedFile), StringComparison.OrdinalIgnoreCase)) throw new IOException("فایل اصلی را بازنویسی نکنید."); SaveOutput(dialog.FileName, ExtractedTextBox.Text); StatusText.Text = "خروجی ذخیره شد"; } catch (Exception ex) { Error(ex); }
    }
    private void SaveOutput(string path, string text)
    {
        switch (Path.GetExtension(path).ToLowerInvariant()) { case ".txt": File.WriteAllText(path, text, Encoding.UTF8); break; case ".docx": SaveWord(path,text); break; case ".xlsx": SaveExcel(path,text); break; case ".json": File.WriteAllText(path,JsonSerializer.Serialize(new { text },new JsonSerializerOptions { WriteIndented = true })); break; default: throw new NotSupportedException(); }
    }
    private async void Batch_Click(object sender, RoutedEventArgs e)
    {
        var files = new OpenFileDialog { Filter = Filter, Multiselect = true }; if (files.ShowDialog() != true) return;
        var folder = new OpenFolderDialog { Title = "پوشه خروجی TXT" }; if (folder.ShowDialog() != true) return;
        string lang = OcrLanguage; bool force = ForceOcr.IsChecked == true; int ok = 0; var errors = new List<string>();
        SetBusy(true);
        try { foreach (var file in files.FileNames) { StatusText.Text = $"پردازش {Path.GetFileName(file)}"; try { string text = await ExtractDocument(file,lang,force); if (string.IsNullOrWhiteSpace(text)) throw new IOException("متنی یافت نشد"); string output = Path.Combine(folder.FolderName, Path.GetFileName(file) + "_Extracted.txt"); for(int n=1; File.Exists(output);n++) output=Path.Combine(folder.FolderName,Path.GetFileName(file)+$"_Extracted_{n}.txt"); await File.WriteAllTextAsync(output,text,Encoding.UTF8); ok++; Record(file,"پردازش گروهی موفق"); } catch(Exception ex) { errors.Add(Path.GetFileName(file)+": "+ex.Message); } } StatusText.Text = $"موفق: {ok} | ناموفق: {errors.Count}"; if(errors.Count>0) MessageBox.Show(string.Join("\n",errors),"گزارش پردازش"); } finally { SetBusy(false); }
    }
    private static void Record(string path,string status)
    {
        try { Directory.CreateDirectory(Path.GetDirectoryName(HistoryPath)!); File.AppendAllText(HistoryPath,JsonSerializer.Serialize(new HistoryEntry(DateTime.Now,Path.GetFileName(path),status))+Environment.NewLine); } catch(IOException) { } catch(UnauthorizedAccessException) { }
    }
    private record HistoryEntry(DateTime Time,string File,string Status);
    private void History_Click(object sender,RoutedEventArgs e)
    {
        try { var lines = File.Exists(HistoryPath) ? File.ReadLines(HistoryPath).Reverse().Take(500).Select(s=>JsonSerializer.Deserialize<HistoryEntry>(s)).Where(x=>x!=null).Select(x=>$"{x!.Time:g} | {x.File} | {x.Status}") : Enumerable.Empty<string>(); var box = new System.Windows.Controls.TextBox { Text=string.Join(Environment.NewLine,lines), IsReadOnly=true, TextWrapping=TextWrapping.Wrap, VerticalScrollBarVisibility=System.Windows.Controls.ScrollBarVisibility.Auto }; new Window { Owner=this, Title="سوابق محلی", Width=800,Height=500,Content=box,FlowDirection=FlowDirection.RightToLeft,WindowStartupLocation=WindowStartupLocation.CenterOwner }.ShowDialog(); } catch(Exception ex) { Error(ex); }
    }
    private async void Tables_Click(object sender,RoutedEventArgs e)
    {
        var dialog = new SaveFileDialog { Filter="Excel|*.xlsx", FileName=Path.GetFileNameWithoutExtension(selectedFile)+"_Tables", AddExtension=true }; if(dialog.ShowDialog()!=true)return;
        SetBusy(true);
        try { string file=selectedFile; int count=await ExportTables(file,dialog.FileName); StatusText.Text=$"تعداد شیت خروجی: {count}"; } catch(Exception ex){Error(ex);} finally{SetBusy(false);}
    }
    private static async Task<int> ExportTables(string file,string output)
    {
        using var workbook=new XLWorkbook(); int count=0;
        if(Path.GetExtension(file).Equals(".docx",StringComparison.OrdinalIgnoreCase)) {
            using var doc=WordprocessingDocument.Open(file,false);
            foreach(var table in doc.MainDocumentPart?.Document.Body?.Descendants<Table>() ?? Enumerable.Empty<Table>()) {
                var sheet=workbook.Worksheets.Add($"Table {++count}"); int r=1;
                foreach(var row in table.Elements<TableRow>()) { int c=1; foreach(var cell in row.Elements<TableCell>()) sheet.Cell(r,c++).Value=cell.InnerText; r++; } sheet.ColumnsUsed().AdjustToContents(1, 100);
            }
        } else {
            using var doc=UglyToad.PdfPig.PdfDocument.Open(file);
            var pdf=await OpenPdf(file);
            foreach(var page in doc.GetPages()) {
                var bytes=await Render(pdf,page.Number-1,2200);
                using var stream=new MemoryStream(bytes);
                var bitmap=Bitmap(stream);
                var words=page.GetWords().Select(w=>new TableWord(w.Text,w.BoundingBox.Left,(double)page.Height-w.BoundingBox.Top,w.BoundingBox.Right,(double)page.Height-w.BoundingBox.Bottom)).ToList();
                foreach(var table in FindTables(words,bitmap,(double)page.Width,(double)page.Height)) {
                    var sheet=workbook.Worksheets.Add($"Table {++count} - P{page.Number}");
                    for(int r=0;r<table.Count;r++) for(int c=0;c<table[r].Length;c++) {
                        string value=table[r][c];
                        if(r>0 && System.Text.RegularExpressions.Regex.IsMatch(value,@"^-?(0|[1-9][0-9]*)(\.[0-9]+)?$") && value.Length<=15 && double.TryParse(value,System.Globalization.NumberStyles.Float,System.Globalization.CultureInfo.InvariantCulture,out double n)) sheet.Cell(r+1,c+1).Value=n;
                        else sheet.Cell(r+1,c+1).Value=value;
                    }
                    var used=sheet.RangeUsed(); if(used!=null) { used.Style.Alignment.WrapText=true; used.Style.Alignment.Vertical=XLAlignmentVerticalValues.Top; used.Style.Border.InsideBorder=XLBorderStyleValues.Thin; used.Style.Border.OutsideBorder=XLBorderStyleValues.Thin; }
                    sheet.Row(1).Style.Font.Bold=true; sheet.Row(1).Style.Fill.BackgroundColor=XLColor.LightBlue;
                    sheet.ColumnsUsed().AdjustToContents(1,100); foreach(var col in sheet.ColumnsUsed()) col.Width=Math.Clamp(col.Width,10,45); sheet.RowsUsed().AdjustToContents();
                }
            }
        }
        if(count==0)throw new InvalidOperationException("جدول قابل تشخیص یافت نشد. این نسخه برای جدول PDF متنی با خطوط افقی و عنوان Table طراحی شده است."); workbook.SaveAs(output);return count;
    }
    private record TableWord(string Text,double X,double Y,double Right,double Bottom) { public double Mid => (Y+Bottom)/2; }
    private record Rule(double X,double Right,double Y);
    private static List<Rule> HorizontalRules(BitmapSource bitmap,double width,double height)
    {
        var gray=new FormatConvertedBitmap(bitmap,System.Windows.Media.PixelFormats.Gray8,null,0);
        int w=gray.PixelWidth,h=gray.PixelHeight; var pixels=new byte[checked(w*h)]; gray.CopyPixels(pixels,w,0);
        var rules=new List<Rule>();
        for(int y=0;y<h;y++) {
            int x=0; while(x<w) {
                if(pixels[y*w+x]>160){x++;continue;}
                int start=x,last=x; x++;
                while(x<w && x-last<=3){if(pixels[y*w+x]<=160)last=x;x++;}
                if((last-start)*width/w<65)continue;
                var rule=new Rule(start*width/w,last*width/w,y*height/h);
                if(!rules.Any(r=>Math.Abs(r.Y-rule.Y)<2 && Math.Abs(r.X-rule.X)<3 && Math.Abs(r.Right-rule.Right)<3))rules.Add(rule);
            }
        }
        return rules;
    }
    private static List<List<TableWord>> TextLines(IEnumerable<TableWord> words)
    {
        var lines=new List<List<TableWord>>();
        foreach(var word in words.OrderBy(w=>w.Mid)) {
            if(lines.Count==0 || Math.Abs(lines[^1].Average(w=>w.Mid)-word.Mid)>3)lines.Add(new List<TableWord>());
            lines[^1].Add(word);
        }
        foreach(var line in lines)line.Sort((a,b)=>a.X.CompareTo(b.X)); return lines;
    }
    private static IEnumerable<List<string[]>> FindTables(List<TableWord> words,BitmapSource bitmap,double width,double height)
    {
        var rules=HorizontalRules(bitmap,width,height);
        var captions=TextLines(words).SelectMany(line=>line.Where((w,i)=>w.Text.Equals("Table",StringComparison.OrdinalIgnoreCase) && i+1<line.Count && System.Text.RegularExpressions.Regex.IsMatch(line[i+1].Text,@"^\d+$")).Where(w=>!line.Any(v=>v.X<w.X && v.Right>w.X-12))).OrderBy(w=>w.Y).ToList();
        foreach(var cap in captions) {
            var top=rules.Where(r=>r.Y>cap.Bottom && r.Y<cap.Bottom+40 && cap.X>=r.X-12 && cap.X<r.X+25).OrderBy(r=>r.Y).FirstOrDefault(); if(top==null)continue;
            var same=rules.Where(r=>r.Y>=top.Y && Math.Abs(r.X-top.X)<5 && Math.Abs(r.Right-top.Right)<5 && !captions.Any(c=>c.Y>cap.Y+5 && c.Y<r.Y && Math.Abs(c.X-cap.X)<25)).OrderBy(r=>r.Y).ToList();
            if(same.Count<3)continue;
            var headerEnd=same[1].Y; var bottom=same[^1].Y;
            var inside=words.Where(w=>w.X>=top.X-2 && w.Right<=top.Right+3 && w.Mid>top.Y && w.Mid<bottom).ToList();
            var header=inside.Where(w=>w.Mid<headerEnd).OrderBy(w=>w.X).ToList(); if(header.Count<2)continue;
            var groups=new List<List<TableWord>>();
            foreach(var w in header){if(groups.Count==0 || w.X-groups[^1].Max(v=>v.Right)>6)groups.Add(new List<TableWord>());groups[^1].Add(w);}
            if(groups.Count<2)continue;
            var starts=groups.Select(g=>g.Min(w=>w.X)).ToList();
            if(starts[0]-top.X>30){starts.Insert(0,top.X);groups.Insert(0,new List<TableWord>());}
            int cols=starts.Count;
            int Column(TableWord w){int c=0;for(int j=1;j<cols;j++)if(w.X>=starts[j]-4)c=j;return c;}
            string[] Cells(IEnumerable<TableWord> ws){var cells=new string[cols];for(int c=0;c<cols;c++){int k=c;cells[c]=string.Join("\n",TextLines(ws.Where(w=>Column(w)==k)).Select(l=>string.Join(" ",l.Select(w=>w.Text))));}return cells;}
            var result=new List<string[]> {groups.Select(g=>string.Join(" ",g.Select(w=>w.Text))).ToArray()};
            var data=inside.Where(w=>w.Mid>headerEnd).ToList();
            if(same.Count>=5){for(int i=1;i<same.Count-1;i++){var row=Cells(data.Where(w=>w.Mid>same[i].Y && w.Mid<same[i+1].Y));if(row.Any(v=>v.Length>0))result.Add(row);}}
            else {
                var lines=TextLines(data);var row=new List<TableWord>();
                foreach(var line in lines){int occupied=line.Select(Column).Distinct().Count();if(row.Count>0 && (occupied>=2 || (line.Any(w=>Column(w)==0) && line[0].Mid-row.Max(w=>w.Mid)>12))){result.Add(Cells(row));row.Clear();}row.AddRange(line);}
                if(row.Count>0)result.Add(Cells(row));
            }
            if(result.Count>1)yield return result;
        }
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
