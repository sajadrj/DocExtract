using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Markup;

namespace DocExtract;

public partial class MainWindow
{
    private static readonly Dictionary<string, (string Fa, string En)> Strings = new()
    {
        ["Heading"] = ("DocExtract — استخراج آفلاین اسناد", "DocExtract — Offline document extraction"),
        ["SelectFile"] = ("انتخاب سند", "Open document"),
        ["Extract"] = ("استخراج متن", "Extract text"),
        ["Save"] = ("ذخیره خروجی", "Save output"),
        ["Tables"] = ("خروجی جداول", "Export tables"),
        ["Batch"] = ("پردازش گروهی", "Batch processing"),
        ["History"] = ("سوابق", "History"),
        ["Force"] = ("OCR اجباری PDF", "Force OCR for PDFs"),
        ["Both"] = ("فارسی + انگلیسی", "Persian + English"),
        ["Persian"] = ("فارسی", "Persian"),
        ["English"] = ("انگلیسی", "English"),
        ["NoFile"] = ("هنوز سندی انتخاب نشده", "No document selected"),
        ["Ready"] = ("آماده • آفلاین", "Ready • Offline"),
        ["Preview"] = ("پیش‌نمایش سند", "Document preview"),
        ["Previous"] = ("صفحه قبل", "Previous page"),
        ["Next"] = ("صفحه بعد", "Next page"),
        ["Editor"] = ("متن استخراج‌شده (قابل ویرایش)", "Extracted text (editable)"),
        ["Interface"] = ("زبان برنامه", "App language"),
        ["Recognition"] = ("زبان OCR", "OCR language"),
        ["NoPreview"] = ("پیش‌نمایش تصویری برای این فرمت موجود نیست", "Preview unavailable for this format"),
        ["Selected"] = ("سند انتخاب شد", "Document selected"),
        ["Missing"] = ("فایل زبان OCR موجود نیست: {0}", "Missing OCR language file: {0}"),
        ["Page"] = ("صفحه", "Page"),
        ["Working"] = ("در حال استخراج...", "Extracting text…"),
        ["Empty"] = ("متنی یافت نشد", "No text found"),
        ["Done"] = ("استخراج انجام شد", "Extraction complete"),
        ["Overwrite"] = ("فایل اصلی را بازنویسی نکنید.", "Choose a different file to avoid overwriting the original."),
        ["Saved"] = ("خروجی ذخیره شد", "Output saved"),
        ["Folder"] = ("پوشه خروجی TXT", "Select a folder for TXT files"),
        ["Processing"] = ("در حال پردازش {0}", "Processing {0}"),
        ["BatchDone"] = ("پردازش گروهی موفق", "Batch processing succeeded"),
        ["Summary"] = ("موفق: {0} • ناموفق: {1}", "Succeeded: {0} • Failed: {1}"),
        ["Report"] = ("گزارش پردازش", "Batch report"),
        ["LocalHistory"] = ("سوابق محلی", "Local history"),
        ["SheetCount"] = ("تعداد شیت خروجی: {0}", "Sheets exported: {0}"),
        ["NoTables"] = ("جدول قابل تشخیص یافت نشد. این نسخه برای جدول PDF متنی با خطوط افقی و عنوان Table طراحی شده است.", "No tables detected. For PDFs, use a text-based document with horizontal table lines and a caption starting with Table."),
        ["Row"] = ("ردیف", "Row"),
        ["TextHeader"] = ("متن استخراج شده", "Extracted Text"),
        ["Error"] = ("خطا: {0}", "Error: {0}"),
        ["Documents"] = ("اسناد", "Documents"),
        ["Images"] = ("تصاویر", "Images"),
        ["Text"] = ("متن", "Text"),
        ["Table"] = ("جدول", "Table"),
        ["PreferenceError"] = ("ذخیرهٔ زبان برنامه ممکن نشد", "Could not save the language preference"),
    };

    private static readonly string LanguagePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocExtract", "language.txt");

    private bool english;
    private string statusKey = "Ready";
    private object[] statusArgs = [];

    private string T(string key, params object[] args)
    {
        var pair = Strings[key];
        string value = english ? pair.En : pair.Fa;
        return args.Length == 0 ? value : string.Format(value, args);
    }

    private void SetStatus(string key, params object[] args)
    {
        statusKey = key;
        statusArgs = args;
        StatusText.Text = T(key, args);
    }

    private string HistoryStatus(string value)
    {
        foreach (var key in new[] { "Done", "Empty", "BatchDone" })
            if (value == key || value == Strings[key].Fa || value == Strings[key].En)
                return T(key);
        return value;
    }

    private void InitializeLanguage()
    {
        try
        {
            english = File.Exists(LanguagePath) && File.ReadAllText(LanguagePath).Trim() == "en";
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }

        UiLanguageBox.SelectedIndex = english ? 1 : 0;
        ApplyLanguage();
        UiLanguageBox.SelectionChanged += (_, _) =>
        {
            english = UiLanguageBox.SelectedIndex == 1;
            ApplyLanguage();
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(LanguagePath)!);
                File.WriteAllText(LanguagePath, english ? "en" : "fa");
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                SetStatus("PreferenceError");
            }
        };
    }

    private void ApplyLanguage()
    {
        var culture = CultureInfo.GetCultureInfo(english ? "en-US" : "fa-IR");
        CultureInfo.CurrentUICulture = culture;
        Language = XmlLanguage.GetLanguage(culture.Name);
        FlowDirection = english ? FlowDirection.LeftToRight : FlowDirection.RightToLeft;
        foreach (var key in Strings.Keys)
            Resources[key] = T(key);

        SetStatus(statusKey, statusArgs);
    }
}
