using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CreateRating;

internal class CodeInfo
{
    public bool Budget;
    public bool Contract;
    public DateTime? EarliestTime;
}

internal enum AdmissionGrade
{
    Grade9,
    Grade11
}

internal class Applicant
{
    public string Name { get; set; } = "";
    public string Contact { get; set; } = "";
    public string Email { get; set; } = "";
    public string Priv { get; set; } = "";

    public DateTime SubmitTime { get; set; } = DateTime.MaxValue;

    public List<string> CodeOrder { get; } = new();
    public Dictionary<string, CodeInfo> CodeMap { get; } = new();
}

internal class MergeResult
{
    public int UpdatedCells;
    public int AddedRows;
    public int DeletedRows;
    public readonly List<string> DeletedDetails = new();
    public readonly List<string> Log = new();
    public readonly HashSet<string> UnmappedNames = new();
}
// ДОДАНО: Динамічні номери колонок залежно від класу
internal static class Columns
{
    public const int Pib = 2;
    public const int Email = 3;
    public const int Contact = 4;
    public const int Priv = 5;
    public const int UM = 6;
    public const int M = 7;

    public static int History(AdmissionGrade g) => g == AdmissionGrade.Grade11 ? 8 : -1;
    public static int Extra(AdmissionGrade g) => g == AdmissionGrade.Grade11 ? 9 : -1;
    public static int PK(AdmissionGrade g) => g == AdmissionGrade.Grade11 ? 10 : 8;
    public static int Rating(AdmissionGrade g) => g == AdmissionGrade.Grade11 ? 11 : 9;
    public static int Codes(AdmissionGrade g) => g == AdmissionGrade.Grade11 ? 12 : 10;
    public static int SortTime(AdmissionGrade g) => g == AdmissionGrade.Grade11 ? 13 : 11;
}

internal static class MergeLogic
{
    private static readonly Dictionary<string, string> NameToCode = new()
    {
        ["Діловодство"] = "д",
        ["Журналістика"] = "ж",
        ["Фінанси і кредит"] = "ф",
        ["Організація виробництва"] = "ов",
        ["Організація виробництва(Менеджмент)"] = "ов",
        ["Організація виробництва (Менеджмент)"] = "ов",
        ["Маркетинг"] = "мр",
        ["Підприємництво, торгівля та біржова діяльність"] = "птб",
        ["Юридична офісна справа"] = "п",
        ["Інженерія програмного забезпечення"] = "іпз",
        ["Розумне програмування: інженерія ПЗ та штучний інтелект"] = "ші",
        ["Комп'ютерна інженерія"] = "кі",
        ["Комп’ютерна інженерія"] = "кі",
        ["Ком'ютерна інженерія"] = "кі",
        ["Ком’ютерна інженерія"] = "кі",
        ["Інженерія інтегрованих систем безпеки"] = "іісб",
        ["Кібербезпека"] = "кб",
        ["Телекомунікації та радіотехніка"] = "тр",
        ["Телекомунікації  та радіотехніка"] = "тр",
        ["Телекомунікація та радіотехніка"] = "тр",
        ["Видавництво та поліграфія"] = "вп",
        ["Геодезичні роботи та експлуатація геодезичного обладнання"] = "гр",
        ["Землевпорядкування"] = "зв",
        ["Туризм"] = "т",
        ["Організація перевезень та управління на автомобільному транспорті"] = "тт",
        ["Організація перевезень та управління автомобільним транспортом"] = "тт", // <-- ДОДАНО НОВИЙ ВАРІАНТ
    };

    private static readonly string[] AllCodes =
        { "д", "ж", "ф", "ов", "мр", "птб", "п", "іпз", "ші", "кі", "іісб", "кб", "тр", "вп", "гр", "зв", "т", "тт" };

    private const string HeaderKp = "Назва КП";
    private const string HeaderPib = "Вступник";
    private const string HeaderContact = "Контактний номер";
    private const string HeaderEmail = "Електронна адреса";
    private const string HeaderPriv = "Пільгові категорії";
    private const string HeaderType = "Тип пропозиції";
    private const string HeaderTime = "Час додання заяви до ЄДЕБО";
    private const string HeaderBasis = "Вступ на основі";
    private const string HeaderStatus = "Статус заявки";

    private const string BasisGrade9 = "Базова середня освіта";
    private const string BasisGrade11Worker = "Кваліфікований робітник";
    private const string BasisGrade11Full = "Повна загальна середня освіта";

    private static bool MatchesGrade(string basis, AdmissionGrade grade) => grade switch
    {
        AdmissionGrade.Grade9 => basis == BasisGrade9,
        AdmissionGrade.Grade11 => basis == BasisGrade11Worker || basis == BasisGrade11Full,
        _ => false
    };

    private const string TypeContract = "Небюджетна";
    private const string ContractSuffix = "(к)";
    private const string SortHeaderText = "Час подання (службове)";

    private static string Normalize(string? s) =>
        string.IsNullOrEmpty(s) ? "" : Regex.Replace(s.Trim(), @"\s+", " ").ToLowerInvariant();

    public static XLWorkbook OpenWorkbookShared(string path)
    {
        byte[] bytes;
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var ms = new MemoryStream())
        {
            fs.CopyTo(ms);
            bytes = ms.ToArray();
        }

        try
        {
            return new XLWorkbook(new MemoryStream(bytes));
        }
        catch (System.IO.FileFormatException)
        {
            throw new FormatException(
                $"Файл '{Path.GetFileName(path)}' має неправильний формат або пошкоджений.\n\n" +
                "Якщо це файл експорту з ЄДЕБО, він часто завантажується у старому чи веб-форматі. " +
                "Відкрийте його у звичайному Excel, натисніть 'Файл -> Зберегти як' і " +
                "обов'язково оберіть формат 'Книга Excel (*.xlsx)'.");
        }
    }

    private static Dictionary<string, int> GetHeaderMap(IXLWorksheet ws, int headerRow)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var lastCol = ws.LastColumnUsed();
        int maxCol = lastCol?.ColumnNumber() ?? 1;

        for (int c = 1; c <= maxCol; c++)
        {
            string h = Normalize(ws.Cell(headerRow, c).GetString());
            if (h.Length > 0 && !map.ContainsKey(h))
                map[h] = c;
        }
        return map;
    }

    private static int FindColumn(Dictionary<string, int> headerMap, string name)
    {
        if (headerMap.TryGetValue(name, out int col))
            return col;

        throw new InvalidOperationException($"У файлі експорту не знайдено стовпчик \"{name}\".");
    }

    private static int FindColumnPartialOrDefault(Dictionary<string, int> map, params string[] keywords)
    {
        foreach (var kw in keywords)
        {
            var match = map.Keys.FirstOrDefault(k => k.Contains(kw, StringComparison.OrdinalIgnoreCase));
            if (match != null) return map[match];
        }
        return -1;
    }

    private static CodeInfo GetOrCreateCodeInfo(Applicant app, string code)
    {
        if (!app.CodeMap.TryGetValue(code, out var info))
        {
            info = new CodeInfo();
            app.CodeMap[code] = info;
            app.CodeOrder.Add(code);
        }
        return info;
    }

    private static string BaseCode(string entry) =>
        entry.EndsWith(ContractSuffix, StringComparison.Ordinal) ? entry[..^ContractSuffix.Length] : entry;

    private static List<string> BuildCodesList(Applicant app)
    {
        var parts = new List<string>();
        foreach (var code in app.CodeOrder)
        {
            var info = app.CodeMap[code];
            if (info.Budget) parts.Add(code);
            if (info.Contract) parts.Add(code + ContractSuffix);
        }
        return parts;
    }

    private static string BuildCodesText(Applicant app) => string.Join(", ", BuildCodesList(app));

    private static (List<string> Order, Dictionary<string, Applicant> Applicants) ParseSource(
        string sourcePath, MergeResult result, AdmissionGrade grade, string? intakeTag = null)
    {
        using var wbSrc = OpenWorkbookShared(sourcePath);
        var wsSrc = wbSrc.Worksheet(1);

        var headerMap = GetHeaderMap(wsSrc, 1);
        int colKp = FindColumn(headerMap, HeaderKp);
        int colPib = FindColumn(headerMap, HeaderPib);
        int colContact = FindColumn(headerMap, HeaderContact);
        int colEmail = FindColumn(headerMap, HeaderEmail);
        int colPriv = FindColumn(headerMap, HeaderPriv);
        int colBasis = FindColumn(headerMap, HeaderBasis);
        int colStatus = FindColumn(headerMap, HeaderStatus);

        int colType = FindColumnPartialOrDefault(headerMap, "тип пропозиції");
        int colTime = FindColumnPartialOrDefault(headerMap, "час додання", "дата подання", "дата та час");

        // ДОДАНО: Колонки для бюджету та контракту
        int colBudget = FindColumnPartialOrDefault(headerMap, "претендує на бюджет");
        int colContract = FindColumnPartialOrDefault(headerMap, "претендує на контракт");

        var applicants = new Dictionary<string, Applicant>();
        var lastUsedSrc = wsSrc.LastRowUsed();
        int lastRowSrc = lastUsedSrc?.RowNumber() ?? 1;
        var sortedKeys = NameToCode.Keys.OrderByDescending(k => k.Length).ToList();

        for (int r = 2; r <= lastRowSrc; r++)
        {
            string status = wsSrc.Cell(r, colStatus).GetString().Trim();
            if (status.Contains("Скасовано", StringComparison.OrdinalIgnoreCase)) continue;

            string kpFull = wsSrc.Cell(r, colKp).GetString().Trim();
            string pib = wsSrc.Cell(r, colPib).GetString().Trim();
            if (kpFull.Length == 0 || pib.Length == 0) continue;
            if (!kpFull.Contains("Правобережний кампус", StringComparison.OrdinalIgnoreCase)) continue;

            // ДОДАНО: підтримка кількох хвиль "додаткового набору", позначених міткою "ДНx" у назві КП
            // (напр. "ДН1", "ДН2"). Звичайний набір виключає БУДЬ-ЯКУ позначену заявку;
            // кожна хвиля додаткового набору бере лише заявки зі своєю конкретною міткою.
            bool hasAnyIntakeTag = Regex.IsMatch(kpFull, @"ДН\d+", RegexOptions.IgnoreCase);
            bool matchesRequestedTag = intakeTag != null && kpFull.Contains(intakeTag, StringComparison.OrdinalIgnoreCase);

            if (intakeTag == null && hasAnyIntakeTag) continue;
            if (intakeTag != null && !matchesRequestedTag) continue;

            string basis = wsSrc.Cell(r, colBasis).GetString().Trim();
            if (!MatchesGrade(basis, grade)) continue;

            string type = colType > 0 ? wsSrc.Cell(r, colType).GetString().Trim() : "";

            bool isNonBudget = kpFull.Contains("Небюджетна", StringComparison.OrdinalIgnoreCase) ||
                               type.Contains("Небюджетна", StringComparison.OrdinalIgnoreCase);

            // ДОДАНО: Спеціальна логіка "Основна + Претендує на контракт/бюджет" для 9 класу
            if (grade == AdmissionGrade.Grade9 && type.Equals("Основна", StringComparison.OrdinalIgnoreCase))
            {
                string wantsBudget = colBudget > 0 ? wsSrc.Cell(r, colBudget).GetString().Trim().ToLowerInvariant() : "";
                string wantsContract = colContract > 0 ? wsSrc.Cell(r, colContract).GetString().Trim().ToLowerInvariant() : "";

                if (wantsContract == "так" && wantsBudget == "ні")
                {
                    isNonBudget = true; // Якщо претендує ТІЛЬКИ на контракт -> Небюджетна (з приставкою 'к')
                }
                else if (wantsContract == "так" && wantsBudget == "так")
                {
                    isNonBudget = false; // Якщо на обидва -> залишаємо як Бюджетна (Основна)
                }
            }

            string? baseCode = null;
            foreach (var key in sortedKeys)
            {
                if (kpFull.IndexOf(key, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    baseCode = NameToCode[key];
                    break;
                }
            }

            if (baseCode == null)
            {
                result.UnmappedNames.Add(kpFull);
                continue;
            }

            string displayCode = isNonBudget ? $"{baseCode}(к)" : baseCode;

            string contact = wsSrc.Cell(r, colContact).GetString().Trim();
            string email = wsSrc.Cell(r, colEmail).GetString().Trim();
            string priv = wsSrc.Cell(r, colPriv).GetString().Trim();
            string pibNorm = Normalize(pib);

            if (!applicants.TryGetValue(pibNorm, out var app))
            {
                app = new Applicant { Name = pib };
                applicants[pibNorm] = app;
            }

            if (string.IsNullOrEmpty(app.Contact) && contact.Length > 0) app.Contact = contact;
            if (string.IsNullOrEmpty(app.Email) && email.Length > 0) app.Email = email;
            if (string.IsNullOrEmpty(app.Priv) && priv.Length > 0) app.Priv = priv;

            var info = GetOrCreateCodeInfo(app, baseCode);
            if (isNonBudget) info.Contract = true;
            else info.Budget = true;

            if (colTime > 0)
            {
                var timeCell = wsSrc.Cell(r, colTime);
                DateTime? time = null;
                if (!timeCell.IsEmpty())
                {
                    try { time = timeCell.GetDateTime(); }
                    catch { if (DateTime.TryParse(timeCell.GetString(), out var parsed)) time = parsed; }
                }

                if (time.HasValue && (!info.EarliestTime.HasValue || time.Value < info.EarliestTime.Value))
                    info.EarliestTime = time.Value;
            }
        }

        var order = applicants.Values
            .OrderBy(a => a.SubmitTime)
            .ThenBy(a => a.Name)
            .Select(a => Normalize(a.Name))
            .ToList();

        return (order, applicants);
    }

    private static void EnsureSortColumnHeader(IXLWorksheet ws, AdmissionGrade grade)
    {
        int sortCol = Columns.SortTime(grade);
        var headerCell = ws.Cell(3, sortCol);
        if (headerCell.GetString().Trim().Length == 0)
        {
            headerCell.Value = SortHeaderText;
            ws.Column(sortCol).Hide();
        }
    }

    private static void UpdateSortCell(IXLCell cell, DateTime candidate)
    {
        bool shouldSet = true;
        if (!cell.IsEmpty())
        {
            try
            {
                var existing = cell.GetDateTime();
                shouldSet = candidate < existing;
            }
            catch { shouldSet = true; }
        }
        if (shouldSet) cell.Value = candidate;
    }

    private static void SortSheetByTime(IXLWorksheet ws, AdmissionGrade grade)
    {
        int sortCol = Columns.SortTime(grade);
        var lastUsedRow = ws.LastRowUsed();
        int maxRow = lastUsedRow?.RowNumber() ?? 3;
        if (maxRow <= 3) return;

        var lastUsedCol = ws.LastColumnUsed();
        int maxCol = Math.Max(lastUsedCol?.ColumnNumber() ?? sortCol, sortCol);

        var range = ws.Range(4, 1, maxRow, maxCol);
        range.Sort(sortCol.ToString());
    }

    public static (XLWorkbook Workbook, MergeResult Result) BuildRatingWorkbook(
        string sourcePath, AdmissionGrade grade, string? intakeTag = null)
    {
        var result = new MergeResult();
        var (order, applicants) = ParseSource(sourcePath, result, grade, intakeTag);

        var wbDst = new XLWorkbook();
        var sheetLastRow = new Dictionary<string, int>();

        foreach (var code in AllCodes)
        {
            var ws = wbDst.Worksheets.Add(code);

            ws.Cell(3, 1).Value = "№ з/п";
            ws.Cell(3, Columns.Pib).Value = "Вступник";
            ws.Cell(3, Columns.Email).Value = "Електронна адреса";
            ws.Cell(3, Columns.Contact).Value = "Контактний номер";
            ws.Cell(3, Columns.Priv).Value = "Пільгові категорії";
            ws.Cell(3, Columns.UM).Value = "УМ";
            ws.Cell(3, Columns.M).Value = "М";

            if (grade == AdmissionGrade.Grade11)
            {
                ws.Cell(3, Columns.History(grade)).Value = "Історія Укр.";
                ws.Cell(3, Columns.Extra(grade)).Value = "4 ПР";
            }

            ws.Cell(3, Columns.PK(grade)).Value = "ПК";
            ws.Cell(3, Columns.Rating(grade)).Value = "Рейтинг";
            ws.Cell(3, Columns.Codes(grade)).Value = "Назва КП";
            ws.Cell(3, Columns.SortTime(grade)).Value = SortHeaderText;

            ws.Range(3, 1, 3, Columns.SortTime(grade)).Style.Font.Bold = true;
            ws.Column(Columns.Pib).Width = 45;
            ws.Column(Columns.Email).Width = 30;
            ws.Column(Columns.Contact).Width = 30;
            ws.Column(Columns.Codes(grade)).Width = 20;
            ws.Column(Columns.SortTime(grade)).Hide();

            sheetLastRow[code] = 3;
        }

        foreach (var pibNorm in order)
        {
            var app = applicants[pibNorm];
            string codesText = BuildCodesText(app);

            foreach (var baseCode in app.CodeOrder)
            {
                var ws = wbDst.Worksheet(baseCode);
                int newRow = sheetLastRow[baseCode] + 1;

                ws.Cell(newRow, Columns.Pib).Value = app.Name;
                ws.Cell(newRow, Columns.Email).Value = app.Email;
                ws.Cell(newRow, Columns.Contact).Value = app.Contact;
                ws.Cell(newRow, Columns.Priv).Value = app.Priv;
                ws.Cell(newRow, Columns.Codes(grade)).Value = codesText;

                if (app.CodeMap[baseCode].EarliestTime is DateTime t)
                    ws.Cell(newRow, Columns.SortTime(grade)).Value = t;

                sheetLastRow[baseCode] = newRow;
                result.AddedRows++;
            }

            result.Log.Add($"{pibNorm}: {codesText}");
        }

        foreach (var code in AllCodes)
            SortSheetByTime(wbDst.Worksheet(code), grade);

        return (wbDst, result);
    }

    public static (XLWorkbook Workbook, MergeResult Result) Merge(
        string sourcePath, string targetPath, AdmissionGrade grade, string? intakeTag = null)
    {
        var result = new MergeResult();
        var (order, newApplicants) = ParseSource(sourcePath, result, grade, intakeTag);

        var wbDst = OpenWorkbookShared(targetPath);

        var codeSheetName = new Dictionary<string, string>();
        foreach (var code in AllCodes)
        {
            if (wbDst.Worksheets.Contains(code)) codeSheetName[code] = wbDst.Worksheet(code).Name;
            else result.Log.Add($"УВАГА: не знайдено аркуш для коду '{code}' — пропущено.");
        }

        var processed = new HashSet<(string PibNorm, string Code)>();

        foreach (var code in AllCodes)
        {
            if (!codeSheetName.TryGetValue(code, out var sheetName)) continue;

            var ws = wbDst.Worksheet(sheetName);
            EnsureSortColumnHeader(ws, grade);

            int maxRow = ws.LastRowUsed()?.RowNumber() ?? 3;

            for (int r = maxRow; r >= 4; r--)
            {
                string pib = ws.Cell(r, Columns.Pib).GetString().Trim();
                if (string.IsNullOrEmpty(pib)) continue;

                string pibNorm = Normalize(pib);

                if (!newApplicants.TryGetValue(pibNorm, out var newApp) || !newApp.CodeMap.ContainsKey(code))
                {
                    ws.Row(r).Delete();
                    result.DeletedRows++;
                    result.DeletedDetails.Add($"• {pib} (з аркуша '{sheetName}')");
                    continue;
                }

                processed.Add((pibNorm, code));
                string newCodesText = BuildCodesText(newApp);

                if (ws.Cell(r, Columns.Codes(grade)).GetString() != newCodesText)
                {
                    ws.Cell(r, Columns.Codes(grade)).Value = newCodesText;
                    result.UpdatedCells++;
                }

                if (ws.Cell(r, Columns.Email).GetString().Length == 0 && newApp.Email.Length > 0)
                    ws.Cell(r, Columns.Email).Value = newApp.Email;
                if (ws.Cell(r, Columns.Contact).GetString().Length == 0 && newApp.Contact.Length > 0)
                    ws.Cell(r, Columns.Contact).Value = newApp.Contact;
                if (ws.Cell(r, Columns.Priv).GetString().Length == 0 && newApp.Priv.Length > 0)
                    ws.Cell(r, Columns.Priv).Value = newApp.Priv;

                if (newApp.CodeMap.TryGetValue(code, out var info) && info.EarliestTime is DateTime newTime)
                    UpdateSortCell(ws.Cell(r, Columns.SortTime(grade)), newTime);
            }
        }

        var sheetLastRow = new Dictionary<string, int>();
        foreach (var code in AllCodes)
        {
            if (codeSheetName.TryGetValue(code, out var sn))
                sheetLastRow[code] = wbDst.Worksheet(sn).LastRowUsed()?.RowNumber() ?? 3;
        }

        foreach (var pibNorm in order)
        {
            var newApp = newApplicants[pibNorm];
            string newCodesText = BuildCodesText(newApp);

            foreach (var baseCode in newApp.CodeOrder)
            {
                if (processed.Contains((pibNorm, baseCode))) continue;
                if (!codeSheetName.TryGetValue(baseCode, out var sheetName)) continue;

                var ws = wbDst.Worksheet(sheetName);
                int newRow = sheetLastRow[baseCode] + 1;

                ws.Cell(newRow, Columns.Pib).Value = newApp.Name;
                ws.Cell(newRow, Columns.Email).Value = newApp.Email;
                ws.Cell(newRow, Columns.Contact).Value = newApp.Contact;
                ws.Cell(newRow, Columns.Priv).Value = newApp.Priv;
                ws.Cell(newRow, Columns.Codes(grade)).Value = newCodesText;

                if (newApp.CodeMap.TryGetValue(baseCode, out var info) && info.EarliestTime is DateTime t)
                    ws.Cell(newRow, Columns.SortTime(grade)).Value = t;

                sheetLastRow[baseCode] = newRow;
                result.AddedRows++;
            }
        }

        foreach (var sheetName in codeSheetName.Values.Distinct())
            SortSheetByTime(wbDst.Worksheet(sheetName), grade);

        return (wbDst, result);
    }
}