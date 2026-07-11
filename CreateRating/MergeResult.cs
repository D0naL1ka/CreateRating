using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CreateRating;

internal class CodeInfo
{
    public bool Budget;
    public bool Contract;
    public DateTime? EarliestTime;
}

internal class Applicant
{
    public string Contact { get; set; } = "";
    public string Email { get; set; } = "";
    public string Priv { get; set; } = "";

    // Порядок появи кодів (для стабільного формування тексту у стовпчику J)
    public List<string> CodeOrder { get; } = new();
    public Dictionary<string, CodeInfo> CodeMap { get; } = new();
}

internal class MergeResult
{
    public int UpdatedCells;
    public int AddedRows;
    public readonly List<string> Log = new();
    public readonly HashSet<string> UnmappedNames = new();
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

    // Значення стовпчика "Тип пропозиції" у файлі експорту.
    // Усе, що не дорівнює TypeContract ("Небюджетна"), трактується як бюджетна ("Основна").
    private const string TypeContract = "Небюджетна";

    // Приставка, яка додається до коду спеціальності для небюджетної (контрактної) пропозиції.
    private const string ContractSuffix = "(к)";

    // Прихована службова колонка (K), у якій зберігається найраніший час подання заяви
    // до ЄДЕБО для цього вступника на цій спеціальності — використовується лише для сортування
    // і має бути прихована від користувача.
    private const int ColSortTime = 11;
    private const string SortHeaderText = "Час подання (службове)";

    private static string Normalize(string? s) =>
        string.IsNullOrEmpty(s) ? "" : Regex.Replace(s.Trim(), @"\s+", " ");

    /// <summary>
    /// Відкриває Excel-файл у режимі спільного доступу (щоб не заважати Excel тримати файл відкритим)
    /// і повністю копіює його вміст у пам'ять, щоб книга залишалась робочою аж до збереження.
    /// </summary>
    internal static XLWorkbook OpenWorkbookShared(string path)
    {
        byte[] bytes;
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var ms = new MemoryStream())
        {
            fs.CopyTo(ms);
            bytes = ms.ToArray();
        }

        // MemoryStream навмисно НЕ закриваємо через using — ClosedXML має
        // залишатись здатним читати з нього аж до виклику SaveAs.
        return new XLWorkbook(new MemoryStream(bytes));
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

        throw new InvalidOperationException(
            $"У файлі експорту не знайдено стовпчик \"{name}\" у першому рядку. " +
            $"Наявні заголовки: {string.Join(", ", headerMap.Keys)}");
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

    /// <summary>Прибирає приставку "(к)" з коду, щоб отримати назву аркуша.</summary>
    private static string BaseCode(string entry) =>
        entry.EndsWith(ContractSuffix, StringComparison.Ordinal)
            ? entry[..^ContractSuffix.Length]
            : entry;

    /// <summary>
    /// Формує список записів для стовпчика J для вступника: код без приставки — якщо є
    /// бюджетна пропозиція на цю спеціальність, код з приставкою "(к)" — якщо є небюджетна.
    /// Якщо є обидві, буде два записи: "птб, птб(к)".
    /// </summary>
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
        string sourcePath, MergeResult result)
    {
        using var wbSrc = OpenWorkbookShared(sourcePath);
        var wsSrc = wbSrc.Worksheet(1);

        var headerMap = GetHeaderMap(wsSrc, 1);
        int colKp = FindColumn(headerMap, HeaderKp);
        int colPib = FindColumn(headerMap, HeaderPib);
        int colContact = FindColumn(headerMap, HeaderContact);
        int colEmail = FindColumn(headerMap, HeaderEmail);
        int colPriv = FindColumn(headerMap, HeaderPriv);
        int colType = FindColumn(headerMap, HeaderType);
        int colTime = FindColumn(headerMap, HeaderTime);

        var order = new List<string>();
        var applicants = new Dictionary<string, Applicant>();

        var lastUsedSrc = wsSrc.LastRowUsed();
        int lastRowSrc = lastUsedSrc?.RowNumber() ?? 1;

        for (int r = 2; r <= lastRowSrc; r++)
        {
            string kpFull = wsSrc.Cell(r, colKp).GetString().Trim();
            string pib = wsSrc.Cell(r, colPib).GetString().Trim();
            if (kpFull.Length == 0 || pib.Length == 0) continue;
            if (!kpFull.Contains("Правобережний кампус")) continue;

            string baseName = kpFull.Replace("(Правобережний кампус)", "").Trim();
            if (!NameToCode.TryGetValue(baseName, out var code))
            {
                result.UnmappedNames.Add(baseName);
                continue;
            }

            string contact = wsSrc.Cell(r, colContact).GetString().Trim();
            string email = wsSrc.Cell(r, colEmail).GetString().Trim();
            string priv = wsSrc.Cell(r, colPriv).GetString().Trim();
            string type = wsSrc.Cell(r, colType).GetString().Trim();

            DateTime? time = null;
            var timeCell = wsSrc.Cell(r, colTime);
            if (!timeCell.IsEmpty())
            {
                try { time = timeCell.GetDateTime(); }
                catch
                {
                    if (DateTime.TryParse(timeCell.GetString(), out var parsed)) time = parsed;
                }
            }

            string pibNorm = Normalize(pib);
            if (!applicants.TryGetValue(pibNorm, out var app))
            {
                app = new Applicant();
                applicants[pibNorm] = app;
                order.Add(pibNorm);
            }

            if (app.Contact.Length == 0 && contact.Length > 0) app.Contact = contact;
            if (app.Email.Length == 0 && email.Length > 0) app.Email = email;
            if (app.Priv.Length == 0 && priv.Length > 0) app.Priv = priv;

            var info = GetOrCreateCodeInfo(app, code);
            if (type == TypeContract) info.Contract = true;
            else info.Budget = true;

            if (time.HasValue && (!info.EarliestTime.HasValue || time.Value < info.EarliestTime.Value))
                info.EarliestTime = time.Value;
        }

        return (order, applicants);
    }

    /// <summary>Додає заголовок службової колонки сортування, якщо його ще немає (для старих файлів).</summary>
    private static void EnsureSortColumnHeader(IXLWorksheet ws)
    {
        var headerCell = ws.Cell(3, ColSortTime);
        if (headerCell.GetString().Trim().Length == 0)
        {
            headerCell.Value = SortHeaderText;
            ws.Column(ColSortTime).Hide();
        }
    }

    /// <summary>Записує у службову клітинку сортування найраніший з відомих часів.</summary>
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
            catch
            {
                shouldSet = true; // у клітинці було щось некоректне — перезаписуємо
            }
        }
        if (shouldSet) cell.Value = candidate;
    }

    /// <summary>
    /// Сортує рядки з даними (4..lastRow) аркуша за службовою колонкою "Час подання"
    /// (ColSortTime), від найранішого до найпізнішого. Використовує вбудований Range.Sort,
    /// тому переносяться цілі рядки разом з усіма стовпчиками й форматуванням.
    /// </summary>
    private static void SortSheetByTime(IXLWorksheet ws)
    {
        var lastUsedRow = ws.LastRowUsed();
        int maxRow = lastUsedRow?.RowNumber() ?? 3;
        if (maxRow <= 3) return; // немає даних для сортування

        var lastUsedCol = ws.LastColumnUsed();
        int maxCol = Math.Max(lastUsedCol?.ColumnNumber() ?? ColSortTime, ColSortTime);

        var range = ws.Range(4, 1, maxRow, maxCol);
        // Індекс колонки для Sort() задається відносно початку діапазону (тут діапазон
        // починається з колонки 1, тому відносний індекс дорівнює ColSortTime).
        range.Sort(ColSortTime.ToString());
    }

    /// <summary>
    /// Створює нову книгу "рейтинг" з нуля лише на основі файлу експорту.
    /// </summary>
    public static (XLWorkbook Workbook, MergeResult Result) BuildRatingWorkbook(string sourcePath)
    {
        var result = new MergeResult();
        var (order, applicants) = ParseSource(sourcePath, result);

        var wbDst = new XLWorkbook();
        var sheetLastRow = new Dictionary<string, int>();

        foreach (var code in AllCodes)
        {
            var ws = wbDst.Worksheets.Add(code);

            ws.Cell(3, 1).Value = "№ з/п";
            ws.Cell(3, 2).Value = "Вступник";
            ws.Cell(3, 3).Value = "Електронна адреса";
            ws.Cell(3, 4).Value = "Контактний номер";
            ws.Cell(3, 5).Value = "Пільгові категорії";
            ws.Cell(3, 6).Value = "УМ";
            ws.Cell(3, 7).Value = "М";
            ws.Cell(3, 8).Value = "ПК";
            ws.Cell(3, 9).Value = "Рейтинг";
            ws.Cell(3, ColSortTime).Value = SortHeaderText;
            ws.Range(3, 1, 3, 9).Style.Font.Bold = true;
            ws.Column(2).Width = 45;
            ws.Column(3).Width = 30;
            ws.Column(4).Width = 30;
            ws.Column(10).Width = 20;
            ws.Column(ColSortTime).Hide();

            sheetLastRow[code] = 3;
        }

        foreach (var pibNorm in order)
        {
            var app = applicants[pibNorm];
            string codesText = BuildCodesText(app);

            foreach (var code in app.CodeOrder)
            {
                var ws = wbDst.Worksheet(code);
                int newRow = sheetLastRow[code] + 1;

                ws.Cell(newRow, 2).Value = pibNorm;
                ws.Cell(newRow, 3).Value = app.Email;
                ws.Cell(newRow, 4).Value = app.Contact;
                ws.Cell(newRow, 5).Value = app.Priv;
                ws.Cell(newRow, 10).Value = codesText;

                if (app.CodeMap[code].EarliestTime is DateTime t)
                    ws.Cell(newRow, ColSortTime).Value = t;

                sheetLastRow[code] = newRow;
                result.AddedRows++;
            }

            result.Log.Add($"{pibNorm}: {codesText}");
        }

        foreach (var code in AllCodes)
            SortSheetByTime(wbDst.Worksheet(code));

        return (wbDst, result);
    }

    /// <summary>
    /// Оновлює вже наявний файл "рейтинг": дописує нових вступників і синхронізує
    /// список спеціальностей (стовпчик J) для тих, хто вже є, після чого пересортовує
    /// кожен аркуш за часом подання заяви до ЄДЕБО.
    /// </summary>
    public static (XLWorkbook Workbook, MergeResult Result) Merge(string sourcePath, string targetPath)
    {
        var result = new MergeResult();
        var (order, applicants) = ParseSource(sourcePath, result);

        var wbDst = OpenWorkbookShared(targetPath);

        var codeSheetName = new Dictionary<string, string>();
        foreach (var code in AllCodes)
        {
            if (wbDst.Worksheets.Contains(code)) codeSheetName[code] = code;
            else result.Log.Add($"УВАГА: не знайдено аркуш для коду '{code}' — пропущено.");
        }

        var sheetPibRow = new Dictionary<string, Dictionary<string, int>>();
        var sheetLastRow = new Dictionary<string, int>();

        foreach (var sheetName in codeSheetName.Values.Distinct())
        {
            var ws = wbDst.Worksheet(sheetName);
            EnsureSortColumnHeader(ws);

            var map = new Dictionary<string, int>();
            int lastRow = 3;
            var lastUsed = ws.LastRowUsed();
            int maxR = lastUsed?.RowNumber() ?? 3;

            for (int r = 4; r <= maxR; r++)
            {
                string v = ws.Cell(r, 2).GetString().Trim();
                if (v.Length > 0)
                {
                    map[Normalize(v)] = r;
                    lastRow = r;
                }
            }

            sheetPibRow[sheetName] = map;
            sheetLastRow[sheetName] = lastRow;
        }

        foreach (var pibNorm in order)
        {
            var app = applicants[pibNorm];
            var newEntries = BuildCodesList(app); // напр. ["птб", "птб(к)"]

            // Шукаємо вже наявний список у J (може містити коди з попередніх вивантажень).
            string existingText = "";
            foreach (var entry in newEntries)
            {
                string baseCode = BaseCode(entry);
                if (!codeSheetName.TryGetValue(baseCode, out var sheetName)) continue;
                if (sheetPibRow[sheetName].TryGetValue(pibNorm, out int row))
                {
                    var val = wbDst.Worksheet(sheetName).Cell(row, 10).GetString();
                    if (val.Length > 0) { existingText = val; break; }
                }
            }

            var entries = existingText.Length == 0
                ? new List<string>()
                : existingText.Split(',').Select(s => s.Trim()).Where(s => s.Length > 0).ToList();

            bool changed = false;
            foreach (var entry in newEntries)
            {
                if (!entries.Contains(entry))
                {
                    entries.Add(entry);
                    changed = true;
                }
            }

            string newText = string.Join(", ", entries);

            foreach (var entry in entries)
            {
                string baseCode = BaseCode(entry);
                if (!codeSheetName.TryGetValue(baseCode, out var sheetName)) continue;

                var ws = wbDst.Worksheet(sheetName);
                var map = sheetPibRow[sheetName];
                app.CodeMap.TryGetValue(baseCode, out var info);

                if (map.TryGetValue(pibNorm, out int row))
                {
                    string oldJ = ws.Cell(row, 10).GetString();
                    if (oldJ != newText)
                    {
                        ws.Cell(row, 10).Value = newText;
                        result.UpdatedCells++;
                    }
                    if (ws.Cell(row, 3).GetString().Length == 0 && app.Email.Length > 0)
                        ws.Cell(row, 3).Value = app.Email;
                    if (ws.Cell(row, 4).GetString().Length == 0 && app.Contact.Length > 0)
                        ws.Cell(row, 4).Value = app.Contact;
                    if (ws.Cell(row, 5).GetString().Length == 0 && app.Priv.Length > 0)
                        ws.Cell(row, 5).Value = app.Priv;

                    if (info?.EarliestTime is DateTime newTime)
                        UpdateSortCell(ws.Cell(row, ColSortTime), newTime);
                }
                else
                {
                    int newRow = sheetLastRow[sheetName] + 1;
                    ws.Cell(newRow, 2).Value = pibNorm;
                    ws.Cell(newRow, 3).Value = app.Email;
                    ws.Cell(newRow, 4).Value = app.Contact;
                    ws.Cell(newRow, 5).Value = app.Priv;
                    ws.Cell(newRow, 10).Value = newText;

                    if (info?.EarliestTime is DateTime t)
                        ws.Cell(newRow, ColSortTime).Value = t;

                    sheetLastRow[sheetName] = newRow;
                    map[pibNorm] = newRow;
                    result.AddedRows++;
                    result.Log.Add($"Новий рядок: {pibNorm} -> аркуш \"{sheetName}\"");
                }
            }

            if (changed)
                result.Log.Add($"Оновлено список КП для {pibNorm}: {newText}");
        }

        foreach (var sheetName in codeSheetName.Values.Distinct())
            SortSheetByTime(wbDst.Worksheet(sheetName));

        return (wbDst, result);
    }
}