using System.Text.RegularExpressions;
using NPOI.XWPF.UserModel;

namespace CreateRating;

internal class ScoreEntry
{
    public string Pib { get; set; } = "";     // ПІБ абітурієнта, БЕЗ дати народження
    public string Ukr { get; set; } = "";     // Українська мова
    public string Math { get; set; } = "";    // Математика
    public string Total { get; set; } = "";   // Загальний бал
}

internal static class ScoresReader
{
    private static string NormalizeHeader(string s) =>
        Regex.Replace(s.Replace("\r", " ").Replace("\n", " "), @"\s+", " ").Trim().ToLowerInvariant();

    private static string NormalizeCell(string s) =>
        Regex.Replace(s.Replace("\r", " ").Replace("\n", " "), @"\s+", " ").Trim();

    public static List<ScoreEntry> ReadScores(string path)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext != ".docx")
        {
            throw new InvalidOperationException(
                "Файл відомості потрібно зберегти у форматі .docx (не .doc).\n" +
                "Відкрийте файл у Word і виберіть \"Файл → Зберегти як\" → тип файлу \"Документ Word (*.docx)\", " +
                "потім завантажте вже цей .docx файл.");
        }

        return ReadFromDocx(path);
    }

    private static List<ScoreEntry> ReadFromDocx(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var doc = new XWPFDocument(fs);
        var entries = new List<ScoreEntry>();

        foreach (var table in doc.Tables)
        {
            if (table.Rows.Count == 0) continue;

            var headerCells = table.Rows[0].GetTableCells();
            var headerTexts = headerCells.Select(c => c.GetText()).ToList();
            var headerMap = BuildHeaderMap(headerTexts);
            if (!headerMap.ContainsKey("pib")) continue; // не та таблиця

            for (int r = 1; r < table.Rows.Count; r++)
            {
                var cells = table.Rows[r].GetTableCells();
                var texts = cells.Select(c => c.GetText()).ToList();

                string pib = GetCell(texts, headerMap, "pib");
                if (string.IsNullOrWhiteSpace(pib)) continue;

                entries.Add(new ScoreEntry
                {
                    Pib = NormalizeCell(pib),
                    Ukr = GetCell(texts, headerMap, "ukr"),
                    Math = GetCell(texts, headerMap, "math"),
                    Total = GetCell(texts, headerMap, "total"),
                });
            }
        }

        return entries;
    }

    /// <summary>
    /// Визначає, в якому стовпчику яка колонка, за текстом заголовка
    /// (шукає ключові слова, тому порядок стовпчиків не має значення).
    /// </summary>
    private static Dictionary<string, int> BuildHeaderMap(List<string> headerCells)
    {
        var map = new Dictionary<string, int>();
        for (int i = 0; i < headerCells.Count; i++)
        {
            string h = NormalizeHeader(headerCells[i]);
            if (h.Contains("піб")) map["pib"] = i;
            else if (h.Contains("українськ")) map["ukr"] = i;
            else if (h.Contains("математик")) map["math"] = i;
            else if (h.Contains("загальн")) map["total"] = i;
        }
        return map;
    }

    private static string GetCell(List<string> cells, Dictionary<string, int> map, string key) =>
        map.TryGetValue(key, out int idx) && idx < cells.Count ? NormalizeCell(cells[idx]) : "";
}