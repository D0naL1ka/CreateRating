using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CreateRating;

internal class ScoresResult
{
    public int UpdatedApplicants;
    public int UpdatedCells;
    public readonly List<string> NotFoundInRating = new();  // є в відомості, немає в рейтингу
    public readonly List<string> Log = new();
}

internal static class ScoresMerge
{
    // "Прізвище Ім'я По батькові 13.10.2010" -> "Прізвище Ім'я По батькові"
    private static readonly Regex DateSuffix = new(@"\s+\d{2}\.\d{2}\.\d{4}\s*$");

    private static string StripDate(string pibWithDate) => DateSuffix.Replace(pibWithDate, "").Trim();

    private static string NormalizeName(string s) =>
        Regex.Replace(s.Trim(), @"\s+", " ").ToUpperInvariant();

    /// <summary>
    /// Відкриває файл рейтингу і файл відомості, переносить УМ / М / Рейтинг (Загальний бал)
    /// для кожного вступника, знайденого у відомості за ПІБ (без урахування дати народження),
    /// на всіх аркушах рейтингу, де цей вступник зустрічається.
    /// </summary>
    public static (XLWorkbook Workbook, ScoresResult Result) ApplyScores(string ratingPath, string scoresPath)
    {
        var result = new ScoresResult();

        var scores = ScoresReader.ReadScores(scoresPath);
        if (scores.Count == 0)
        {
            throw new InvalidOperationException(
                "У файлі відомості не знайдено жодного заповненого рядка з ПІБ абітурієнта. " +
                "Перевірте, що це саме файл відомості вступного випробування.");
        }

        var scoreMap = new Dictionary<string, ScoreEntry>();
        var duplicates = new List<string>();
        foreach (var s in scores)
        {
            string key = NormalizeName(s.Pib);
            if (key.Length == 0) continue;
            if (scoreMap.ContainsKey(key))
                duplicates.Add(s.Pib);
            else
                scoreMap[key] = s;
        }

        if (duplicates.Count > 0)
        {
            result.Log.Add("УВАГА: у відомості зустрічається більше одного разу (взято перший запис): " +
                           string.Join("; ", duplicates));
        }

        var wb = MergeLogic.OpenWorkbookShared(ratingPath);
        var matchedKeys = new HashSet<string>();

        foreach (var ws in wb.Worksheets)
        {
            var lastUsed = ws.LastRowUsed();
            int maxRow = lastUsed?.RowNumber() ?? 3;

            for (int r = 4; r <= maxRow; r++)
            {
                string fullPib = ws.Cell(r, 2).GetString().Trim();
                if (fullPib.Length == 0) continue;

                string nameOnly = StripDate(fullPib);
                string key = NormalizeName(nameOnly);

                if (!scoreMap.TryGetValue(key, out var score)) continue;

                matchedKeys.Add(key);
                bool changed = false;

                if (score.Ukr.Length > 0 && SetIfDifferent(ws.Cell(r, 6), score.Ukr)) changed = true;
                if (score.Math.Length > 0 && SetIfDifferent(ws.Cell(r, 7), score.Math)) changed = true;
                if (score.Total.Length > 0 && SetIfDifferent(ws.Cell(r, 9), score.Total)) changed = true;

                if (changed) result.UpdatedCells++;
            }
        }

        result.UpdatedApplicants = matchedKeys.Count;

        foreach (var kv in scoreMap)
        {
            if (!matchedKeys.Contains(kv.Key))
                result.NotFoundInRating.Add(kv.Value.Pib);
        }

        return (wb, result);
    }

    /// <summary>Записує значення в клітинку (як число, якщо можливо), якщо воно відрізняється від поточного.</summary>
    private static bool SetIfDifferent(IXLCell cell, string newValue)
    {
        string current = cell.GetString().Trim();
        if (current == newValue.Trim()) return false;

        if (double.TryParse(newValue.Trim(), out double num))
            cell.Value = num;
        else
            cell.Value = newValue.Trim();

        return true;
    }
}