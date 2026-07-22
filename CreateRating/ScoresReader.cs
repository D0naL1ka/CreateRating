using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using NPOI.XWPF.UserModel;

namespace CreateRating;

internal class ScoreEntry
{
    public string Pib { get; set; } = "";
    public string Ukr { get; set; } = "";
    public string Math { get; set; } = "";
    public string History { get; set; } = "";
    public string Extra { get; set; } = "";
    public string Total { get; set; } = "";
}

internal class AdditionalPointEntry
{
    public string Pib { get; set; } = "";
    public string Points { get; set; } = "";
}

internal static class ScoresReader
{
    private static string NormalizeHeader(string s) =>
        Regex.Replace(s.Replace("\r", " ").Replace("\n", " "), @"\s+", " ").Trim().ToLowerInvariant();

    private static string NormalizeCell(string s) =>
        Regex.Replace(s.Replace("\r", " ").Replace("\n", " "), @"\s+", " ").Trim();

    private static void EnsureDocx(string path)
    {
        if (!Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException(
                "Файл потрібно зберегти у форматі .docx (не .doc).\n" +
                "Відкрийте файл у Word і виберіть \"Файл → Зберегти як\" → тип файлу \"Документ Word (*.docx)\", " +
                "потім завантажте вже цей .docx файл.");
        }
    }

    public static List<ScoreEntry> ReadInterviewScores(string path)
    {
        EnsureDocx(path);
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var doc = new XWPFDocument(fs);
        var entries = new List<ScoreEntry>();

        foreach (var table in doc.Tables)
        {
            var map = new Dictionary<string, int>();
            int headerRowIndex = 0;

            for (int r = 0; r < Math.Min(4, table.Rows.Count); r++)
            {
                var cells = table.Rows[r].GetTableCells();
                for (int i = 0; i < cells.Count; i++)
                {
                    string h = NormalizeHeader(cells[i].GetText());
                    if (h.Contains("піб") || h.Contains("прізвище") || h.Contains("вступник") || h.Contains("слухач")) map["pib"] = i;
                    if (h.Contains("українськ") || h.Contains("укр.мова")) map["ukr"] = i;
                    if (h.Contains("математик")) map["math"] = i;
                    if (h.Contains("істор")) map["history"] = i;
                    if (h.Contains("загальн")) map["total"] = i;
                }
                if (map.ContainsKey("pib") && map.ContainsKey("ukr"))
                {
                    headerRowIndex = r;
                    break;
                }
            }

            if (!map.ContainsKey("pib")) continue;

            if (map.ContainsKey("history") && map.ContainsKey("total"))
            {
                int hist = map["history"];
                int tot = map["total"];
                if (tot > hist + 1) map["extra"] = hist + 1;
            }

            for (int r = headerRowIndex + 1; r < table.Rows.Count; r++)
            {
                var cells = table.Rows[r].GetTableCells();
                string pib = GetCell(cells, map, "pib");
                if (string.IsNullOrWhiteSpace(pib)) continue;

                entries.Add(new ScoreEntry
                {
                    Pib = NormalizeCell(pib),
                    Ukr = GetCell(cells, map, "ukr"),
                    Math = GetCell(cells, map, "math"),
                    History = GetCell(cells, map, "history"),
                    Extra = GetCell(cells, map, "extra"),
                    Total = GetCell(cells, map, "total"),
                });
            }
        }
        return entries;
    }

    public static List<AdditionalPointEntry> ReadAdditionalPoints(string path)
    {
        EnsureDocx(path);
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var doc = new XWPFDocument(fs);
        var entries = new List<AdditionalPointEntry>();

        foreach (var table in doc.Tables)
        {
            int pibCol = -1;
            bool isRightTable = false;

            for (int r = 0; r < Math.Min(4, table.Rows.Count); r++)
            {
                var cells = table.Rows[r].GetTableCells();
                for (int i = 0; i < cells.Count; i++)
                {
                    string h = NormalizeHeader(cells[i].GetText());
                    if (h.Contains("піб") || h.Contains("прізвище") || h.Contains("вступник") || h.Contains("слухач"))
                        pibCol = i;
                    if (h.Contains("додатков") || h.Contains("правил"))
                        isRightTable = true;
                }
                if (pibCol >= 0 && isRightTable) break;
            }

            if (!isRightTable || pibCol < 0) continue;

            for (int r = 1; r < table.Rows.Count; r++)
            {
                var cells = table.Rows[r].GetTableCells();
                if (cells.Count <= pibCol) continue;

                string pibRaw = NormalizeCell(cells[pibCol].GetText());
                string pointsRaw = NormalizeCell(cells[cells.Count - 1].GetText());

                if (!string.IsNullOrWhiteSpace(pibRaw) && pibRaw.Contains(" "))
                {
                    var match = Regex.Match(pointsRaw, @"\d+");
                    if (match.Success)
                    {
                        entries.Add(new AdditionalPointEntry
                        {
                            Pib = pibRaw,
                            Points = match.Value
                        });
                    }
                }
            }
        }
        return entries;
    }

    private static string GetCell(List<XWPFTableCell> cells, Dictionary<string, int> map, string key)
    {
        if (map.TryGetValue(key, out int idx) && idx >= 0 && idx < cells.Count)
            return NormalizeCell(cells[idx].GetText());
        return "";
    }
}