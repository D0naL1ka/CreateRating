using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CreateRating;

internal class ScoresResult
{
    public int UpdatedApplicants;
    public int UpdatedCells;
    public readonly List<string> NotFoundInRating = new();
    public readonly List<string> Log = new();
}

internal static class ScoresMerge
{
    private static readonly Regex DateSuffix = new(@"\s+\d{2}\.\d{2}\.\d{4}\s*$");

    private static string StripDate(string pibWithDate) => DateSuffix.Replace(pibWithDate, "").Trim();

    private static string NormalizeName(string s) => Regex.Replace(s.Trim(), @"\s+", " ").ToUpperInvariant();

    public static (XLWorkbook Workbook, ScoresResult Result) ApplyScoresGrade9(
        string ratingPath, string interviewScoresPath)
    {
        var result = new ScoresResult();

        var scores = ScoresReader.ReadInterviewScores(interviewScoresPath);
        if (scores.Count == 0)
        {
            result.Log.Add("Відомість вступного випробування порожня або дані не розпізнані.");
            return (MergeLogic.OpenWorkbookShared(ratingPath), result);
        }

        var scoreMap = BuildScoreMap(scores, result);
        var wb = MergeLogic.OpenWorkbookShared(ratingPath);
        var matchedKeys = new HashSet<string>();

        foreach (var ws in wb.Worksheets)
        {
            var lastUsed = ws.LastRowUsed();
            int maxRow = lastUsed?.RowNumber() ?? 3;

            for (int r = 4; r <= maxRow; r++)
            {
                string fullPib = ws.Cell(r, Columns.Pib).GetString().Trim();
                if (fullPib.Length == 0) continue;

                string key = NormalizeName(StripDate(fullPib));
                if (!scoreMap.TryGetValue(key, out var score)) continue;

                matchedKeys.Add(key);
                bool changed = false;

                if (score.Ukr.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.UM), score.Ukr)) changed = true;
                if (score.Math.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.M), score.Math)) changed = true;

                if (changed) result.UpdatedCells++;
            }
        }

        result.UpdatedApplicants = matchedKeys.Count;

        foreach (var kv in scoreMap)
            if (!matchedKeys.Contains(kv.Key))
                result.NotFoundInRating.Add(kv.Value.Pib);

        return (wb, result);
    }

    public static (XLWorkbook Workbook, ScoresResult Result) ApplyAdditionalPoints(
        string ratingPath, string pointsPath, AdmissionGrade grade)
    {
        var result = new ScoresResult();

        var points = ScoresReader.ReadAdditionalPoints(pointsPath);
        if (points.Count == 0)
        {
            result.Log.Add("Файл з додатковим балом порожній або дані не розпізнані.");
            return (MergeLogic.OpenWorkbookShared(ratingPath), result);
        }

        var pointsMap = new Dictionary<string, AdditionalPointEntry>();
        var duplicates = new List<string>();

        foreach (var p in points)
        {
            string key = NormalizeName(p.Pib);
            if (key.Length == 0) continue;
            if (pointsMap.ContainsKey(key)) duplicates.Add(p.Pib);
            else pointsMap[key] = p;
        }

        if (duplicates.Count > 0)
        {
            result.Log.Add("УВАГА: у файлі додаткового балу зустрічається більше одного разу (взято перший запис): " + string.Join("; ", duplicates));
        }

        var wb = MergeLogic.OpenWorkbookShared(ratingPath);
        var matchedKeys = new HashSet<string>();

        foreach (var ws in wb.Worksheets)
        {
            var lastUsed = ws.LastRowUsed();
            int maxRow = lastUsed?.RowNumber() ?? 3;

            for (int r = 4; r <= maxRow; r++)
            {
                string fullPib = ws.Cell(r, Columns.Pib).GetString().Trim();
                if (fullPib.Length == 0) continue;

                string key = NormalizeName(StripDate(fullPib));
                if (!pointsMap.TryGetValue(key, out var entry)) continue;

                matchedKeys.Add(key);
                if (entry.Points.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.PK(grade)), entry.Points))
                    result.UpdatedCells++;
            }
        }

        result.UpdatedApplicants = matchedKeys.Count;

        foreach (var kv in pointsMap)
            if (!matchedKeys.Contains(kv.Key))
                result.NotFoundInRating.Add(kv.Value.Pib);

        return (wb, result);
    }

    public static (XLWorkbook Workbook, ScoresResult Result) ApplyScoresGrade11(string ratingPath, string interviewScoresPath)
    {
        var result = new ScoresResult();

        var scores = ScoresReader.ReadInterviewScores(interviewScoresPath);
        if (scores.Count == 0)
        {
            result.Log.Add("Відомість вступного випробування порожня або дані не розпізнані.");
            return (MergeLogic.OpenWorkbookShared(ratingPath), result);
        }

        var scoreMap = BuildScoreMap(scores, result);
        var wb = MergeLogic.OpenWorkbookShared(ratingPath);
        var matchedKeys = new HashSet<string>();

        foreach (var ws in wb.Worksheets)
        {
            var lastUsed = ws.LastRowUsed();
            int maxRow = lastUsed?.RowNumber() ?? 3;

            for (int r = 4; r <= maxRow; r++)
            {
                string fullPib = ws.Cell(r, Columns.Pib).GetString().Trim();
                if (fullPib.Length == 0) continue;

                string key = NormalizeName(StripDate(fullPib));
                if (!scoreMap.TryGetValue(key, out var score)) continue;

                matchedKeys.Add(key);
                bool changed = false;

                if (score.Ukr.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.UM), score.Ukr)) changed = true;
                if (score.Math.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.M), score.Math)) changed = true;

                if (score.History.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.History(AdmissionGrade.Grade11)), score.History)) changed = true;
                if (score.Extra.Length > 0 && SetIfDifferent(ws.Cell(r, Columns.Extra(AdmissionGrade.Grade11)), score.Extra)) changed = true;

                if (changed) result.UpdatedCells++;
            }
        }

        result.UpdatedApplicants = matchedKeys.Count;

        foreach (var kv in scoreMap)
            if (!matchedKeys.Contains(kv.Key))
                result.NotFoundInRating.Add(kv.Value.Pib);

        return (wb, result);
    }

    private static Dictionary<string, ScoreEntry> BuildScoreMap(List<ScoreEntry> scores, ScoresResult result)
    {
        var map = new Dictionary<string, ScoreEntry>();
        var duplicates = new List<string>();

        foreach (var s in scores)
        {
            string key = NormalizeName(s.Pib);
            if (key.Length == 0) continue;
            if (map.ContainsKey(key)) duplicates.Add(s.Pib);
            else map[key] = s;
        }

        if (duplicates.Count > 0)
        {
            result.Log.Add("УВАГА: у відомості зустрічається більше одного разу (взято перший запис): " + string.Join("; ", duplicates));
        }

        return map;
    }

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