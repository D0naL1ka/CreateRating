using System.Collections.Generic;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CreateRating;

internal class SummaryResult
{
    public int UniqueApplicants;
    public int SheetsScanned;
    public readonly List<string> Log = new();
}

// Формує окрему книгу "Відомість оцінок" — по одному рядку на кожного
// УНІКАЛЬНОГО вступника, навіть якщо він фігурує на кількох аркушах
// (спеціальностях) файлу рейтингу. Колонка "Назва КП" на кожному аркуші
// вже містить повний перелік спеціальностей вступника, тому досатньо
// взяти перше знайдене входження.
internal static class ScoreSummary
{
    private static string NormalizeKey(string s) =>
        Regex.Replace(s.Trim(), @"\s+", " ").ToUpperInvariant();

    public static (XLWorkbook Workbook, SummaryResult Result) BuildScoreSummary(
        string ratingPath, AdmissionGrade grade)
    {
        var result = new SummaryResult();

        using var wbSrc = MergeLogic.OpenWorkbookShared(ratingPath);

        var wbDst = new XLWorkbook();
        var ws = wbDst.Worksheets.Add("Відомість оцінок");

        int col = 1;
        int colNum = col++;
        int colPib = col++;
        int colUm = col++;
        int colM = col++;
        int colHistory = grade == AdmissionGrade.Grade11 ? col++ : -1;
        int colExtra = grade == AdmissionGrade.Grade11 ? col++ : -1;
        int colPk = col++;
        int colRating = col++;
        int colCodes = col++;
        int lastCol = col - 1;

        ws.Cell(1, colNum).Value = "№ з/п";
        ws.Cell(1, colPib).Value = "Вступник";
        ws.Cell(1, colUm).Value = "УМ";
        ws.Cell(1, colM).Value = "М";
        if (grade == AdmissionGrade.Grade11)
        {
            ws.Cell(1, colHistory).Value = "Історія Укр.";
            ws.Cell(1, colExtra).Value = "4 ПР";
        }
        ws.Cell(1, colPk).Value = "ПК";
        ws.Cell(1, colRating).Value = "Рейтинг";
        ws.Cell(1, colCodes).Value = "Спеціальності (КП)";

        ws.Range(1, colNum, 1, lastCol).Style.Font.Bold = true;
        ws.SheetView.FreezeRows(1);

        var seen = new HashSet<string>();
        int outRow = 1;
        int num = 0;

        foreach (var wsSrc in wbSrc.Worksheets)
        {
            result.SheetsScanned++;

            var lastUsed = wsSrc.LastRowUsed();
            int maxRow = lastUsed?.RowNumber() ?? 3;

            for (int r = 4; r <= maxRow; r++)
            {
                string pib = wsSrc.Cell(r, Columns.Pib).GetString().Trim();
                if (pib.Length == 0) continue;

                string key = NormalizeKey(pib);
                if (!seen.Add(key)) continue; // вже зустрічався на іншому аркуші — пропускаємо

                num++;
                outRow++;

                ws.Cell(outRow, colNum).Value = num;
                ws.Cell(outRow, colPib).Value = pib;
                CopyValue(wsSrc.Cell(r, Columns.UM), ws.Cell(outRow, colUm));
                CopyValue(wsSrc.Cell(r, Columns.M), ws.Cell(outRow, colM));

                if (grade == AdmissionGrade.Grade11)
                {
                    CopyValue(wsSrc.Cell(r, Columns.History(grade)), ws.Cell(outRow, colHistory));
                    CopyValue(wsSrc.Cell(r, Columns.Extra(grade)), ws.Cell(outRow, colExtra));
                }

                CopyValue(wsSrc.Cell(r, Columns.PK(grade)), ws.Cell(outRow, colPk));
                CopyValue(wsSrc.Cell(r, Columns.Rating(grade)), ws.Cell(outRow, colRating));

                string codes = wsSrc.Cell(r, Columns.Codes(grade)).GetString().Trim();
                ws.Cell(outRow, colCodes).Value = codes;

                result.UniqueApplicants++;
            }
        }

        ws.Column(colPib).Width = 45;
        ws.Column(colCodes).Width = 25;
        for (int c = colUm; c <= colPk; c++)
            ws.Column(c).Width = 10;
        ws.Column(colRating).Width = 12;

        var used = ws.RangeUsed();
        used?.SetAutoFilter();

        return (wbDst, result);
    }

    private static void CopyValue(IXLCell src, IXLCell dst)
    {
        if (src.IsEmpty()) return;

        if (src.DataType == XLDataType.Number)
        {
            dst.Value = src.GetDouble();
            return;
        }

        string s = src.GetString().Trim();
        if (s.Length == 0) return;

        if (double.TryParse(s, out double num))
            dst.Value = num;
        else
            dst.Value = s;
    }
}