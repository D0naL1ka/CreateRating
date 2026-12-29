using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using ClosedXML.Excel;

namespace CreateRating;

public partial class Form1 : Form
{
    public Form1()
    {
        InitializeComponent();

        menuBuild9.Click += (_, _) => BuildRating(AdmissionGrade.Grade9, "рейтинг_9клас.xlsm");
        menuBuild11.Click += (_, _) => BuildRating(AdmissionGrade.Grade11, "рейтинг_11клас.xlsm");
        menuUpdate9.Click += (_, _) => UpdateRating(AdmissionGrade.Grade9,
            "Оберіть файл рейтингу 9 класу для оновлення", "рейтинг_9клас_оновлено.xlsm");
        menuUpdate11.Click += (_, _) => UpdateRating(AdmissionGrade.Grade11,
            "Оберіть файл рейтингу 11 класу для оновлення", "рейтинг_11клас_оновлено.xlsm");

        menuScores9.Click += (_, _) => ApplyScoresGrade9();
        menuScores11.Click += (_, _) => ApplyScoresGrade11();

        menuPoints9.Click += (_, _) => ApplyPointsGrade9();
        menuPoints11.Click += (_, _) => ApplyPointsGrade11();

        menuSummary9.Click += (_, _) => BuildScoreSummary(AdmissionGrade.Grade9, "Відомість_оцінок_9клас.xlsx");
        menuSummary11.Click += (_, _) => BuildScoreSummary(AdmissionGrade.Grade11, "Відомість_оцінок_11клас.xlsx");

        // Додатковий набір (ДН1) — 9 та 11 класи
        menuAddIntakeBuild9.Click += (_, _) => BuildRating(AdmissionGrade.Grade9, "рейтинг_9клас_додатковий_набір.xlsm", intakeTag: "ДН1");
        menuAddIntakeUpdate9.Click += (_, _) => UpdateRating(AdmissionGrade.Grade9,
            "Оберіть файл рейтингу 9 класу (додатковий набір) для оновлення",
            "рейтинг_9клас_додатковий_набір_оновлено.xlsm", intakeTag: "ДН1");
        menuAddIntakeScores9.Click += (_, _) => ApplyScoresGrade9(
            "Оберіть файл рейтингу 9 класу (додатковий набір) для оновлення оцінок");

        menuAddIntakeBuild11.Click += (_, _) => BuildRating(AdmissionGrade.Grade11, "рейтинг_11клас_додатковий_набір.xlsm", intakeTag: "ДН1");
        menuAddIntakeUpdate11.Click += (_, _) => UpdateRating(AdmissionGrade.Grade11,
            "Оберіть файл рейтингу 11 класу (додатковий набір) для оновлення",
            "рейтинг_11клас_додатковий_набір_оновлено.xlsm", intakeTag: "ДН1");
        menuAddIntakeScores11.Click += (_, _) => ApplyScoresGrade11(
            "Оберіть файл рейтингу 11 класу (додатковий набір) для оновлення оцінок");

        // Додатковий набір - 2 (ДН2) — лише 9 клас
        menuAddIntake2Build9.Click += (_, _) => BuildRating(AdmissionGrade.Grade9, "рейтинг_9клас_додатковий_набір_2.xlsm", intakeTag: "ДН2");
        menuAddIntake2Update9.Click += (_, _) => UpdateRating(AdmissionGrade.Grade9,
            "Оберіть файл рейтингу 9 класу (додатковий набір - 2) для оновлення",
            "рейтинг_9клас_додатковий_набір_2_оновлено.xlsm", intakeTag: "ДН2");
        menuAddIntake2Scores9.Click += (_, _) => ApplyScoresGrade9(
            "Оберіть файл рейтингу 9 класу (додатковий набір - 2) для оновлення оцінок");
    }

    private void BuildRating(AdmissionGrade grade, string defaultFileName, string? intakeTag = null)
    {
        using var exportDlg = new OpenFileDialog
        {
            Title = "Оберіть файл експорту заяв від адміністратора ЄДЕБО",
            Filter = "Excel файли (*.xlsx)|*.xlsx"
        };
        if (exportDlg.ShowDialog() != DialogResult.OK) return;

        string sourcePath = exportDlg.FileName;

        RunBackground(
            () => MergeLogic.BuildRatingWorkbook(sourcePath, grade, intakeTag),
            (workbook, result) => SaveRatingWorkbook(workbook, result, vbaSourcePath: null, defaultFileName));
    }

    private void UpdateRating(AdmissionGrade grade, string dialogTitle, string defaultFileName, string? intakeTag = null)
    {
        using var exportDlg = new OpenFileDialog
        {
            Title = "Оберіть файл експорту заяв від адміністратора ЄДЕБО",
            Filter = "Excel файли (*.xlsx)|*.xlsx"
        };
        if (exportDlg.ShowDialog() != DialogResult.OK) return;

        using var targetDlg = new OpenFileDialog
        {
            Title = dialogTitle,
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (targetDlg.ShowDialog() != DialogResult.OK) return;

        string sourcePath = exportDlg.FileName;
        string targetPath = targetDlg.FileName;

        RunBackground(
            () => MergeLogic.Merge(sourcePath, targetPath, grade, intakeTag),
            (workbook, result) => SaveRatingWorkbook(workbook, result, vbaSourcePath: targetPath, defaultFileName));
    }

    private void RunBackground(
        Func<(XLWorkbook Workbook, MergeResult Result)> work,
        Action<XLWorkbook, MergeResult> onSuccess)
    {
        SetBusyState(true);

        Task.Run(work).ContinueWith(t =>
        {
            Invoke(() =>
            {
                SetBusyState(false);

                if (t.IsFaulted)
                {
                    var ex = t.Exception?.GetBaseException() ?? new Exception("Невідома помилка.");
                    MessageBox.Show(FriendlyError(ex),
                        "Помилка обробки — виправте файл і спробуйте ще раз",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var (workbook, result) = t.Result;

                if (result.UnmappedNames.Count > 0)
                {
                    MessageBox.Show(
                        "Оброблено успішно, але деякі назви КП не вдалось зіставити з кодом:\n\n" +
                        string.Join("\n", result.UnmappedNames),
                        "Увага", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                onSuccess(workbook, result);
            });
        });
    }

    private void SaveRatingWorkbook(XLWorkbook workbook, MergeResult result, string? vbaSourcePath, string defaultFileName)
    {
        using var dlg = new SaveFileDialog
        {
            Title = "Куди зберегти файл рейтингу",
            Filter = "Excel файл з макросом (*.xlsm)|*.xlsm",
            FileName = defaultFileName
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        try
        {
            byte[] xlsxBytes;
            using (var ms = new MemoryStream())
            {
                workbook.SaveAs(ms);
                xlsxBytes = ms.ToArray();
            }

            byte[]? extractedVba = vbaSourcePath != null ? VbaEmbedder.TryExtractVbaProject(vbaSourcePath) : null;
            byte[] vbaBytes;
            string codeName;

            if (extractedVba != null)
            {
                vbaBytes = extractedVba;
                codeName = VbaEmbedder.TryExtractWorkbookCodeName(vbaSourcePath!)
                           ?? VbaEmbedder.GetFallbackEnglishCodeName();
            }
            else
            {
                vbaBytes = VbaEmbedder.GetDefaultVbaProject();
                codeName = VbaEmbedder.GetDefaultWorkbookCodeName();
            }

            byte[] xlsmBytes = VbaEmbedder.AddVbaProject(xlsxBytes, vbaBytes, codeName);
            File.WriteAllBytes(dlg.FileName, xlsmBytes);

            string msg = $"Збережено з макросом!\nОновлено клітинок: {result.UpdatedCells}\nДодано рядків: {result.AddedRows}";

            // ЗМІНЕНО: Тепер виводяться абсолютно всі записи без обмежень
            if (result.DeletedRows > 0)
            {
                msg += $"\nВидалено (скасовано) рядків: {result.DeletedRows}\n\nКого видалено:\n";
                msg += string.Join("\n", result.DeletedDetails);
            }

            MessageBox.Show(msg, "Готово", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                FriendlyError(ex) + "\n\nСпробуйте зберегти під іншою назвою або в іншу папку.",
                "Не вдалося зберегти", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
    private void ApplyScoresGrade9(string? ratingDialogTitle = null)
    {
        using var ratingDlg = new OpenFileDialog
        {
            Title = ratingDialogTitle ?? "Оберіть файл рейтингу 9 класу для оновлення оцінок",
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (ratingDlg.ShowDialog() != DialogResult.OK) return;

        using var scoresDlg = new OpenFileDialog
        {
            Title = "Оберіть файл відомості (Українська мова, Математика)",
            Filter = "Файли Word (*.doc;*.docx)|*.doc;*.docx"
        };
        if (scoresDlg.ShowDialog() != DialogResult.OK) return;

        RunScoresBackground(
            () => ScoresMerge.ApplyScoresGrade9(ratingDlg.FileName, scoresDlg.FileName),
            ratingDlg.FileName);
    }

    private void ApplyScoresGrade11(string? ratingDialogTitle = null)
    {
        using var ratingDlg = new OpenFileDialog
        {
            Title = ratingDialogTitle ?? "Оберіть файл рейтингу 11 класу для оновлення оцінок",
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (ratingDlg.ShowDialog() != DialogResult.OK) return;

        using var scoresDlg = new OpenFileDialog
        {
            Title = "Оберіть файл відомості (Українська мова, Математика, Історія Укр., 4-й предмет)",
            Filter = "Файли Word (*.doc;*.docx)|*.doc;*.docx"
        };
        if (scoresDlg.ShowDialog() != DialogResult.OK) return;

        RunScoresBackground(
            () => ScoresMerge.ApplyScoresGrade11(ratingDlg.FileName, scoresDlg.FileName),
            ratingDlg.FileName);
    }

    private void ApplyPointsGrade9() => ApplyAdditionalPoints(AdmissionGrade.Grade9);
    private void ApplyPointsGrade11() => ApplyAdditionalPoints(AdmissionGrade.Grade11);

    private void ApplyAdditionalPoints(AdmissionGrade grade)
    {
        using var ratingDlg = new OpenFileDialog
        {
            Title = grade == AdmissionGrade.Grade9
                ? "Оберіть файл рейтингу 9 класу для внесення додаткового балу"
                : "Оберіть файл рейтингу 11 класу для внесення додаткового балу",
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (ratingDlg.ShowDialog() != DialogResult.OK) return;

        using var pointsDlg = new OpenFileDialog
        {
            Title = "Оберіть файл з додатковим балом (ПК)",
            Filter = "Файли Word (*.doc;*.docx)|*.doc;*.docx"
        };
        if (pointsDlg.ShowDialog() != DialogResult.OK) return;

        RunScoresBackground(
            () => ScoresMerge.ApplyAdditionalPoints(ratingDlg.FileName, pointsDlg.FileName, grade),
            ratingDlg.FileName);
    }

    private void RunScoresBackground(
        Func<(XLWorkbook Workbook, ScoresResult Result)> work,
        string vbaSourcePath)
    {
        SetBusyState(true);

        Task.Run(work).ContinueWith(t =>
        {
            Invoke(() =>
            {
                SetBusyState(false);

                if (t.IsFaulted)
                {
                    var ex = t.Exception?.GetBaseException() ?? new Exception("Невідома помилка.");
                    MessageBox.Show(FriendlyError(ex),
                        "Помилка обробки — виправте файл і спробуйте ще раз",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var (workbook, result) = t.Result;

                string msg = $"Оновлено вступників: {result.UpdatedApplicants}\nОновлено клітинок: {result.UpdatedCells}";
                if (result.NotFoundInRating.Count > 0)
                {
                    msg += "\n\nЄ у відомості, але НЕ знайдено в рейтингу:\n" +
                           string.Join("\n", result.NotFoundInRating);
                }
                MessageBox.Show(msg, "Оброблено", MessageBoxButtons.OK, MessageBoxIcon.Information);

                SaveScoresWorkbook(workbook, vbaSourcePath);
            });
        });
    }

    private void SaveScoresWorkbook(XLWorkbook workbook, string vbaSourcePath)
    {
        using var dlg = new SaveFileDialog
        {
            Title = "Куди зберегти файл рейтингу з оновленими оцінками",
            Filter = "Excel файл з макросом (*.xlsm)|*.xlsm",
            FileName = "рейтинг_з_оцінками.xlsm"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        try
        {
            byte[] xlsxBytes;
            using (var ms = new MemoryStream())
            {
                workbook.SaveAs(ms);
                xlsxBytes = ms.ToArray();
            }

            byte[]? extractedVba = VbaEmbedder.TryExtractVbaProject(vbaSourcePath);
            byte[] vbaBytes;
            string codeName;

            if (extractedVba != null)
            {
                vbaBytes = extractedVba;
                codeName = VbaEmbedder.TryExtractWorkbookCodeName(vbaSourcePath)
                           ?? VbaEmbedder.GetFallbackEnglishCodeName();
            }
            else
            {
                vbaBytes = VbaEmbedder.GetDefaultVbaProject();
                codeName = VbaEmbedder.GetDefaultWorkbookCodeName();
            }

            byte[] xlsmBytes = VbaEmbedder.AddVbaProject(xlsxBytes, vbaBytes, codeName);
            File.WriteAllBytes(dlg.FileName, xlsmBytes);

            MessageBox.Show("Збережено з макросом!", "Готово",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                FriendlyError(ex) + "\n\nСпробуйте зберегти під іншою назвою або в іншу папку.",
                "Не вдалося зберегти", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void BuildScoreSummary(AdmissionGrade grade, string defaultFileName)
    {
        using var ratingDlg = new OpenFileDialog
        {
            Title = grade == AdmissionGrade.Grade9
                ? "Оберіть файл рейтингу 9 класу"
                : "Оберіть файл рейтингу 11 класу",
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (ratingDlg.ShowDialog() != DialogResult.OK) return;

        string ratingPath = ratingDlg.FileName;

        SetBusyState(true);

        Task.Run(() => ScoreSummary.BuildScoreSummary(ratingPath, grade)).ContinueWith(t =>
        {
            Invoke(() =>
            {
                SetBusyState(false);

                if (t.IsFaulted)
                {
                    var ex = t.Exception?.GetBaseException() ?? new Exception("Невідома помилка.");
                    MessageBox.Show(FriendlyError(ex),
                        "Помилка обробки — виправте файл і спробуйте ще раз",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var (workbook, result) = t.Result;

                using var saveDlg = new SaveFileDialog
                {
                    Title = "Куди зберегти зведену відомість оцінок",
                    Filter = "Excel файл (*.xlsx)|*.xlsx",
                    FileName = defaultFileName
                };
                if (saveDlg.ShowDialog() != DialogResult.OK) return;

                try
                {
                    workbook.SaveAs(saveDlg.FileName);
                    MessageBox.Show(
                        $"Готово!\nАркушів оброблено: {result.SheetsScanned}\nУнікальних вступників: {result.UniqueApplicants}",
                        "Готово", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        FriendlyError(ex) + "\n\nСпробуйте зберегти під іншою назвою або в іншу папку.",
                        "Не вдалося зберегти", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            });
        });
    }

    private void SetBusyState(bool busy)
    {
        menuStrip1.Enabled = !busy;
        Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
    }

    private static string FriendlyError(Exception ex)
    {
        return ex switch
        {
            InvalidOperationException => ex.Message,
            FileNotFoundException => "Файл не знайдено. Можливо, його перемістили або видалили.",
            IOException => "Не вдалося відкрити або зберегти файл.\nПеревірте, що він не відкритий зараз в Excel іншою програмою, " +
                           "і що у вас є права на запис у цю папку.",
            UnauthorizedAccessException => "Немає прав доступу до файлу або папки. Спробуйте інше розташування.",
            FormatException => "Файл пошкоджений або має неочікуваний формат. Перевірте, що це коректний .xlsx/.xlsm файл.",
            _ => "Сталася помилка: " + ex.Message
        };
    }
}