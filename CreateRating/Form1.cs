using ClosedXML.Excel;

namespace CreateRating;

public partial class Form1 : Form
{
    private string? _sourcePath;
    private string? _targetPath;
    private XLWorkbook? _resultWorkbook;
    private MergeResult? _mergeResult;

    // --- стан для блоку "перенесення оцінок з відомості" ---
    private string? _ratingForScoresPath;
    private string? _scoresPath;
    private XLWorkbook? _scoresResultWorkbook;
    private ScoresResult? _scoresResult;

    public Form1()
    {
        InitializeComponent();

        // Підписуємо всі події вручну — надійніше, ніж покладатися на дизайнер.

        btnProcess.Click += btnProcess_Click;

        btnLoadRatingForScores.Click += btnLoadRatingForScores_Click;
        btnLoadScores.Click += btnLoadScores_Click;
        btnSaveScores.Click += btnSaveScores_Click;

        btnProcess.Enabled = false;
        lblReady.Visible = false;
        btnSave.Visible = false;

        lblScoresReady.Visible = false;
        btnSaveScores.Visible = false;
    }

    private void btnLoadExport_Click(object? sender, EventArgs e)
    {
        using var dlg = new OpenFileDialog
        {
            Title = "Оберіть файл експорту заяв",
            Filter = "Excel файли (*.xlsx)|*.xlsx"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        _sourcePath = dlg.FileName;
        lblExportFile.Text = Path.GetFileName(_sourcePath);
        btnProcess.Enabled = true;

        _resultWorkbook = null;
        _mergeResult = null;
        lblReady.Visible = false;
        btnSave.Visible = false;
    }

    private void btnLoadTarget_Click(object? sender, EventArgs e)
    {
        using var dlg = new OpenFileDialog
        {
            Title = "Оберіть файл рейтингу для оновлення (необов'язково)",
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        _targetPath = dlg.FileName;
        lblTargetFile.Text = Path.GetFileName(_targetPath);

        _resultWorkbook = null;
        _mergeResult = null;
        lblReady.Visible = false;
        btnSave.Visible = false;
    }

    private void btnProcess_Click(object? sender, EventArgs e)
    {
        if (_sourcePath == null)
        {
            MessageBox.Show("Спочатку оберіть файл експорту.", "Файл не обрано",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        SetBusyState(true);

        string src = _sourcePath;
        string? tgt = _targetPath;

        Task.Run(() => tgt == null
                ? MergeLogic.BuildRatingWorkbook(src)
                : MergeLogic.Merge(src, tgt))
            .ContinueWith(t =>
            {
                Invoke(() =>
                {
                    SetBusyState(false);

                    if (t.IsFaulted)
                    {
                        var ex = t.Exception?.GetBaseException() ?? new Exception("Невідома помилка.");
                        MessageBox.Show(
                            FriendlyError(ex),
                            "Помилка обробки — виправте файл і спробуйте ще раз",
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    (_resultWorkbook, _mergeResult) = t.Result;
                    lblReady.Visible = true;
                    btnSave.Visible = true;

                    if (_mergeResult!.UnmappedNames.Count > 0)
                    {
                        MessageBox.Show(
                            "Оброблено успішно, але деякі назви КП не вдалось зіставити з кодом:\n\n" +
                            string.Join("\n", _mergeResult.UnmappedNames),
                            "Увага", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                });
            });
    }

    private void btnSave_Click(object? sender, EventArgs e)
    {
        if (_resultWorkbook == null) return;

        using var dlg = new SaveFileDialog
        {
            Title = "Куди зберегти файл рейтингу",
            Filter = "Excel файл з макросом (*.xlsm)|*.xlsm",
            FileName = _targetPath == null ? "рейтинг.xlsm" : "рейтинг_оновлено.xlsm"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        try
        {
            // 1. Зберігаємо книгу (дані) у пам'ять як звичайний xlsx.
            byte[] xlsxBytes;
            using (var ms = new MemoryStream())
            {
                _resultWorkbook.SaveAs(ms);
                xlsxBytes = ms.ToArray();
            }

            // 2. Визначаємо ПАРУ "макрос + codeName", яка має бути узгодженою:
            //    - якщо оновлювали наявний xlsm — беремо і макрос, і codeName з нього самого
            //      (з англійським "ThisWorkbook" як проміжною здогадкою, якщо codeName не зчитався);
            //    - інакше (створення нового файлу) — беремо вбудовану пару за замовчуванням,
            //      яка завжди узгоджена між собою.
            byte[] vbaBytes;
            string codeName;

            byte[]? extractedVba = _targetPath != null ? VbaEmbedder.TryExtractVbaProject(_targetPath) : null;
            if (extractedVba != null)
            {
                vbaBytes = extractedVba;
                codeName = VbaEmbedder.TryExtractWorkbookCodeName(_targetPath!)
                           ?? VbaEmbedder.GetFallbackEnglishCodeName();
            }
            else
            {
                vbaBytes = VbaEmbedder.GetDefaultVbaProject();
                codeName = VbaEmbedder.GetDefaultWorkbookCodeName();
            }

            // 3. Дописуємо макрос і виправляємо codeName книги — результат є повноцінним
            //    робочим xlsm.
            byte[] xlsmBytes = VbaEmbedder.AddVbaProject(xlsxBytes, vbaBytes, codeName);

            File.WriteAllBytes(dlg.FileName, xlsmBytes);

            MessageBox.Show(
                $"Збережено з макросом!\nОновлено клітинок: {_mergeResult?.UpdatedCells}\nДодано рядків: {_mergeResult?.AddedRows}",
                "Готово", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                FriendlyError(ex) + "\n\nСпробуйте зберегти під іншою назвою або в іншу папку.",
                "Не вдалося зберегти", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>Вмикає/вимикає елементи керування на час обробки.</summary>
    private void SetBusyState(bool busy)
    {
        btnLoadExport.Enabled = !busy;
        btnLoadTarget.Enabled = !busy;
        btnProcess.Enabled = !busy && _sourcePath != null;
        Cursor = busy ? Cursors.WaitCursor : Cursors.Default;

        if (busy)
        {
            lblReady.Visible = false;
            btnSave.Visible = false;
        }
    }

    /// <summary>Перетворює технічний виняток на зрозуміле повідомлення українською.</summary>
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

    // ================= Блок: перенесення оцінок з відомості =================

    private void btnLoadRatingForScores_Click(object? sender, EventArgs e)
    {
        using var dlg = new OpenFileDialog
        {
            Title = "Оберіть файл рейтингу для оновлення оцінок",
            Filter = "Excel файли (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        _ratingForScoresPath = dlg.FileName;
        lblRatingForScoresFile.Text = Path.GetFileName(_ratingForScoresPath);
        TryStartScoresProcessing();
    }

    private void btnLoadScores_Click(object? sender, EventArgs e)
    {
        using var dlg = new OpenFileDialog
        {
            Title = "Оберіть файл відомості (результати співбесід)",
            Filter = "Файли Word (*.doc;*.docx)|*.doc;*.docx"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        _scoresPath = dlg.FileName;
        lblScoresFile.Text = Path.GetFileName(_scoresPath);
        TryStartScoresProcessing();
    }

    private void TryStartScoresProcessing()
    {
        if (_ratingForScoresPath == null || _scoresPath == null) return;

        lblScoresReady.Visible = false;
        btnSaveScores.Visible = false;
        btnLoadRatingForScores.Enabled = false;
        btnLoadScores.Enabled = false;
        Cursor = Cursors.WaitCursor;

        string ratingPath = _ratingForScoresPath;
        string scoresPath = _scoresPath;

        Task.Run(() => ScoresMerge.ApplyScores(ratingPath, scoresPath)).ContinueWith(t =>
        {
            Invoke(() =>
            {
                Cursor = Cursors.Default;
                btnLoadRatingForScores.Enabled = true;
                btnLoadScores.Enabled = true;

                if (t.IsFaulted)
                {
                    var ex = t.Exception?.GetBaseException() ?? new Exception("Невідома помилка.");
                    MessageBox.Show(FriendlyError(ex),
                        "Помилка обробки — виправте файл і спробуйте ще раз",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                (_scoresResultWorkbook, _scoresResult) = t.Result;
                lblScoresReady.Visible = true;
                btnSaveScores.Visible = true;

                string msg = $"Оновлено вступників: {_scoresResult!.UpdatedApplicants}\nОновлено клітинок: {_scoresResult.UpdatedCells}";
                if (_scoresResult.NotFoundInRating.Count > 0)
                {
                    msg += "\n\nЄ у відомості, але НЕ знайдено в рейтингу:\n" +
                           string.Join("\n", _scoresResult.NotFoundInRating);
                }
                MessageBox.Show(msg, "Оброблено", MessageBoxButtons.OK, MessageBoxIcon.Information);
            });
        });
    }

    private void btnSaveScores_Click(object? sender, EventArgs e)
    {
        if (_scoresResultWorkbook == null) return;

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
                _scoresResultWorkbook.SaveAs(ms);
                xlsxBytes = ms.ToArray();
            }

            byte[]? extractedVba = VbaEmbedder.TryExtractVbaProject(_ratingForScoresPath!);
            byte[] vbaBytes;
            string codeName;

            if (extractedVba != null)
            {
                vbaBytes = extractedVba;
                codeName = VbaEmbedder.TryExtractWorkbookCodeName(_ratingForScoresPath!)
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
}