namespace CreateRating
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            lblExportFile = new Label();
            lblTargetFile = new Label();
            lblReady = new Label();
            btnLoadExport = new Button();
            btnLoadTarget = new Button();
            btnSave = new Button();
            btnProcess = new Button();
            btnLoadRatingForScores = new Button();
            btnSaveScores = new Button();
            lblRatingForScoresFile = new Label();
            lblScoresFile = new Label();
            btnLoadScores = new Button();
            lblScoresReady = new Label();
            groupBox1 = new GroupBox();
            groupBox2 = new GroupBox();
            groupBox1.SuspendLayout();
            groupBox2.SuspendLayout();
            SuspendLayout();
            // 
            // lblExportFile
            // 
            lblExportFile.Font = new Font("Times New Roman", 12F, FontStyle.Bold, GraphicsUnit.Point, 204);
            lblExportFile.ImageAlign = ContentAlignment.TopLeft;
            lblExportFile.Location = new Point(33, 46);
            lblExportFile.Name = "lblExportFile";
            lblExportFile.Size = new Size(282, 71);
            lblExportFile.TabIndex = 0;
            lblExportFile.Text = "Оберіть файл експортованих заяв від адміністратора ЄДБО (обов'язково)";
            lblExportFile.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // lblTargetFile
            // 
            lblTargetFile.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            lblTargetFile.Location = new Point(33, 199);
            lblTargetFile.Name = "lblTargetFile";
            lblTargetFile.Size = new Size(282, 52);
            lblTargetFile.TabIndex = 1;
            lblTargetFile.Text = "Оберіть файл рейтингу для оновлення (необов'язково)";
            lblTargetFile.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // lblReady
            // 
            lblReady.AutoSize = true;
            lblReady.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            lblReady.Location = new Point(101, 393);
            lblReady.Name = "lblReady";
            lblReady.Size = new Size(138, 23);
            lblReady.TabIndex = 2;
            lblReady.Text = "Файл готовий";
            lblReady.Visible = false;
            // 
            // btnLoadExport
            // 
            btnLoadExport.BackColor = SystemColors.HotTrack;
            btnLoadExport.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnLoadExport.ForeColor = SystemColors.Control;
            btnLoadExport.Location = new Point(49, 133);
            btnLoadExport.Name = "btnLoadExport";
            btnLoadExport.Size = new Size(245, 45);
            btnLoadExport.TabIndex = 3;
            btnLoadExport.Text = "Завантажити";
            btnLoadExport.UseVisualStyleBackColor = false;
            btnLoadExport.Click += btnLoadExport_Click;
            // 
            // btnLoadTarget
            // 
            btnLoadTarget.BackColor = SystemColors.HotTrack;
            btnLoadTarget.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnLoadTarget.ForeColor = SystemColors.Control;
            btnLoadTarget.Location = new Point(49, 254);
            btnLoadTarget.Name = "btnLoadTarget";
            btnLoadTarget.Size = new Size(245, 45);
            btnLoadTarget.TabIndex = 4;
            btnLoadTarget.Text = "Завантажити";
            btnLoadTarget.UseVisualStyleBackColor = false;
            btnLoadTarget.Click += btnLoadTarget_Click;
            // 
            // btnSave
            // 
            btnSave.BackColor = Color.ForestGreen;
            btnSave.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnSave.ForeColor = SystemColors.Control;
            btnSave.Location = new Point(49, 419);
            btnSave.Name = "btnSave";
            btnSave.Size = new Size(245, 45);
            btnSave.TabIndex = 5;
            btnSave.Text = "Зберегти";
            btnSave.UseVisualStyleBackColor = false;
            btnSave.Visible = false;
            btnSave.Click += btnSave_Click;
            // 
            // btnProcess
            // 
            btnProcess.BackColor = Color.ForestGreen;
            btnProcess.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnProcess.ForeColor = SystemColors.Control;
            btnProcess.Location = new Point(49, 325);
            btnProcess.Name = "btnProcess";
            btnProcess.Size = new Size(245, 45);
            btnProcess.TabIndex = 7;
            btnProcess.Text = "Обробити";
            btnProcess.UseVisualStyleBackColor = false;
            // 
            // btnLoadRatingForScores
            // 
            btnLoadRatingForScores.BackColor = SystemColors.HotTrack;
            btnLoadRatingForScores.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnLoadRatingForScores.ForeColor = SystemColors.Control;
            btnLoadRatingForScores.Location = new Point(65, 130);
            btnLoadRatingForScores.Name = "btnLoadRatingForScores";
            btnLoadRatingForScores.Size = new Size(245, 45);
            btnLoadRatingForScores.TabIndex = 8;
            btnLoadRatingForScores.Text = "Завантажити";
            btnLoadRatingForScores.UseVisualStyleBackColor = false;
            // 
            // btnSaveScores
            // 
            btnSaveScores.BackColor = Color.ForestGreen;
            btnSaveScores.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnSaveScores.ForeColor = SystemColors.Control;
            btnSaveScores.Location = new Point(65, 416);
            btnSaveScores.Name = "btnSaveScores";
            btnSaveScores.Size = new Size(245, 45);
            btnSaveScores.TabIndex = 9;
            btnSaveScores.Text = "Зберегти";
            btnSaveScores.UseVisualStyleBackColor = false;
            // 
            // lblRatingForScoresFile
            // 
            lblRatingForScoresFile.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            lblRatingForScoresFile.Location = new Point(65, 62);
            lblRatingForScoresFile.Name = "lblRatingForScoresFile";
            lblRatingForScoresFile.Size = new Size(245, 52);
            lblRatingForScoresFile.TabIndex = 10;
            lblRatingForScoresFile.Text = "Оберіть файл рейтингу для оновлення оцінок";
            lblRatingForScoresFile.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // lblScoresFile
            // 
            lblScoresFile.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            lblScoresFile.Location = new Point(65, 196);
            lblScoresFile.Name = "lblScoresFile";
            lblScoresFile.Size = new Size(245, 52);
            lblScoresFile.TabIndex = 11;
            lblScoresFile.Text = "Оберіть файл відомості (результати співбесід)";
            lblScoresFile.TextAlign = ContentAlignment.MiddleCenter;
            // 
            // btnLoadScores
            // 
            btnLoadScores.BackColor = SystemColors.HotTrack;
            btnLoadScores.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            btnLoadScores.ForeColor = SystemColors.Control;
            btnLoadScores.Location = new Point(65, 251);
            btnLoadScores.Name = "btnLoadScores";
            btnLoadScores.Size = new Size(245, 45);
            btnLoadScores.TabIndex = 12;
            btnLoadScores.Text = "Завантажити";
            btnLoadScores.UseVisualStyleBackColor = false;
            // 
            // lblScoresReady
            // 
            lblScoresReady.AutoSize = true;
            lblScoresReady.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            lblScoresReady.Location = new Point(94, 390);
            lblScoresReady.Name = "lblScoresReady";
            lblScoresReady.Size = new Size(189, 23);
            lblScoresReady.TabIndex = 13;
            lblScoresReady.Text = "Оцінки перенесено";
            lblScoresReady.Visible = false;
            // 
            // groupBox1
            // 
            groupBox1.Controls.Add(btnProcess);
            groupBox1.Controls.Add(btnSave);
            groupBox1.Controls.Add(btnLoadTarget);
            groupBox1.Controls.Add(btnLoadExport);
            groupBox1.Controls.Add(lblReady);
            groupBox1.Controls.Add(lblTargetFile);
            groupBox1.Controls.Add(lblExportFile);
            groupBox1.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            groupBox1.ForeColor = SystemColors.ControlText;
            groupBox1.Location = new Point(12, 32);
            groupBox1.Name = "groupBox1";
            groupBox1.Size = new Size(389, 494);
            groupBox1.TabIndex = 14;
            groupBox1.TabStop = false;
            groupBox1.Text = "Для формування і оновлення рейтингу";
            // 
            // groupBox2
            // 
            groupBox2.Controls.Add(lblScoresReady);
            groupBox2.Controls.Add(btnLoadScores);
            groupBox2.Controls.Add(lblScoresFile);
            groupBox2.Controls.Add(lblRatingForScoresFile);
            groupBox2.Controls.Add(btnSaveScores);
            groupBox2.Controls.Add(btnLoadRatingForScores);
            groupBox2.Font = new Font("Times New Roman", 12F, FontStyle.Bold);
            groupBox2.Location = new Point(507, 32);
            groupBox2.Name = "groupBox2";
            groupBox2.Size = new Size(385, 494);
            groupBox2.TabIndex = 15;
            groupBox2.TabStop = false;
            groupBox2.Text = "Для додавання і оновлення оцінок";
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(966, 565);
            Controls.Add(groupBox2);
            Controls.Add(groupBox1);
            Name = "Form1";
            Text = "Сформувати рейтинг";
            groupBox1.ResumeLayout(false);
            groupBox1.PerformLayout();
            groupBox2.ResumeLayout(false);
            groupBox2.PerformLayout();
            ResumeLayout(false);
        }

        #endregion

        private Label lblExportFile;
        private Label lblTargetFile;
        private Label lblReady;
        private Button btnLoadExport;
        private Button btnLoadTarget;
        private Button btnSave;
        private Button btnProcess;
        private Button btnLoadRatingForScores;
        private Button btnSaveScores;
        private Label lblRatingForScoresFile;
        private Label lblScoresFile;
        private Button btnLoadScores;
        private Label lblScoresReady;
        private GroupBox groupBox1;
        private GroupBox groupBox2;
    }
}
