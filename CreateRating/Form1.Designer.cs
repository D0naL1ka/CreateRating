namespace CreateRating
{
    partial class Form1
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        private void InitializeComponent()
        {
            menuStrip1 = new MenuStrip();
            menuRating = new ToolStripMenuItem();
            menuBuild9 = new ToolStripMenuItem();
            menuBuild11 = new ToolStripMenuItem();
            menuRatingSeparator = new ToolStripSeparator();
            menuUpdate9 = new ToolStripMenuItem();
            menuUpdate11 = new ToolStripMenuItem();
            menuScoresRoot = new ToolStripMenuItem();
            menuScores9 = new ToolStripMenuItem();
            menuScores11 = new ToolStripMenuItem();
            menuPointsRoot = new ToolStripMenuItem();
            menuPoints9 = new ToolStripMenuItem();
            menuPoints11 = new ToolStripMenuItem();
            menuStrip1.SuspendLayout();
            SuspendLayout();
            // 
            // menuStrip1
            // 
            menuStrip1.Font = new Font("Times New Roman", 12F);
            menuStrip1.ImageScalingSize = new Size(20, 20);
            menuStrip1.Items.AddRange(new ToolStripItem[] { menuRating, menuScoresRoot, menuPointsRoot });
            menuStrip1.Location = new Point(0, 0);
            menuStrip1.Name = "menuStrip1";
            menuStrip1.Size = new Size(600, 30);
            menuStrip1.TabIndex = 0;
            menuStrip1.Text = "menuStrip1";
            // 
            // menuRating
            // 
            menuRating.DropDownItems.AddRange(new ToolStripItem[] { menuBuild9, menuBuild11, menuRatingSeparator, menuUpdate9, menuUpdate11 });
            menuRating.Name = "menuRating";
            menuRating.Size = new Size(94, 26);
            menuRating.Text = "Рейтинг";
            // 
            // menuBuild9
            // 
            menuBuild9.Name = "menuBuild9";
            menuBuild9.Size = new Size(342, 26);
            menuBuild9.Text = "Створити рейтинг — 9 клас";
            // 
            // menuBuild11
            // 
            menuBuild11.Name = "menuBuild11";
            menuBuild11.Size = new Size(342, 26);
            menuBuild11.Text = "Створити рейтинг — 11 клас";
            // 
            // menuRatingSeparator
            // 
            menuRatingSeparator.Name = "menuRatingSeparator";
            menuRatingSeparator.Size = new Size(339, 6);
            // 
            // menuUpdate9
            // 
            menuUpdate9.Name = "menuUpdate9";
            menuUpdate9.Size = new Size(342, 26);
            menuUpdate9.Text = "Оновити рейтинг — 9 клас";
            // 
            // menuUpdate11
            // 
            menuUpdate11.Name = "menuUpdate11";
            menuUpdate11.Size = new Size(342, 26);
            menuUpdate11.Text = "Оновити рейтинг — 11 клас";
            // 
            // menuScoresRoot
            // 
            menuScoresRoot.DropDownItems.AddRange(new ToolStripItem[] { menuScores9, menuScores11 });
            menuScoresRoot.Name = "menuScoresRoot";
            menuScoresRoot.Size = new Size(87, 26);
            menuScoresRoot.Text = "Оцінки";
            // 
            // menuScores9
            // 
            menuScores9.Name = "menuScores9";
            menuScores9.Size = new Size(312, 26);
            menuScores9.Text = "Внести оцінки — 9 клас";
            // 
            // menuScores11
            // 
            menuScores11.Name = "menuScores11";
            menuScores11.Size = new Size(312, 26);
            menuScores11.Text = "Внести оцінки — 11 клас";
            // 
            // menuPointsRoot
            // 
            menuPointsRoot.DropDownItems.AddRange(new ToolStripItem[] { menuPoints9, menuPoints11 });
            menuPointsRoot.Name = "menuPointsRoot";
            menuPointsRoot.Size = new Size(133, 26);
            menuPointsRoot.Text = "Додатковий бал";
            // 
            // menuPoints9
            // 
            menuPoints9.Name = "menuPoints9";
            menuPoints9.Size = new Size(342, 26);
            menuPoints9.Text = "Внести додатковий бал — 9 клас";
            // 
            // menuPoints11
            // 
            menuPoints11.Name = "menuPoints11";
            menuPoints11.Size = new Size(342, 26);
            menuPoints11.Text = "Внести додатковий бал — 11 клас";
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(600, 200);
            Controls.Add(menuStrip1);
            MainMenuStrip = menuStrip1;
            Name = "Form1";
            Text = "Сформувати рейтинг";
            menuStrip1.ResumeLayout(false);
            menuStrip1.PerformLayout();
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private MenuStrip menuStrip1;

        private ToolStripMenuItem menuRating;
        private ToolStripMenuItem menuBuild9;
        private ToolStripMenuItem menuBuild11;
        private ToolStripSeparator menuRatingSeparator;
        private ToolStripMenuItem menuUpdate9;
        private ToolStripMenuItem menuUpdate11;

        private ToolStripMenuItem menuScoresRoot;
        private ToolStripMenuItem menuScores9;
        private ToolStripMenuItem menuScores11;

        private ToolStripMenuItem menuPointsRoot;
        private ToolStripMenuItem menuPoints9;
        private ToolStripMenuItem menuPoints11;
    }
}