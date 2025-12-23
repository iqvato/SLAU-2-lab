namespace SLAESolver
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

        #region Код, автоматически созданный конструктором форм

        private void InitializeComponent()
        {
            this.menuStrip1 = new System.Windows.Forms.MenuStrip();
            this.файлToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiLoadExcel = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiLoadGoogle = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiExportExcel = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiExportGoogle = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiSettings = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiExit = new System.Windows.Forms.ToolStripMenuItem();
            this.данныеToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiGenerateRandom = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiClear = new System.Windows.Forms.ToolStripMenuItem();
            this.расчетToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiGauss = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiJordanGauss = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiCramer = new System.Windows.Forms.ToolStripMenuItem();
            this.tsmiCompareMethods = new System.Windows.Forms.ToolStripMenuItem();
            this.dgvMatrix = new System.Windows.Forms.DataGridView();
            this.dgvResult = new System.Windows.Forms.DataGridView();
            this.statusStrip1 = new System.Windows.Forms.StatusStrip();
            this.toolStripStatusLabel1 = new System.Windows.Forms.ToolStripStatusLabel();
            this.nudSize = new System.Windows.Forms.NumericUpDown();
            this.label1 = new System.Windows.Forms.Label();
            this.menuStrip1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvMatrix)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dgvResult)).BeginInit();
            this.statusStrip1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.nudSize)).BeginInit();
            this.SuspendLayout();
            // 
            // menuStrip1
            // 
            this.menuStrip1.BackColor = System.Drawing.Color.Cornsilk;
            this.menuStrip1.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.menuStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.файлToolStripMenuItem,
            this.данныеToolStripMenuItem,
            this.расчетToolStripMenuItem});
            this.menuStrip1.Location = new System.Drawing.Point(0, 0);
            this.menuStrip1.Name = "menuStrip1";
            this.menuStrip1.Size = new System.Drawing.Size(1045, 28);
            this.menuStrip1.TabIndex = 0;
            this.menuStrip1.Text = "menuStrip1";
            // 
            // файлToolStripMenuItem
            // 
            this.файлToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.tsmiLoadExcel,
            this.tsmiLoadGoogle,
            this.tsmiExportExcel,
            this.tsmiExportGoogle,
            this.tsmiSettings,
            this.tsmiExit});
            this.файлToolStripMenuItem.ForeColor = System.Drawing.Color.Coral;
            this.файлToolStripMenuItem.Name = "файлToolStripMenuItem";
            this.файлToolStripMenuItem.Size = new System.Drawing.Size(59, 24);
            this.файлToolStripMenuItem.Text = "Файл";
            // 
            // tsmiLoadExcel
            // 
            this.tsmiLoadExcel.Name = "tsmiLoadExcel";
            this.tsmiLoadExcel.Size = new System.Drawing.Size(288, 26);
            this.tsmiLoadExcel.Text = "Загрузить из Excel";
            // 
            // tsmiLoadGoogle
            // 
            this.tsmiLoadGoogle.Name = "tsmiLoadGoogle";
            this.tsmiLoadGoogle.Size = new System.Drawing.Size(288, 26);
            this.tsmiLoadGoogle.Text = "Загрузить из Google Таблиц";
            // 
            // tsmiExportExcel
            // 
            this.tsmiExportExcel.Name = "tsmiExportExcel";
            this.tsmiExportExcel.Size = new System.Drawing.Size(288, 26);
            this.tsmiExportExcel.Text = "Экспорт в Excel";
            // 
            // tsmiExportGoogle
            // 
            this.tsmiExportGoogle.Name = "tsmiExportGoogle";
            this.tsmiExportGoogle.Size = new System.Drawing.Size(288, 26);
            this.tsmiExportGoogle.Text = "Экспорт в Google Таблицы";
            // 
            // tsmiSettings
            // 
            this.tsmiSettings.Name = "tsmiSettings";
            this.tsmiSettings.Size = new System.Drawing.Size(288, 26);
            this.tsmiSettings.Text = "Настройки API";
            // 
            // tsmiExit
            // 
            this.tsmiExit.Name = "tsmiExit";
            this.tsmiExit.Size = new System.Drawing.Size(288, 26);
            this.tsmiExit.Text = "Выход";
            // 
            // данныеToolStripMenuItem
            // 
            this.данныеToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.tsmiGenerateRandom,
            this.tsmiClear});
            this.данныеToolStripMenuItem.ForeColor = System.Drawing.Color.Coral;
            this.данныеToolStripMenuItem.Name = "данныеToolStripMenuItem";
            this.данныеToolStripMenuItem.Size = new System.Drawing.Size(78, 24);
            this.данныеToolStripMenuItem.Text = "Данные";
            // 
            // tsmiGenerateRandom
            // 
            this.tsmiGenerateRandom.Name = "tsmiGenerateRandom";
            this.tsmiGenerateRandom.Size = new System.Drawing.Size(277, 26);
            this.tsmiGenerateRandom.Text = "Сгенерировать случайные";
            // 
            // tsmiClear
            // 
            this.tsmiClear.Name = "tsmiClear";
            this.tsmiClear.Size = new System.Drawing.Size(277, 26);
            this.tsmiClear.Text = "Очистить";
            // 
            // расчетToolStripMenuItem
            // 
            this.расчетToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.tsmiGauss,
            this.tsmiJordanGauss,
            this.tsmiCramer});
            this.расчетToolStripMenuItem.ForeColor = System.Drawing.Color.Coral;
            this.расчетToolStripMenuItem.Name = "расчетToolStripMenuItem";
            this.расчетToolStripMenuItem.Size = new System.Drawing.Size(68, 24);
            this.расчетToolStripMenuItem.Text = "Расчет";
            // 
            // tsmiGauss
            // 
            this.tsmiGauss.Name = "tsmiGauss";
            this.tsmiGauss.Size = new System.Drawing.Size(254, 26);
            this.tsmiGauss.Text = "Метод Гаусса";
            // 
            // tsmiJordanGauss
            // 
            this.tsmiJordanGauss.Name = "tsmiJordanGauss";
            this.tsmiJordanGauss.Size = new System.Drawing.Size(254, 26);
            this.tsmiJordanGauss.Text = "Метод Жордана-Гаусса";
            // 
            // tsmiCramer
            // 
            this.tsmiCramer.Name = "tsmiCramer";
            this.tsmiCramer.Size = new System.Drawing.Size(254, 26);
            this.tsmiCramer.Text = "Метод Крамера";
            // 
            // tsmiCompareMethods
            // 
            this.tsmiCompareMethods.Name = "tsmiCompareMethods";
            this.tsmiCompareMethods.Size = new System.Drawing.Size(32, 19);
            // 
            // dgvMatrix
            // 
            this.dgvMatrix.AllowUserToAddRows = false;
            this.dgvMatrix.AllowUserToDeleteRows = false;
            this.dgvMatrix.BackgroundColor = System.Drawing.Color.OldLace;
            this.dgvMatrix.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvMatrix.Location = new System.Drawing.Point(16, 74);
            this.dgvMatrix.Margin = new System.Windows.Forms.Padding(4);
            this.dgvMatrix.Name = "dgvMatrix";
            this.dgvMatrix.RowHeadersWidth = 51;
            this.dgvMatrix.Size = new System.Drawing.Size(800, 492);
            this.dgvMatrix.TabIndex = 1;
            // 
            // dgvResult
            // 
            this.dgvResult.AllowUserToAddRows = false;
            this.dgvResult.AllowUserToDeleteRows = false;
            this.dgvResult.BackgroundColor = System.Drawing.Color.OldLace;
            this.dgvResult.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvResult.Location = new System.Drawing.Point(827, 74);
            this.dgvResult.Margin = new System.Windows.Forms.Padding(4);
            this.dgvResult.Name = "dgvResult";
            this.dgvResult.ReadOnly = true;
            this.dgvResult.RowHeadersWidth = 51;
            this.dgvResult.Size = new System.Drawing.Size(200, 492);
            this.dgvResult.TabIndex = 2;
            // 
            // statusStrip1
            // 
            this.statusStrip1.BackColor = System.Drawing.Color.Cornsilk;
            this.statusStrip1.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.statusStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.toolStripStatusLabel1});
            this.statusStrip1.Location = new System.Drawing.Point(0, 603);
            this.statusStrip1.Name = "statusStrip1";
            this.statusStrip1.Padding = new System.Windows.Forms.Padding(1, 0, 19, 0);
            this.statusStrip1.Size = new System.Drawing.Size(1045, 26);
            this.statusStrip1.TabIndex = 3;
            this.statusStrip1.Text = "statusStrip1";
            // 
            // toolStripStatusLabel1
            // 
            this.toolStripStatusLabel1.Name = "toolStripStatusLabel1";
            this.toolStripStatusLabel1.Size = new System.Drawing.Size(57, 20);
            this.toolStripStatusLabel1.Text = "Готово";
            // 
            // nudSize
            // 
            this.nudSize.ForeColor = System.Drawing.Color.Coral;
            this.nudSize.Location = new System.Drawing.Point(569, 42);
            this.nudSize.Margin = new System.Windows.Forms.Padding(4);
            this.nudSize.Maximum = new decimal(new int[] {
            50,
            0,
            0,
            0});
            this.nudSize.Minimum = new decimal(new int[] {
            2,
            0,
            0,
            0});
            this.nudSize.Name = "nudSize";
            this.nudSize.Size = new System.Drawing.Size(80, 22);
            this.nudSize.TabIndex = 4;
            this.nudSize.Value = new decimal(new int[] {
            3,
            0,
            0,
            0});
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Coral;
            this.label1.Location = new System.Drawing.Point(419, 44);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(133, 16);
            this.label1.TabIndex = 5;
            this.label1.Text = "Размер матрицы N:";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.Cornsilk;
            this.ClientSize = new System.Drawing.Size(1045, 629);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.nudSize);
            this.Controls.Add(this.statusStrip1);
            this.Controls.Add(this.dgvResult);
            this.Controls.Add(this.dgvMatrix);
            this.Controls.Add(this.menuStrip1);
            this.MainMenuStrip = this.menuStrip1;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.Name = "Form1";
            this.Text = "Методы решения СЛАУ";
            this.menuStrip1.ResumeLayout(false);
            this.menuStrip1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvMatrix)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dgvResult)).EndInit();
            this.statusStrip1.ResumeLayout(false);
            this.statusStrip1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.nudSize)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }
        #endregion

        private System.Windows.Forms.MenuStrip menuStrip1;
        private System.Windows.Forms.ToolStripMenuItem файлToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem tsmiLoadExcel;
        private System.Windows.Forms.ToolStripMenuItem tsmiLoadGoogle;
        private System.Windows.Forms.ToolStripMenuItem tsmiExportExcel;
        private System.Windows.Forms.ToolStripMenuItem tsmiExportGoogle;
        private System.Windows.Forms.ToolStripMenuItem tsmiSettings;
        private System.Windows.Forms.ToolStripMenuItem tsmiExit;
        private System.Windows.Forms.ToolStripMenuItem данныеToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem tsmiGenerateRandom;
        private System.Windows.Forms.ToolStripMenuItem tsmiClear;
        private System.Windows.Forms.ToolStripMenuItem расчетToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem tsmiGauss;
        private System.Windows.Forms.ToolStripMenuItem tsmiJordanGauss;
        private System.Windows.Forms.ToolStripMenuItem tsmiCramer;
        private System.Windows.Forms.ToolStripMenuItem tsmiCompareMethods;
        private System.Windows.Forms.DataGridView dgvMatrix;
        private System.Windows.Forms.DataGridView dgvResult;
        private System.Windows.Forms.StatusStrip statusStrip1;
        private System.Windows.Forms.ToolStripStatusLabel toolStripStatusLabel1;
        private System.Windows.Forms.NumericUpDown nudSize;
        private System.Windows.Forms.Label label1;
    }
}