
// Автор: Киц Диана
// Группа: ПИз-241 
// Дата: 23.12.2025


using System;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeOpenXml;
using System.Net.Http;
using System.Text;
using System.Collections.Generic;
using Newtonsoft.Json;

namespace SLAESolver
{
    public partial class Form1 : Form
    {
        private DataTable matrixTable;
        private DataTable resultTable;
        private Random random = new Random();
        private string googleApiKey = "";
        private string configFilePath;

        private Label lblGaussTime;
        private Label lblJordanTime;
        private Label lblCramerTime;

        public Form1()
        {
            InitializeComponent();
            configFilePath = Path.Combine(Application.StartupPath, "config.json");
            LoadConfig();
            InitializeDataGrids();
            CreateTimeLabels();
            AttachEventHandlers();
        }

        private void CreateTimeLabels()
        {
            lblGaussTime = new Label
            {
                Location = new Point(12, 470),
                Size = new Size(200, 20),
                Text = "Гаусс: не выполнялся",
                ForeColor = Color.DarkBlue
            };

            lblJordanTime = new Label
            {
                Location = new Point(212, 470),
                Size = new Size(200, 20),
                Text = "Жордан-Гаусс: не выполнялся",
                ForeColor = Color.DarkGreen
            };

            lblCramerTime = new Label
            {
                Location = new Point(412, 470),
                Size = new Size(200, 20),
                Text = "Крамер: не выполнялся",
                ForeColor = Color.DarkRed
            };

            this.Controls.Add(lblGaussTime);
            this.Controls.Add(lblJordanTime);
            this.Controls.Add(lblCramerTime);
        }

        private void AttachEventHandlers()
        {
            nudSize.ValueChanged += nudSize_ValueChanged;
            tsmiGenerateRandom.Click += tsmiGenerateRandom_Click;
            tsmiClear.Click += tsmiClear_Click;
            tsmiLoadExcel.Click += tsmiLoadExcel_Click;
            tsmiLoadGoogle.Click += tsmiLoadGoogle_Click;
            tsmiExportExcel.Click += tsmiExportExcel_Click;
            tsmiExportGoogle.Click += tsmiExportGoogle_Click;
            tsmiSettings.Click += tsmiSettings_Click;
            tsmiExit.Click += tsmiExit_Click;
            tsmiGauss.Click += tsmiGauss_Click;
            tsmiJordanGauss.Click += tsmiJordanGauss_Click;
            tsmiCramer.Click += tsmiCramer_Click;
            this.Load += Form1_Load;
        }

        private void LoadConfig()
        {
            try
            {
                if (File.Exists(configFilePath))
                {
                    string json = File.ReadAllText(configFilePath);
                    var config = JsonConvert.DeserializeObject<Config>(json);
                    googleApiKey = config?.GoogleApiKey ?? "";
                }
            }
            catch
            {
            }
        }

        private void SaveConfig()
        {
            try
            {
                var config = new Config { GoogleApiKey = googleApiKey };
                string json = JsonConvert.SerializeObject(config, Formatting.Indented);
                File.WriteAllText(configFilePath, json);
            }
            catch
            {
            }
        }

        private void InitializeDataGrids()
        {
            matrixTable = new DataTable();
            dgvMatrix.DataSource = matrixTable;
            dgvMatrix.AllowUserToAddRows = false;

            resultTable = new DataTable();
            resultTable.Columns.Add("X", typeof(string));
            dgvResult.DataSource = resultTable;
            dgvResult.AllowUserToAddRows = false;
        }

        private void UpdateMatrixSize(int n)
        {
            matrixTable.Clear();
            matrixTable.Columns.Clear();

            for (int i = 0; i < n; i++)
            {
                matrixTable.Columns.Add($"A{i + 1}", typeof(string));
            }
            matrixTable.Columns.Add("B", typeof(string));

            for (int i = 0; i < n; i++)
            {
                DataRow row = matrixTable.NewRow();
                for (int j = 0; j <= n; j++)
                {
                    row[j] = "0";
                }
                matrixTable.Rows.Add(row);
            }

            resultTable.Clear();
            for (int i = 0; i < n; i++)
            {
                resultTable.Rows.Add("0");
            }
        }

        private (double[] result, TimeSpan time) SolveGauss(double[,] A, double[] B)
        {
            Stopwatch sw = Stopwatch.StartNew();

            int n = B.Length;
            double[] X = new double[n];
            double[,] A_copy = (double[,])A.Clone();
            double[] B_copy = (double[])B.Clone();

            for (int k = 0; k < n - 1; k++)
            {
                for (int i = k + 1; i < n; i++)
                {
                    if (Math.Abs(A_copy[k, k]) < 1e-10)
                        continue;

                    double factor = A_copy[i, k] / A_copy[k, k];
                    for (int j = k; j < n; j++)
                    {
                        A_copy[i, j] -= factor * A_copy[k, j];
                    }
                    B_copy[i] -= factor * B_copy[k];
                }
            }

            for (int i = n - 1; i >= 0; i--)
            {
                double sum = 0;
                for (int j = i + 1; j < n; j++)
                {
                    sum += A_copy[i, j] * X[j];
                }
                X[i] = (B_copy[i] - sum) / A_copy[i, i];
            }

            sw.Stop();
            return (X, sw.Elapsed);
        }

        private (double[] result, TimeSpan time) SolveJordanGauss(double[,] A, double[] B)
        {
            Stopwatch sw = Stopwatch.StartNew();

            int n = B.Length;
            double[,] augmented = new double[n, n + 1];

            for (int i = 0; i < n; i++)
            {
                for (int j = 0; j < n; j++)
                {
                    augmented[i, j] = A[i, j];
                }
                augmented[i, n] = B[i];
            }

            for (int k = 0; k < n; k++)
            {
                if (Math.Abs(augmented[k, k]) < 1e-10)
                {
                    for (int i = k + 1; i < n; i++)
                    {
                        if (Math.Abs(augmented[i, k]) > 1e-10)
                        {
                            for (int j = 0; j <= n; j++)
                            {
                                double temp = augmented[k, j];
                                augmented[k, j] = augmented[i, j];
                                augmented[i, j] = temp;
                            }
                            break;
                        }
                    }
                }

                double div = augmented[k, k];
                if (Math.Abs(div) > 1e-10)
                {
                    for (int j = k; j <= n; j++)
                    {
                        augmented[k, j] /= div;
                    }
                }

                for (int i = 0; i < n; i++)
                {
                    if (i != k)
                    {
                        double factor = augmented[i, k];
                        for (int j = k; j <= n; j++)
                        {
                            augmented[i, j] -= factor * augmented[k, j];
                        }
                    }
                }
            }

            double[] X = new double[n];
            for (int i = 0; i < n; i++)
            {
                X[i] = augmented[i, n];
            }

            sw.Stop();
            return (X, sw.Elapsed);
        }

        private (double[] result, TimeSpan time) SolveCramer(double[,] A, double[] B)
        {
            Stopwatch sw = Stopwatch.StartNew();

            int n = B.Length;
            double[] X = new double[n];

            double mainDet = Determinant(A, n);
            if (Math.Abs(mainDet) < 1e-10)
                throw new InvalidOperationException("Определитель матрицы равен 0, метод Крамера неприменим");

            for (int i = 0; i < n; i++)
            {
                double[,] temp = (double[,])A.Clone();
                for (int j = 0; j < n; j++)
                {
                    temp[j, i] = B[j];
                }
                X[i] = Determinant(temp, n) / mainDet;
            }

            sw.Stop();
            return (X, sw.Elapsed);
        }

        private double Determinant(double[,] matrix, int n)
        {
            if (n == 1) return matrix[0, 0];
            if (n == 2) return matrix[0, 0] * matrix[1, 1] - matrix[0, 1] * matrix[1, 0];

            double det = 0;
            for (int k = 0; k < n; k++)
            {
                double[,] minor = new double[n - 1, n - 1];
                for (int i = 1; i < n; i++)
                {
                    int colIndex = 0;
                    for (int j = 0; j < n; j++)
                    {
                        if (j == k) continue;
                        minor[i - 1, colIndex] = matrix[i, j];
                        colIndex++;
                    }
                }
                det += (k % 2 == 0 ? 1 : -1) * matrix[0, k] * Determinant(minor, n - 1);
            }
            return det;
        }

        private bool ValidateInput()
        {
            int n = (int)nudSize.Value;

            for (int i = 0; i < n; i++)
            {
                for (int j = 0; j < n + 1; j++)
                {
                    if (dgvMatrix.Rows[i].Cells[j].Value == null ||
                        string.IsNullOrEmpty(dgvMatrix.Rows[i].Cells[j].Value.ToString()))
                    {
                        MessageBox.Show($"Пустое значение в строке {i + 1}, столбце {j + 1}",
                            "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return false;
                    }

                    if (!double.TryParse(dgvMatrix.Rows[i].Cells[j].Value.ToString(), out _))
                    {
                        MessageBox.Show($"Некорректное значение в строке {i + 1}, столбце {j + 1}\n" +
                                       "Введите число",
                            "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return false;
                    }
                }
            }
            return true;
        }

        private void GenerateRandomData()
        {
            int n = (int)nudSize.Value;

            for (int i = 0; i < n; i++)
            {
                for (int j = 0; j < n; j++)
                {
                    dgvMatrix.Rows[i].Cells[j].Value = Math.Round(random.NextDouble() * 20 - 10, 2).ToString();
                }
                dgvMatrix.Rows[i].Cells[n].Value = Math.Round(random.NextDouble() * 20 - 10, 2).ToString();
            }

            toolStripStatusLabel1.Text = "Сгенерированы случайные данные";
        }

        private void LoadFromExcel()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Excel files (*.xlsx;*.xls)|*.xlsx;*.xls|All files (*.*)|*.*";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        

                        using (var package = new ExcelPackage(new FileInfo(ofd.FileName)))
                        {
                            var worksheet = package.Workbook.Worksheets[0];
                            int n = worksheet.Dimension.Rows;

                            if (n > 50) n = 50;

                            nudSize.Value = Math.Min(Math.Max(n, 2), 50);
                            UpdateMatrixSize((int)nudSize.Value);

                            for (int i = 0; i < (int)nudSize.Value; i++)
                            {
                                for (int j = 0; j < (int)nudSize.Value + 1; j++)
                                {
                                    var cellValue = worksheet.Cells[i + 1, j + 1].Value;
                                    dgvMatrix.Rows[i].Cells[j].Value = cellValue?.ToString() ?? "0";
                                }
                            }
                        }
                        toolStripStatusLabel1.Text = "Данные загружены из Excel";
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Ошибка загрузки: {ex.Message}", "Ошибка",
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private async void LoadFromGoogleSheets()
        {
            try
            {
                if (string.IsNullOrEmpty(googleApiKey))
                {
                    using (ApiKeyDialog dialog = new ApiKeyDialog())
                    {
                        if (dialog.ShowDialog() == DialogResult.OK)
                        {
                            googleApiKey = dialog.ApiKey;
                            SaveConfig();
                        }
                        else
                        {
                            return;
                        }
                    }
                }

                using (GoogleSheetsDialog dialog = new GoogleSheetsDialog())
                {
                    if (dialog.ShowDialog() == DialogResult.OK)
                    {
                        string spreadsheetId = dialog.SpreadsheetId;
                        string sheetName = dialog.SheetName;
                        string range = dialog.Range;

                        if (string.IsNullOrEmpty(spreadsheetId))
                        {
                            MessageBox.Show("Не указан ID таблицы", "Ошибка",
                                MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        toolStripStatusLabel1.Text = "Загрузка данных из Google Таблиц...";
                        Application.DoEvents();

                        await LoadDataFromGoogleSheetsAPI(spreadsheetId, sheetName, range);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки из Google Таблиц: {ex.Message}", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private async Task LoadDataFromGoogleSheetsAPI(string spreadsheetId, string sheetName, string range)
        {
            try
            {
                using (var client = new HttpClient())
                {
                    string url = $"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheetId}/values/";

                    if (!string.IsNullOrEmpty(sheetName) && !string.IsNullOrEmpty(range))
                    {
                        url += $"{sheetName}!{range}";
                    }
                    else if (!string.IsNullOrEmpty(sheetName))
                    {
                        url += $"{sheetName}";
                    }
                    else if (!string.IsNullOrEmpty(range))
                    {
                        url += $"{range}";
                    }

                    url += $"?key={googleApiKey}";

                    var response = await client.GetAsync(url);

                    if (response.IsSuccessStatusCode)
                    {
                        string json = await response.Content.ReadAsStringAsync();
                        var data = JsonConvert.DeserializeObject<GoogleSheetsResponse>(json);

                        if (data != null && data.Values != null && data.Values.Count > 0)
                        {
                            this.Invoke(new Action(() =>
                            {
                                ProcessGoogleSheetsData(data.Values);
                            }));
                        }
                        else
                        {
                            throw new Exception("Таблица пуста или данные не найдены");
                        }
                    }
                    else
                    {
                        string errorContent = await response.Content.ReadAsStringAsync();
                        throw new Exception($"Ошибка API: {response.StatusCode}\n{errorContent}");
                    }
                }
            }
            catch (Exception ex)
            {
                this.Invoke(new Action(() =>
                {
                    MessageBox.Show($"Ошибка при загрузке данных: {ex.Message}", "Ошибка",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    toolStripStatusLabel1.Text = "Ошибка загрузки";
                }));
            }
        }

        private void ProcessGoogleSheetsData(List<List<object>> values)
        {
            try
            {
                int rows = values.Count;
                if (rows == 0)
                {
                    MessageBox.Show("Нет данных для загрузки", "Ошибка",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                int cols = values[0].Count;
                if (cols < 2)
                {
                    MessageBox.Show("Недостаточно столбцов в таблице", "Ошибка",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                int n = Math.Min(rows, cols - 1);

                if (n > 50) n = 50;
                if (n < 2) n = 2;

                nudSize.Value = n;
                UpdateMatrixSize(n);

                for (int i = 0; i < Math.Min(n, rows); i++)
                {
                    for (int j = 0; j < Math.Min(n + 1, cols); j++)
                    {
                        if (j < dgvMatrix.Columns.Count)
                        {
                            object value = values[i][j];
                            dgvMatrix.Rows[i].Cells[j].Value = value?.ToString() ?? "0";
                        }
                    }
                }

                toolStripStatusLabel1.Text = $"Данные загружены из Google Таблиц ({n}×{n})";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка обработки данных: {ex.Message}", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ExportToExcel()
        {
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*";
                sfd.DefaultExt = "xlsx";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        

                        using (var package = new ExcelPackage())
                        {
                            var ws1 = package.Workbook.Worksheets.Add("Исходные данные");
                            int n = (int)nudSize.Value;

                            for (int j = 0; j < n; j++)
                            {
                                ws1.Cells[1, j + 1].Value = $"A{j + 1}";
                            }
                            ws1.Cells[1, n + 1].Value = "B";

                            for (int i = 0; i < n; i++)
                            {
                                for (int j = 0; j < n + 1; j++)
                                {
                                    ws1.Cells[i + 2, j + 1].Value = dgvMatrix.Rows[i].Cells[j].Value;
                                }
                            }

                            var ws2 = package.Workbook.Worksheets.Add("Результаты");
                            ws2.Cells[1, 1].Value = "X";
                            for (int i = 0; i < n; i++)
                            {
                                ws2.Cells[i + 2, 1].Value = dgvResult.Rows[i].Cells[0].Value;
                            }

                            package.SaveAs(new FileInfo(sfd.FileName));
                        }
                        toolStripStatusLabel1.Text = "Данные экспортированы в Excel";
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка",
                            MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private async void ExportToGoogleSheets()
        {
            try
            {
                if (string.IsNullOrEmpty(googleApiKey))
                {
                    using (ApiKeyDialog dialog = new ApiKeyDialog())
                    {
                        if (dialog.ShowDialog() == DialogResult.OK)
                        {
                            googleApiKey = dialog.ApiKey;
                            SaveConfig();
                        }
                        else
                        {
                            return;
                        }
                    }
                }

                using (ExportGoogleDialog dialog = new ExportGoogleDialog())
                {
                    if (dialog.ShowDialog() == DialogResult.OK)
                    {
                        string spreadsheetId = dialog.SpreadsheetId;
                        string sheetName = dialog.SheetName;
                        string range = dialog.Range;

                        toolStripStatusLabel1.Text = "Экспорт в Google Таблицы...";
                        Application.DoEvents();

                        await ExportDataToGoogleSheetsAPI(spreadsheetId, sheetName, range);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private async Task ExportDataToGoogleSheetsAPI(string spreadsheetId, string sheetName, string range)
        {
            try
            {
                int n = (int)nudSize.Value;

                var values = new List<List<object>>();

                var headerRow = new List<object>();
                for (int j = 0; j < n; j++)
                {
                    headerRow.Add($"A{j + 1}");
                }
                headerRow.Add("B");
                values.Add(headerRow);

                for (int i = 0; i < n; i++)
                {
                    var row = new List<object>();
                    for (int j = 0; j < n; j++)
                    {
                        row.Add(dgvMatrix.Rows[i].Cells[j].Value);
                    }
                    row.Add(dgvMatrix.Rows[i].Cells[n].Value);
                    values.Add(row);
                }

                values.Add(new List<object> { "" });

                var resultHeader = new List<object> { "Результат X:" };
                values.Add(resultHeader);

                for (int i = 0; i < n; i++)
                {
                    var row = new List<object> { dgvResult.Rows[i].Cells[0].Value };
                    values.Add(row);
                }

                var requestData = new
                {
                    values = values
                };

                string jsonData = JsonConvert.SerializeObject(requestData);
                var content = new StringContent(jsonData, Encoding.UTF8, "application/json");

                string url = $"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheetId}/values/";

                if (!string.IsNullOrEmpty(sheetName) && !string.IsNullOrEmpty(range))
                {
                    url += $"{sheetName}!{range}";
                }
                else if (!string.IsNullOrEmpty(sheetName))
                {
                    url += $"{sheetName}!A1";
                }
                else
                {
                    url += "A1";
                }

                url += $"?valueInputOption=RAW&key={googleApiKey}";

                using (var client = new HttpClient())
                {
                    var response = await client.PutAsync(url, content);

                    if (response.IsSuccessStatusCode)
                    {
                        this.Invoke(new Action(() =>
                        {
                            MessageBox.Show("Данные успешно экспортированы в Google Таблицы", "Успех",
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
                            toolStripStatusLabel1.Text = "Данные экспортированы в Google Таблицы";
                        }));
                    }
                    else
                    {
                        string errorContent = await response.Content.ReadAsStringAsync();
                        throw new Exception($"Ошибка API: {response.StatusCode}\n{errorContent}");
                    }
                }
            }
            catch (Exception ex)
            {
                this.Invoke(new Action(() =>
                {
                    MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    toolStripStatusLabel1.Text = "Ошибка экспорта";
                }));
            }
        }

        private void nudSize_ValueChanged(object sender, EventArgs e)
        {
            UpdateMatrixSize((int)nudSize.Value);
        }

        private void tsmiGenerateRandom_Click(object sender, EventArgs e)
        {
            GenerateRandomData();
        }

        private void tsmiClear_Click(object sender, EventArgs e)
        {
            UpdateMatrixSize((int)nudSize.Value);
            resultTable.Clear();
            lblGaussTime.Text = "Гаусс: не выполнялся";
            lblJordanTime.Text = "Жордан-Гаусс: не выполнялся";
            lblCramerTime.Text = "Крамер: не выполнялся";
            toolStripStatusLabel1.Text = "Данные очищены";
        }

        private void tsmiLoadExcel_Click(object sender, EventArgs e)
        {
            LoadFromExcel();
        }

        private void tsmiLoadGoogle_Click(object sender, EventArgs e)
        {
            LoadFromGoogleSheets();
        }

        private void tsmiExportExcel_Click(object sender, EventArgs e)
        {
            ExportToExcel();
        }

        private void tsmiExportGoogle_Click(object sender, EventArgs e)
        {
            ExportToGoogleSheets();
        }

        private void tsmiExit_Click(object sender, EventArgs e)
        {
            Close();
        }

        private async void tsmiGauss_Click(object sender, EventArgs e)
        {
            await SolveWithMethod("Gauss");
        }

        private async void tsmiJordanGauss_Click(object sender, EventArgs e)
        {
            await SolveWithMethod("Jordan");
        }

        private async void tsmiCramer_Click(object sender, EventArgs e)
        {
            await SolveWithMethod("Cramer");
        }

        private async Task SolveWithMethod(string methodName)
        {
            if (!ValidateInput()) return;

            int n = (int)nudSize.Value;
            double[,] A = new double[n, n];
            double[] B = new double[n];

            for (int i = 0; i < n; i++)
            {
                for (int j = 0; j < n; j++)
                {
                    if (!double.TryParse(dgvMatrix.Rows[i].Cells[j].Value.ToString(), out A[i, j]))
                    {
                        MessageBox.Show($"Некорректное число в строке {i + 1}, столбце {j + 1}",
                            "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                if (!double.TryParse(dgvMatrix.Rows[i].Cells[n].Value.ToString(), out B[i]))
                {
                    MessageBox.Show($"Некорректное число в строке {i + 1}, столбце B",
                        "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }

            try
            {
                Stopwatch totalSw = Stopwatch.StartNew();
                double[] result = null;
                TimeSpan methodTime = TimeSpan.Zero;

                await Task.Run(() =>
                {
                    switch (methodName)
                    {
                        case "Gauss":
                            var gaussResult = SolveGauss(A, B);
                            result = gaussResult.result;
                            methodTime = gaussResult.time;
                            break;
                        case "Jordan":
                            var jordanResult = SolveJordanGauss(A, B);
                            result = jordanResult.result;
                            methodTime = jordanResult.time;
                            break;
                        case "Cramer":
                            var cramerResult = SolveCramer(A, B);
                            result = cramerResult.result;
                            methodTime = cramerResult.time;
                            break;
                    }
                });

                totalSw.Stop();

                resultTable.Clear();
                for (int i = 0; i < n; i++)
                {
                    resultTable.Rows.Add(Math.Round(result[i], 6).ToString());
                }

                string timeText = $"{GetMethodName(methodName)}: {methodTime.TotalMilliseconds:F2} мс (всего: {totalSw.Elapsed.TotalMilliseconds:F2} мс)";

                switch (methodName)
                {
                    case "Gauss":
                        lblGaussTime.Text = timeText;
                        lblGaussTime.ForeColor = Color.Blue;
                        break;
                    case "Jordan":
                        lblJordanTime.Text = timeText;
                        lblJordanTime.ForeColor = Color.Green;
                        break;
                    case "Cramer":
                        lblCramerTime.Text = timeText;
                        lblCramerTime.ForeColor = Color.Red;
                        break;
                }

                toolStripStatusLabel1.Text = $"{GetMethodName(methodName)} завершен";

                MessageBox.Show($"{GetMethodName(methodName)} выполнен за:\n" +
                    $"Чистое время расчета: {methodTime.TotalMilliseconds:F2} мс\n" +
                    $"Общее время (с обработкой): {totalSw.Elapsed.TotalMilliseconds:F2} мс",
                    "Время выполнения", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при решении ({GetMethodName(methodName)}): {ex.Message}",
                    "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string GetMethodName(string methodCode)
        {
            switch (methodCode)
            {
                case "Gauss": return "Метод Гаусса";
                case "Jordan": return "Метод Жордана-Гаусса";
                case "Cramer": return "Метод Крамера";
                default: return methodCode;
            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            UpdateMatrixSize(3);
        }

        private void tsmiSettings_Click(object sender, EventArgs e)
        {
            using (ApiKeyDialog dialog = new ApiKeyDialog())
            {
                dialog.ApiKey = googleApiKey;
                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    googleApiKey = dialog.ApiKey;
                    SaveConfig();
                    MessageBox.Show("API ключ сохранен", "Настройки",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }



        public class Config
        {
            public string GoogleApiKey { get; set; }
        }

        public class GoogleSheetsResponse
        {
            [JsonProperty("range")]
            public string Range { get; set; }

            [JsonProperty("majorDimension")]
            public string MajorDimension { get; set; }

            [JsonProperty("values")]
            public List<List<object>> Values { get; set; }
        }

        public class ApiKeyDialog : Form
        {
            private TextBox txtApiKey;
            private Button btnOk;
            private Button btnCancel;
            private Label label1;
            private LinkLabel linkLabel1;

            public string ApiKey { get; set; }

            public ApiKeyDialog()
            {
                InitializeComponent();
            }

            private void InitializeComponent()
            {
                this.Text = "Настройка Google API";
                this.Size = new Size(500, 250);
                this.FormBorderStyle = FormBorderStyle.FixedDialog;
                this.StartPosition = FormStartPosition.CenterParent;
                this.MaximizeBox = false;
                this.MinimizeBox = false;

                label1 = new Label
                {
                    Text = "Введите API ключ Google Cloud:",
                    Location = new Point(10, 10),
                    Size = new Size(450, 30),
                    Font = new Font("Arial", 9)
                };

                txtApiKey = new TextBox
                {
                    Location = new Point(10, 45),
                    Size = new Size(450, 20),
                    Font = new Font("Arial", 9),
                    PasswordChar = '*'
                };

                linkLabel1 = new LinkLabel
                {
                    Text = "Как получить API ключ?",
                    Location = new Point(10, 75),
                    Size = new Size(150, 20)
                };
                linkLabel1.LinkClicked += (s, e) =>
                    System.Diagnostics.Process.Start("https://console.cloud.google.com/apis/credentials");

                btnOk = new Button
                {
                    Text = "OK",
                    Location = new Point(300, 170),
                    Size = new Size(80, 25),
                    DialogResult = DialogResult.OK
                };

                btnCancel = new Button
                {
                    Text = "Отмена",
                    Location = new Point(385, 170),
                    Size = new Size(80, 25),
                    DialogResult = DialogResult.Cancel
                };

                var instruction = new Label
                {
                    Text = "1. Перейдите по ссылке выше\n" +
                          "2. Создайте новый проект\n" +
                          "3. Включите Google Sheets API\n" +
                          "4. Создайте учетные данные (API ключ)\n" +
                          "5. Скопируйте ключ сюда",
                    Location = new Point(10, 100),
                    Size = new Size(450, 60),
                    Font = new Font("Arial", 8)
                };

                this.Controls.Add(label1);
                this.Controls.Add(txtApiKey);
                this.Controls.Add(linkLabel1);
                this.Controls.Add(instruction);
                this.Controls.Add(btnOk);
                this.Controls.Add(btnCancel);

                this.AcceptButton = btnOk;
                this.CancelButton = btnCancel;

                if (!string.IsNullOrEmpty(ApiKey))
                {
                    txtApiKey.Text = ApiKey;
                }

                btnOk.Click += (s, e) => ApiKey = txtApiKey.Text;
            }
        }

        public class GoogleSheetsDialog : Form
        {
            private TextBox txtSpreadsheetId;
            private TextBox txtSheetName;
            private TextBox txtRange;
            private Button btnOk;
            private Button btnCancel;
            private Label label1, label2, label3;
            private LinkLabel linkLabel1;

            public string SpreadsheetId { get; set; }
            public string SheetName { get; set; }
            public string Range { get; set; }

            public GoogleSheetsDialog()
            {
                InitializeComponent();
            }

            private void InitializeComponent()
            {
                this.Text = "Загрузка из Google Таблиц";
                this.Size = new Size(500, 250);
                this.FormBorderStyle = FormBorderStyle.FixedDialog;
                this.StartPosition = FormStartPosition.CenterParent;
                this.MaximizeBox = false;
                this.MinimizeBox = false;

                label1 = new Label
                {
                    Text = "ID таблицы (из URL):",
                    Location = new Point(10, 10),
                    Size = new Size(200, 20)
                };

                txtSpreadsheetId = new TextBox
                {
                    Location = new Point(10, 35),
                    Size = new Size(450, 20)
                };

                label2 = new Label
                {
                    Text = "Имя листа (опционально):",
                    Location = new Point(10, 65),
                    Size = new Size(200, 20)
                };

                txtSheetName = new TextBox
                {
                    Location = new Point(10, 90),
                    Size = new Size(200, 20),
                    Text = "Sheet1"
                };

                label3 = new Label
                {
                    Text = "Диапазон (опционально, например A1:D5):",
                    Location = new Point(10, 120),
                    Size = new Size(250, 20)
                };

                txtRange = new TextBox
                {
                    Location = new Point(10, 145),
                    Size = new Size(200, 20)
                };

                linkLabel1 = new LinkLabel
                {
                    Text = "Как найти ID таблицы?",
                    Location = new Point(250, 90),
                    Size = new Size(150, 20)
                };
                linkLabel1.LinkClicked += (s, e) =>
                    System.Diagnostics.Process.Start("https://developers.google.com/sheets/api/guides/concepts#spreadsheet_id");

                btnOk = new Button
                {
                    Text = "Загрузить",
                    Location = new Point(300, 185),
                    Size = new Size(80, 25),
                    DialogResult = DialogResult.OK
                };

                btnCancel = new Button
                {
                    Text = "Отмена",
                    Location = new Point(385, 185),
                    Size = new Size(80, 25),
                    DialogResult = DialogResult.Cancel
                };

                this.Controls.Add(label1);
                this.Controls.Add(txtSpreadsheetId);
                this.Controls.Add(label2);
                this.Controls.Add(txtSheetName);
                this.Controls.Add(label3);
                this.Controls.Add(txtRange);
                this.Controls.Add(linkLabel1);
                this.Controls.Add(btnOk);
                this.Controls.Add(btnCancel);

                this.AcceptButton = btnOk;
                this.CancelButton = btnCancel;

                btnOk.Click += (s, e) =>
                {
                    SpreadsheetId = txtSpreadsheetId.Text.Trim();
                    SheetName = txtSheetName.Text.Trim();
                    Range = txtRange.Text.Trim();
                };
            }
        }

        public class ExportGoogleDialog : Form
        {
            private TextBox txtSpreadsheetId;
            private TextBox txtSheetName;
            private TextBox txtRange;
            private Button btnOk;
            private Button btnCancel;
            private Label label1, label2, label3;
            private CheckBox chkCreateNew;

            public string SpreadsheetId { get; set; }
            public string SheetName { get; set; }
            public string Range { get; set; }
            public bool CreateNew { get; set; }

            public ExportGoogleDialog()
            {
                InitializeComponent();
            }

            private void InitializeComponent()
            {
                this.Text = "Экспорт в Google Таблицы";
                this.Size = new Size(500, 300);
                this.FormBorderStyle = FormBorderStyle.FixedDialog;
                this.StartPosition = FormStartPosition.CenterParent;
                this.MaximizeBox = false;
                this.MinimizeBox = false;

                chkCreateNew = new CheckBox
                {
                    Text = "Создать новую таблицу",
                    Location = new Point(10, 10),
                    Size = new Size(200, 20),
                    Checked = false
                };
                chkCreateNew.CheckedChanged += (s, e) =>
                {
                    txtSpreadsheetId.Enabled = !chkCreateNew.Checked;
                };

                label1 = new Label
                {
                    Text = "ID таблицы (оставьте пустым для новой):",
                    Location = new Point(10, 40),
                    Size = new Size(300, 20)
                };

                txtSpreadsheetId = new TextBox
                {
                    Location = new Point(10, 65),
                    Size = new Size(450, 20)
                };

                label2 = new Label
                {
                    Text = "Имя листа:",
                    Location = new Point(10, 95),
                    Size = new Size(200, 20)
                };

                txtSheetName = new TextBox
                {
                    Location = new Point(10, 120),
                    Size = new Size(200, 20),
                    Text = "SLAE_Result"
                };

                label3 = new Label
                {
                    Text = "Начальная ячейка (например A1):",
                    Location = new Point(10, 150),
                    Size = new Size(250, 20)
                };

                txtRange = new TextBox
                {
                    Location = new Point(10, 175),
                    Size = new Size(200, 20),
                    Text = "A1"
                };

                btnOk = new Button
                {
                    Text = "Экспортировать",
                    Location = new Point(300, 225),
                    Size = new Size(90, 25),
                    DialogResult = DialogResult.OK
                };

                btnCancel = new Button
                {
                    Text = "Отмена",
                    Location = new Point(395, 225),
                    Size = new Size(80, 25),
                    DialogResult = DialogResult.Cancel
                };

                this.Controls.Add(chkCreateNew);
                this.Controls.Add(label1);
                this.Controls.Add(txtSpreadsheetId);
                this.Controls.Add(label2);
                this.Controls.Add(txtSheetName);
                this.Controls.Add(label3);
                this.Controls.Add(txtRange);
                this.Controls.Add(btnOk);
                this.Controls.Add(btnCancel);

                this.AcceptButton = btnOk;
                this.CancelButton = btnCancel;

                btnOk.Click += (s, e) =>
                {
                    SpreadsheetId = txtSpreadsheetId.Text.Trim();
                    SheetName = txtSheetName.Text.Trim();
                    Range = txtRange.Text.Trim();
                    CreateNew = chkCreateNew.Checked;
                };
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
    }
}