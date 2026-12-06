using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;
using System.Data;
using System.IO;
using ExcelDataReader;

namespace LeastSquares {
    public partial class Form1 : Form {
        private DataGridView grid;
        private Chart chart;
        private TextBox txtXn;
        private TextBox txtOutput;
        private NumericUpDown numCount;
        private NumericUpDown numXMin;
        private NumericUpDown numXMax;
        private NumericUpDown numYMin;
        private NumericUpDown numYMax;
        private RadioButton rbLinear;
        private RadioButton rbQuadratic;

        private readonly Random random = new Random();
        private readonly List<string> calculationHistory = new List<string>();

        public Form1() {
            InitializeComponent();
            BuildInterface();
        }

        private void BuildInterface() {
            Text = "Метод наименьших квадратов";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(1050, 720);
            Size = new Size(1250, 850);
            Font = new Font("Segoe UI", 9F);

            var menu = new MenuStrip();

            var calculateItem = new ToolStripMenuItem("Рассчитать");
            var generateItem = new ToolStripMenuItem("Сгенерировать данные");
            var excelItem = new ToolStripMenuItem("Загрузить из Excel");
            var googleItem = new ToolStripMenuItem("Загрузить из Google Таблиц");
            var historyItem = new ToolStripMenuItem("История расчётов");
            var clearItem = new ToolStripMenuItem("Очистить");

            calculateItem.Click += (s, e) => CalculateApproximation();
            generateItem.Click += (s, e) => GenerateData();
            historyItem.Click += (s, e) => ShowHistory();
            excelItem.Click += (s, e) => ImportExcel();
            googleItem.Click += (s, e) => ImportGoogleSheets();
            clearItem.Click += (s, e) => ClearAll();

            menu.Items.AddRange(new ToolStripItem[]
            {
                calculateItem,
                generateItem,
                excelItem,
                googleItem,
                historyItem,
                clearItem
            });

            menu.Dock = DockStyle.Top;
            MainMenuStrip = menu;

            var root = new TableLayoutPanel {
                Dock = DockStyle.None,
                Location = new Point(0, menu.Height),
                Size = new Size(ClientSize.Width, ClientSize.Height - menu.Height),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom |
                         AnchorStyles.Left | AnchorStyles.Right,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(10)
            };

            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 250));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 58));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 42));
            Controls.Add(root);
            Controls.Add(menu);
            menu.BringToFront();

            var top = new TableLayoutPanel {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1
            };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
            root.Controls.Add(top, 0, 0);

            var dataGroup = new GroupBox {
                Text = "Исходные данные (X и Y)",
                Dock = DockStyle.Fill,
                Padding = new Padding(8)
            };
            top.Controls.Add(dataGroup, 0, 0);

            grid = new DataGridView {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = true,
                AllowUserToDeleteRows = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                MultiSelect = false
            };
            grid.Columns.Add("X", "X");
            grid.Columns.Add("Y", "Y");
            dataGroup.Controls.Add(grid);

            var settingsGroup = new GroupBox {
                Text = "Параметры расчёта и генерации",
                Dock = DockStyle.Fill,
                Padding = new Padding(10)
            };
            top.Controls.Add(settingsGroup, 1, 0);

            var settings = new TableLayoutPanel {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 5
            };
            for (int i = 0; i < 4; i++)
                settings.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
            for (int i = 0; i < 5; i++)
                settings.RowStyles.Add(new RowStyle(SizeType.Percent, 20));
            settingsGroup.Controls.Add(settings);

            rbLinear = new RadioButton {
                Text = "Линейная (n=1)",
                Checked = true,
                AutoSize = true,
                Anchor = AnchorStyles.Left
            };
            rbQuadratic = new RadioButton {
                Text = "Квадратичная (n=2)",
                AutoSize = true,
                Anchor = AnchorStyles.Left
            };
            settings.Controls.Add(rbLinear, 0, 0);
            settings.SetColumnSpan(rbLinear, 2);
            settings.Controls.Add(rbQuadratic, 2, 0);
            settings.SetColumnSpan(rbQuadratic, 2);

            settings.Controls.Add(MakeLabel("Новое Xn:"), 0, 1);
            txtXn = new TextBox { Text = "5", Dock = DockStyle.Fill };
            settings.Controls.Add(txtXn, 1, 1);
            settings.Controls.Add(MakeLabel("Количество:"), 2, 1);
            numCount = MakeNumber(2, 1000, 10, 0);
            settings.Controls.Add(numCount, 3, 1);

            settings.Controls.Add(MakeLabel("X от:"), 0, 2);
            numXMin = MakeNumber(-100000, 100000, 0, 2);
            settings.Controls.Add(numXMin, 1, 2);
            settings.Controls.Add(MakeLabel("X до:"), 2, 2);
            numXMax = MakeNumber(-100000, 100000, 10, 2);
            settings.Controls.Add(numXMax, 3, 2);

            settings.Controls.Add(MakeLabel("Y от:"), 0, 3);
            numYMin = MakeNumber(-100000, 100000, 0, 2);
            settings.Controls.Add(numYMin, 1, 3);
            settings.Controls.Add(MakeLabel("Y до:"), 2, 3);
            numYMax = MakeNumber(-100000, 100000, 10, 2);
            settings.Controls.Add(numYMax, 3, 3);

            chart = new Chart {
                Dock = DockStyle.Fill,
                BackColor = Color.White
            };

            var area = new ChartArea("MainArea");
            area.AxisX.Title = "X";
            area.AxisY.Title = "Y";
            area.AxisX.MajorGrid.LineColor = Color.Gainsboro;
            area.AxisY.MajorGrid.LineColor = Color.Gainsboro;
            area.AxisX.IsStartedFromZero = false;
            area.AxisY.IsStartedFromZero = false;
            chart.ChartAreas.Add(area);
            chart.Legends.Add(new Legend("Legend") { Docking = Docking.Top });
            root.Controls.Add(chart, 0, 1);

            var outputGroup = new GroupBox {
                Text = "Результаты и ход решения",
                Dock = DockStyle.Fill,
                Padding = new Padding(8)
            };
            root.Controls.Add(outputGroup, 0, 2);

            txtOutput = new TextBox {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Font = new Font("Consolas", 9.5F),
                BackColor = Color.White,
                Text = "Введите точки X и Y в таблицу или сгенерируйте их.\r\n" +
                       "Выберите тип аппроксимации и нажмите «Рассчитать»."
            };
            outputGroup.Controls.Add(txtOutput);

            grid.Rows.Add("1", "2.1");
            grid.Rows.Add("2", "3.9");
            grid.Rows.Add("3", "6.2");
            grid.Rows.Add("4", "7.8");
        }

        private Label MakeLabel(string text) {
            return new Label {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left
            };
        }

        private NumericUpDown MakeNumber(decimal min, decimal max, decimal value, int decimals) {
            return new NumericUpDown {
                Minimum = min,
                Maximum = max,
                Value = value,
                DecimalPlaces = decimals,
                Increment = decimals == 0 ? 1 : 0.1M,
                Dock = DockStyle.Fill,
                ThousandsSeparator = true
            };
        }

        private void ImportExcel() {
            using (OpenFileDialog dialog = new OpenFileDialog()) {
                dialog.Filter = "Файлы Excel (*.xlsx;*.xls)|*.xlsx;*.xls";
                dialog.Title = "Выберите файл Excel";

                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                try {
                    using (var stream = File.Open(dialog.FileName, FileMode.Open, FileAccess.Read))
                    using (var reader = ExcelReaderFactory.CreateReader(stream)) {
                        var data = reader.AsDataSet();
                        var table = data.Tables[0];

                        grid.Rows.Clear();

                        for (int i = 0; i < table.Rows.Count; i++) {
                            if (table.Columns.Count < 2)
                                throw new Exception("В Excel должно быть минимум два столбца: X и Y.");

                            string x = Convert.ToString(table.Rows[i][0]);
                            string y = Convert.ToString(table.Rows[i][1]);

                            if (i == 0 &&
                                (x.Trim().Equals("X", StringComparison.OrdinalIgnoreCase) ||
                                 x.Trim().Equals("Y", StringComparison.OrdinalIgnoreCase)))
                                continue;

                            if (string.IsNullOrWhiteSpace(x) &&
                                string.IsNullOrWhiteSpace(y))
                                continue;

                            grid.Rows.Add(x, y);
                        }

                        txtOutput.Text = "Данные загружены из Excel.\r\n" +
                                         "Количество строк: " + grid.Rows.Count;
                        chart.Series.Clear();
                    }
                } catch (Exception ex) {
                    MessageBox.Show("Не удалось загрузить Excel-файл:\r\n" + ex.Message,
                        "Ошибка импорта", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void ImportGoogleSheets() {
            string link = "";

            using (Form inputForm = new Form()) {
                inputForm.Text = "Импорт Google Таблиц";
                inputForm.Width = 500;
                inputForm.Height = 150;
                inputForm.StartPosition = FormStartPosition.CenterParent;
                inputForm.FormBorderStyle = FormBorderStyle.FixedDialog;
                inputForm.MaximizeBox = false;
                inputForm.MinimizeBox = false;

                Label label = new Label {
                    Text = "Вставьте ссылку на Google Таблицу:",
                    Left = 10,
                    Top = 10,
                    AutoSize = true
                };

                TextBox textBox = new TextBox {
                    Left = 10,
                    Top = 35,
                    Width = 460
                };

                Button okButton = new Button {
                    Text = "Загрузить",
                    Left = 290,
                    Top = 70,
                    Width = 85,
                    DialogResult = DialogResult.OK
                };

                Button cancelButton = new Button {
                    Text = "Отмена",
                    Left = 385,
                    Top = 70,
                    Width = 85,
                    DialogResult = DialogResult.Cancel
                };

                inputForm.Controls.AddRange(new Control[]
                {
        label, textBox, okButton, cancelButton
                });

                inputForm.AcceptButton = okButton;
                inputForm.CancelButton = cancelButton;

                if (inputForm.ShowDialog(this) != DialogResult.OK)
                    return;

                link = textBox.Text.Trim();
            }

            if (string.IsNullOrWhiteSpace(link))
                return;

            try {
                var match = System.Text.RegularExpressions.Regex.Match(
                    link,
                    @"/spreadsheets/d/([^/]+)");

                if (!match.Success)
                    throw new Exception("Некорректная ссылка на Google Таблицу.");

                string sheetId = match.Groups[1].Value;

                var gidMatch = System.Text.RegularExpressions.Regex.Match(
                    link,
                    @"[?&#]gid=(\d+)");

                string gid = gidMatch.Success ? gidMatch.Groups[1].Value : "0";

                string csvUrl = "https://docs.google.com/spreadsheets/d/" +
                                sheetId + "/export?format=csv&gid=" + gid;

                using (var client = new System.Net.WebClient()) {
                    client.Encoding = Encoding.UTF8;
                    string csv = client.DownloadString(csvUrl);

                    grid.Rows.Clear();

                    string[] lines = csv.Split(
                        new[] { "\r\n", "\n" },
                        StringSplitOptions.RemoveEmptyEntries);

                    foreach (string line in lines) {
                        string[] values = line.Split(',');

                        if (values.Length < 2)
                            continue;

                        string x = values[0].Trim().Trim('"');
                        string y = values[1].Trim().Trim('"');

                        if (x.Equals("X", StringComparison.OrdinalIgnoreCase))
                            continue;

                        grid.Rows.Add(x, y);
                    }
                }

                txtOutput.Text = "Данные загружены из Google Таблиц.\r\n" +
                                 "Количество строк: " + grid.Rows.Count;
                chart.Series.Clear();
            } catch (Exception ex) {
                MessageBox.Show("Не удалось загрузить Google Таблицу:\r\n" +
                                ex.Message,
                    "Ошибка импорта",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private double ParseNumber(string text, string fieldName) {
            if (string.IsNullOrWhiteSpace(text))
                throw new FormatException("Не заполнено поле " + fieldName + ".");

            double value;
            string normalized = text.Trim().Replace(',', '.');

            if (!double.TryParse(normalized, NumberStyles.Float,
                CultureInfo.InvariantCulture, out value) ||
                double.IsNaN(value) || double.IsInfinity(value)) {
                throw new FormatException("Некорректное числовое значение в поле " + fieldName + ".");
            }

            return value;
        }

        private List<PointData> ReadPoints() {
            var points = new List<PointData>();

            foreach (DataGridViewRow row in grid.Rows) {
                if (row.IsNewRow)
                    continue;

                string sx = Convert.ToString(row.Cells[0].Value);
                string sy = Convert.ToString(row.Cells[1].Value);

                if (string.IsNullOrWhiteSpace(sx) && string.IsNullOrWhiteSpace(sy))
                    continue;

                if (string.IsNullOrWhiteSpace(sx) || string.IsNullOrWhiteSpace(sy))
                    throw new FormatException("В строке " + (row.Index + 1) + " заполните оба значения: X и Y.");

                points.Add(new PointData(
                    ParseNumber(sx, "X, строка " + (row.Index + 1)),
                    ParseNumber(sy, "Y, строка " + (row.Index + 1))));
            }

            int requiredCount = rbLinear.Checked ? 2 : 3;

            if (points.Count < requiredCount)
                throw new InvalidOperationException("Для выбранной модели необходимо минимум " + requiredCount + " точки.");

            if (points.Select(p => p.X).Distinct().Count() < requiredCount)
                throw new InvalidOperationException("Для выбранной модели необходимо минимум " + requiredCount + " различных значений X.");

            return points;
        }

        private void CalculateApproximation() {
            try {
                List<PointData> points = ReadPoints();
                int degree = rbLinear.Checked ? 1 : 2;

                double[] coefficients = FitPolynomial(points, degree);
                double xn = ParseNumber(txtXn.Text, "Xn");
                double yn = EvaluatePolynomial(coefficients, xn);
                double residualSum = CalculateResidualSum(points, coefficients);

                DrawChart(points, coefficients);

                var sb = new StringBuilder();
                sb.AppendLine("МЕТОД НАИМЕНЬШИХ КВАДРАТОВ");
                sb.AppendLine("Количество исходных точек: " + points.Count);
                sb.AppendLine("Модель: " + (degree == 1 ? "линейная, n = 1" : "квадратичная, n = 2"));
                sb.AppendLine();
                sb.AppendLine("МЕТОД РЕШЕНИЯ");
                sb.AppendLine("Составлены нормальные уравнения МНК.");
                sb.AppendLine("Система линейных уравнений решена методом Гаусса.");
                sb.AppendLine();
                sb.AppendLine("КОЭФФИЦИЕНТЫ");
                for (int i = 0; i < coefficients.Length; i++)
                    sb.AppendLine("a" + i + " = " + coefficients[i].ToString("G12", CultureInfo.InvariantCulture));
                sb.AppendLine();
                sb.AppendLine("УРАВНЕНИЕ АППРОКСИМАЦИИ");
                sb.AppendLine("y = " + FormatEquation(coefficients));
                sb.AppendLine();
                sb.AppendLine("ПРОГНОЗНОЕ ЗНАЧЕНИЕ");
                sb.AppendLine("Xn = " + xn.ToString("G12", CultureInfo.InvariantCulture));
                sb.AppendLine("Yn = " + yn.ToString("G12", CultureInfo.InvariantCulture));
                sb.AppendLine();
                sb.AppendLine("СУММА КВАДРАТОВ ОСТАТКОВ");
                sb.AppendLine("S = " + residualSum.ToString("G12", CultureInfo.InvariantCulture));

                txtOutput.Text = sb.ToString();
                calculationHistory.Insert(0,
                    DateTime.Now.ToString("dd.MM.yyyy HH:mm:ss") + Environment.NewLine + sb);
            } catch (Exception ex) {
                MessageBox.Show(ex.Message, "Ошибка ввода или расчёта",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // Формирование нормальных уравнений для полинома заданной степени.
        private double[] FitPolynomial(List<PointData> points, int degree) {
            int size = degree + 1;
            double[,] matrix = new double[size, size + 1];

            for (int row = 0; row < size; row++) {
                for (int col = 0; col < size; col++)
                    matrix[row, col] = points.Sum(p => Math.Pow(p.X, row + col));

                matrix[row, size] = points.Sum(p => p.Y * Math.Pow(p.X, row));
            }

            return SolveByGaussianElimination(matrix, size);
        }

        // Решение расширенной матрицы методом Гаусса с выбором главного элемента.
        private double[] SolveByGaussianElimination(double[,] matrix, int size) {
            for (int col = 0; col < size; col++) {
                int pivotRow = col;

                for (int row = col + 1; row < size; row++) {
                    if (Math.Abs(matrix[row, col]) > Math.Abs(matrix[pivotRow, col]))
                        pivotRow = row;
                }

                if (Math.Abs(matrix[pivotRow, col]) < 1e-12)
                    throw new ArithmeticException("Система вырождена. Измените исходные значения X.");

                if (pivotRow != col) {
                    for (int j = col; j <= size; j++) {
                        double temp = matrix[col, j];
                        matrix[col, j] = matrix[pivotRow, j];
                        matrix[pivotRow, j] = temp;
                    }
                }

                double divisor = matrix[col, col];
                for (int j = col; j <= size; j++)
                    matrix[col, j] /= divisor;

                for (int row = 0; row < size; row++) {
                    if (row == col)
                        continue;

                    double factor = matrix[row, col];
                    for (int j = col; j <= size; j++)
                        matrix[row, j] -= factor * matrix[col, j];
                }
            }

            var result = new double[size];
            for (int i = 0; i < size; i++)
                result[i] = matrix[i, size];

            return result;
        }

        private double EvaluatePolynomial(double[] coefficients, double x) {
            double result = 0;
            for (int i = coefficients.Length - 1; i >= 0; i--)
                result = result * x + coefficients[i];
            return result;
        }

        private double CalculateResidualSum(List<PointData> points, double[] coefficients) {
            return points.Sum(p =>
                Math.Pow(p.Y - EvaluatePolynomial(coefficients, p.X), 2));
        }

        private string FormatEquation(double[] coefficients) {
            var parts = new List<string>();

            for (int i = 0; i < coefficients.Length; i++) {
                double c = coefficients[i];
                string value = Math.Abs(c).ToString("G8", CultureInfo.InvariantCulture);

                if (i == 0)
                    parts.Add((c < 0 ? "-" : "") + value);
                else
                    parts.Add((c < 0 ? " - " : " + ") + value +
                              (i == 1 ? "*X" : "*X^" + i));
            }

            return string.Concat(parts);
        }

        private void DrawChart(List<PointData> points, double[] coefficients) {
            chart.Series.Clear();

            var pointSeries = new Series("Исходные точки") {
                ChartType = SeriesChartType.Point,
                MarkerStyle = MarkerStyle.Circle,
                MarkerSize = 9,
                Color = Color.RoyalBlue,
                ChartArea = "MainArea"
            };

            foreach (PointData point in points)
                pointSeries.Points.AddXY(point.X, point.Y);

            chart.Series.Add(pointSeries);

            double minX = points.Min(p => p.X);
            double maxX = points.Max(p => p.X);

            if (Math.Abs(maxX - minX) < 1e-12) {
                minX -= 1;
                maxX += 1;
            }

            double padding = (maxX - minX) * 0.08;
            minX -= padding;
            maxX += padding;

            var curveSeries = new Series("Аппроксимирующая функция") {
                ChartType = SeriesChartType.Line,
                BorderWidth = 3,
                Color = Color.ForestGreen,
                ChartArea = "MainArea"
            };

            const int sampleCount = 250;
            for (int i = 0; i <= sampleCount; i++) {
                double x = minX + (maxX - minX) * i / sampleCount;
                curveSeries.Points.AddXY(x, EvaluatePolynomial(coefficients, x));
            }

            chart.Series.Add(curveSeries);
            chart.ChartAreas["MainArea"].RecalculateAxesScale();
        }

        private void GenerateData() {
            try {
                int count = Decimal.ToInt32(numCount.Value);
                double xMin = (double)numXMin.Value;
                double xMax = (double)numXMax.Value;
                double yMin = (double)numYMin.Value;
                double yMax = (double)numYMax.Value;

                if (xMax <= xMin)
                    throw new InvalidOperationException("Верхняя граница X должна быть больше нижней.");
                if (yMax < yMin)
                    throw new InvalidOperationException("Верхняя граница Y должна быть не меньше нижней.");

                grid.Rows.Clear();

                for (int i = 0; i < count; i++) {
                    double x = xMin + random.NextDouble() * (xMax - xMin);
                    double y = yMin + random.NextDouble() * (yMax - yMin);

                    grid.Rows.Add(
                        x.ToString("G8", CultureInfo.InvariantCulture),
                        y.ToString("G8", CultureInfo.InvariantCulture));
                }

                chart.Series.Clear();
                txtOutput.Text = "Сгенерировано точек: " + count + Environment.NewLine +
                                 "Диапазон X: [" + xMin + "; " + xMax + "]" + Environment.NewLine +
                                 "Диапазон Y: [" + yMin + "; " + yMax + "]" + Environment.NewLine +
                                 "Теперь выберите тип модели и нажмите «Рассчитать».";
            } catch (Exception ex) {
                MessageBox.Show(ex.Message, "Ошибка генерации",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ShowHistory() {
            if (calculationHistory.Count == 0) {
                MessageBox.Show("История расчётов пока пуста.", "История",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (var dialog = new Form())
            using (var textBox = new TextBox()) {
                dialog.Text = "История расчётов";
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.Size = new Size(750, 550);

                textBox.Multiline = true;
                textBox.ReadOnly = true;
                textBox.ScrollBars = ScrollBars.Both;
                textBox.Dock = DockStyle.Fill;
                textBox.Font = new Font("Consolas", 9F);
                textBox.Text = string.Join(
                    Environment.NewLine + "--------------------------------" + Environment.NewLine,
                    calculationHistory);

                dialog.Controls.Add(textBox);
                dialog.ShowDialog(this);
            }
        }

        private void ClearAll() {
            grid.Rows.Clear();
            chart.Series.Clear();
            txtXn.Text = "5";
            txtOutput.Text = "Введите исходные точки X и Y или сгенерируйте данные.";
            calculationHistory.Clear();

            rbLinear.Checked = true;
            numCount.Value = 10;
            numXMin.Value = 0;
            numXMax.Value = 10;
            numYMin.Value = 0;
            numYMax.Value = 10;
        }

        private sealed class PointData {
            public double X { get; private set; }
            public double Y { get; private set; }

            public PointData(double x, double y) {
                X = x;
                Y = y;
            }
        }
    }
}
