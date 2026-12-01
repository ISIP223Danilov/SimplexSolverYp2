using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using ClosedXML.Excel;

namespace SimplexSolver
{

    public partial class MainWindow : Window
    {
        private Dictionary<string, TextBox> cells = new Dictionary<string, TextBox>();

        public MainWindow()
        {
            InitializeComponent();
            CreateDynamicGrid();
        }

        private void cmb_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (IsLoaded) CreateDynamicGrid();
        }

        private void btnCreateTable_Click(object sender, RoutedEventArgs e)
        {
            CreateDynamicGrid();
        }

        // ПОСТРОЕНИЕ ТАБЛИЦЫ 
        private void CreateDynamicGrid()
        {
            if (cmbVars.SelectedIndex == -1 || cmbConstraints.SelectedIndex == -1) return;

            int numVars = cmbVars.SelectedIndex + 1;
            int numConstraints = cmbConstraints.SelectedIndex + 1;

            GridContainer.Children.Clear();
            GridContainer.ColumnDefinitions.Clear();
            GridContainer.RowDefinitions.Clear();
            cells.Clear();

            GridContainer.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(80) });
            for (int i = 0; i < numVars; i++)
                GridContainer.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(90) });
            GridContainer.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(110) });

            GridContainer.RowDefinitions.Add(new RowDefinition { Height = new GridLength(40) });
            for (int i = 0; i < numConstraints; i++)
                GridContainer.RowDefinitions.Add(new RowDefinition { Height = new GridLength(40) });
            GridContainer.RowDefinitions.Add(new RowDefinition { Height = new GridLength(40) });

            for (int c = 0; c < numVars; c++) AddHeader($"x{c + 1}", 0, c + 1);
            AddHeader("Запас (B)", 0, numVars + 1);

            for (int r = 0; r < numConstraints; r++)
            {
                AddHeader($"A{r + 1}", r + 1, 0);
                for (int c = 0; c < numVars; c++)
                {
                    TextBox tb = CreateInputBox();
                    tb.Tag = $"{r}_{c}";
                    cells[$"{r}_{c}"] = tb;
                    Grid.SetRow(tb, r + 1);
                    Grid.SetColumn(tb, c + 1);
                    GridContainer.Children.Add(tb);
                }
                TextBox tbB = CreateInputBox();
                tbB.Tag = $"{r}_B";
                cells[$"{r}_B"] = tbB;
                Grid.SetRow(tbB, r + 1);
                Grid.SetColumn(tbB, numVars + 1);
                GridContainer.Children.Add(tbB);
            }

            AddHeader("Z (Прибыль)", numConstraints + 1, 0, Brushes.DarkGreen);
            for (int c = 0; c < numVars; c++)
            {
                TextBox tb = CreateInputBox();
                tb.Tag = $"{numConstraints}_{c}";
                cells[$"{numConstraints}_{c}"] = tb;
                Grid.SetRow(tb, numConstraints + 1);
                Grid.SetColumn(tb, c + 1);
                GridContainer.Children.Add(tb);
            }

            if (numVars == 3 && numConstraints == 5)
                LoadExampleData();

            txtLog.Text = "Таблица готова. Введите данные и нажмите 'Решить'.";
        }

        private TextBox CreateInputBox()
        {
            return new TextBox
            {
                Margin = new Thickness(3),
                TextAlignment = TextAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center,
                Background = Brushes.WhiteSmoke,
                BorderBrush = Brushes.Gray,
                BorderThickness = new Thickness(1),
                FontSize = 14
            };
        }

        private void AddHeader(string text, int row, int col, Brush color = null)
        {
            TextBlock header = new TextBlock
            {
                Text = text,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center,
                FontWeight = FontWeights.Bold,
                Foreground = color ?? Brushes.Black
            };
            Grid.SetRow(header, row);
            Grid.SetColumn(header, col);
            GridContainer.Children.Add(header);
        }

        private void LoadExampleData()
        {
            SetCellValue(0, 0, "6"); SetCellValue(0, 1, "1"); SetCellValue(0, 2, "0"); SetCellValue(0, "B", "60");
            SetCellValue(1, 0, "3"); SetCellValue(1, 1, "0"); SetCellValue(1, 2, "4"); SetCellValue(1, "B", "80");
            SetCellValue(2, 0, "1"); SetCellValue(2, 1, "5"); SetCellValue(2, 2, "1"); SetCellValue(2, "B", "80");
            SetCellValue(3, 0, "0"); SetCellValue(3, 1, "3"); SetCellValue(3, 2, "4"); SetCellValue(3, "B", "50");
            SetCellValue(4, 0, "2"); SetCellValue(4, 1, "3"); SetCellValue(4, 2, "2"); SetCellValue(4, "B", "56");
            SetCellValue(5, 0, "6"); SetCellValue(5, 1, "5"); SetCellValue(5, 2, "7");
        }

        private void SetCellValue(int row, int col, string value)
        {
            string key = $"{row}_{col}";
            if (cells.ContainsKey(key)) cells[key].Text = value;
        }
        private void SetCellValue(int row, string colB, string value)
        {
            string key = $"{row}_{colB}";
            if (cells.ContainsKey(key)) cells[key].Text = value;
        }

        // РЕШЕНИЕ 
        private void btnSolve_Click(object sender, RoutedEventArgs e)
        {
            txtLog.Text = "--- Запуск Симплекс-метода ---\n";
            try
            {
                int numVars = cmbVars.SelectedIndex + 1;
                int numConstraints = cmbConstraints.SelectedIndex + 1;

                double[,] A = new double[numConstraints, numVars + numConstraints];
                double[] B = new double[numConstraints];
                double[] C = new double[numVars + numConstraints];

                for (int i = 0; i < numConstraints; i++)
                {
                    for (int j = 0; j < numVars; j++)
                    {
                        string txt = cells[$"{i}_{j}"].Text.Replace('.', ',');
                        if (!double.TryParse(txt, out A[i, j]))
                            throw new Exception($"Ошибка ввода: строка A{i + 1}, столбец x{j + 1}");
                    }
                    string txtB = cells[$"{i}_B"].Text.Replace('.', ',');
                    if (!double.TryParse(txtB, out B[i]))
                        throw new Exception($"Ошибка ввода: строка A{i + 1}, столбец B");

                    A[i, numVars + i] = 1;
                }

                for (int j = 0; j < numVars; j++)
                {
                    string txtC = cells[$"{numConstraints}_{j}"].Text.Replace('.', ',');
                    if (!double.TryParse(txtC, out C[j]))
                        throw new Exception($"Ошибка ввода: целевая функция, x{j + 1}");
                }

                bool isInteger = rbInteger.IsChecked == true;
                var result = SolveSimplex(A, B, C, numVars, numConstraints, isInteger);

                txtLog.AppendText("--- РЕЗУЛЬТАТ ---\n");
                if (result.Success)
                {
                    if (isInteger) txtLog.AppendText("Найдено ЦЕЛОЧИСЛЕННОЕ решение:\n\n");
                    else txtLog.AppendText("Найдено НЕПРЕРЫВНОЕ (дробное) решение:\n\n");

                    for (int i = 0; i < numVars; i++)
                    {
                        string val = result.X[i] % 1 == 0 ? result.X[i].ToString("F0") : result.X[i].ToString("F3");
                        txtLog.AppendText($"x{i + 1} = {val}\n");
                    }
                    txtLog.AppendText($"\nМаксимальная прибыль Z = {result.MaxZ:F3}\n");
                }
                else
                {
                    txtLog.AppendText("Решение не найдено: " + result.Message);
                }
            }
            catch (Exception ex)
            {
                txtLog.AppendText("Ошибка: " + ex.Message);
            }
        }

        private class SimplexResult
        {
            public bool Success { get; set; }
            public double[] X { get; set; }
            public double MaxZ { get; set; }
            public string Message { get; set; }
        }

        private SimplexResult SolveSimplex(double[,] A, double[] B, double[] C, int numVars, int numConstraints, bool isInteger)
        {
            double[] Z = new double[C.Length];
            for (int i = 0; i < C.Length; i++) Z[i] = -C[i];

            int[] basis = new int[numConstraints];
            for (int i = 0; i < numConstraints; i++) basis[i] = numVars + i;

            int iterations = 0;
            while (iterations < 100)
            {
                int pivotCol = -1;
                double minZ = -1e-6;
                for (int j = 0; j < Z.Length; j++)
                {
                    if (Z[j] < minZ) { minZ = Z[j]; pivotCol = j; }
                }

                if (pivotCol == -1) break;

                int pivotRow = -1;
                double minRatio = double.MaxValue;
                for (int i = 0; i < numConstraints; i++)
                {
                    if (A[i, pivotCol] > 1e-6)
                    {
                        double ratio = B[i] / A[i, pivotCol];
                        if (ratio < minRatio) { minRatio = ratio; pivotRow = i; }
                    }
                }

                if (pivotRow == -1) return new SimplexResult { Success = false, Message = "Задача не ограничена." };

                double pivotElement = A[pivotRow, pivotCol];
                for (int j = 0; j < A.GetLength(1); j++) A[pivotRow, j] /= pivotElement;
                B[pivotRow] /= pivotElement;

                for (int i = 0; i < numConstraints; i++)
                {
                    if (i != pivotRow)
                    {
                        double factor = A[i, pivotCol];
                        for (int j = 0; j < A.GetLength(1); j++) A[i, j] -= factor * A[pivotRow, j];
                        B[i] -= factor * B[pivotRow];
                    }
                }

                double zFactor = Z[pivotCol];
                for (int j = 0; j < Z.Length; j++) Z[j] -= zFactor * A[pivotRow, j];

                basis[pivotRow] = pivotCol;
                iterations++;
            }

            double[] X = new double[numVars];
            for (int i = 0; i < numConstraints; i++)
            {
                if (basis[i] < numVars)
                {
                    double val = B[i];
                    if (isInteger) val = Math.Floor(val + 1e-7);
                    X[basis[i]] = val;
                }
            }

            double maxZ = 0;
            for (int i = 0; i < numVars; i++) maxZ += X[i] * C[i];

            return new SimplexResult { Success = true, X = X, MaxZ = maxZ };
        }

        // ОЧИСТКА 
        private void btnClear_Click(object sender, RoutedEventArgs e)
        {
            foreach (var tb in cells.Values) tb.Text = "";
            txtLog.Text = "Поля очищены.";
        }

        // ЭКСПОРТ В EXCEL 
        private void btnSave_Click(object sender, RoutedEventArgs e)
        {
            var sfd = new Microsoft.Win32.SaveFileDialog { Filter = "Excel Files (*.xlsx)|*.xlsx", Title = "Выгрузить в Excel" };
            if (sfd.ShowDialog() == true)
            {
                try
                {
                    int numVars = cmbVars.SelectedIndex + 1;
                    int numConstraints = cmbConstraints.SelectedIndex + 1;

                    using (var workbook = new XLWorkbook())
                    {
                        var ws = workbook.Worksheets.Add("Решение");

                        ws.Cell(1, 1).Value = "Переменные";
                        for (int j = 0; j < numVars; j++) ws.Cell(1, j + 2).Value = $"x{j + 1}";
                        ws.Cell(1, numVars + 2).Value = "Запас (B)";

                        var headerRange = ws.Range(1, 1, 1, numVars + 2);
                        headerRange.Style.Font.Bold = true;
                        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                        headerRange.Style.Fill.BackgroundColor = XLColor.LightGray;

                        for (int i = 0; i < numConstraints; i++)
                        {
                            ws.Cell(i + 2, 1).Value = $"A{i + 1}";
                            ws.Cell(i + 2, 1).Style.Font.Bold = true;

                            for (int j = 0; j < numVars; j++)
                            {
                                if (double.TryParse(cells[$"{i}_{j}"].Text, out double val)) ws.Cell(i + 2, j + 2).Value = val;
                                else ws.Cell(i + 2, j + 2).Value = 0;
                            }
                            if (double.TryParse(cells[$"{i}_B"].Text, out double valB)) ws.Cell(i + 2, numVars + 2).Value = valB;
                            else ws.Cell(i + 2, numVars + 2).Value = 0;
                        }

                        int zRow = numConstraints + 2;
                        ws.Cell(zRow, 1).Value = "Z (Прибыль)";
                        ws.Cell(zRow, 1).Style.Font.Bold = true;
                        ws.Cell(zRow, 1).Style.Font.FontColor = XLColor.DarkGreen;

                        for (int j = 0; j < numVars; j++)
                        {
                            if (double.TryParse(cells[$"{numConstraints}_{j}"].Text, out double valC)) ws.Cell(zRow, j + 2).Value = valC;
                            else ws.Cell(zRow, j + 2).Value = 0;
                        }

                        var dataRange = ws.Range(1, 1, zRow, numVars + 2);
                        dataRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                        dataRange.Style.Border.OutsideBorder = XLBorderStyleValues.Medium;

                        int resRow = zRow + 2;
                        ws.Cell(resRow, 1).Value = "РЕЗУЛЬТАТЫ РАСЧЕТА";
                        ws.Cell(resRow, 1).Style.Font.Bold = true;
                        ws.Cell(resRow, 1).Style.Font.FontSize = 14;

                        string[] logLines = txtLog.Text.Split('\n');
                        for (int i = 0; i < logLines.Length; i++)
                        {
                            ws.Cell(resRow + 1 + i, 1).Value = logLines[i];
                        }

                        ws.Columns().AdjustToContents();
                        workbook.SaveAs(sfd.FileName);
                    }

                    txtLog.AppendText($"\n Данные и решение успешно выгружены в файл: {sfd.FileName}");
                    MessageBox.Show("Файл Excel успешно сохранен!", "Экспорт", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка при экспорте: " + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }
        //

        // ИМПОРТ ИЗ EXCEL (Умное считывание в любом месте листа) 
        private void btnLoad_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new Microsoft.Win32.OpenFileDialog { Filter = "Excel Files (*.xlsx)|*.xlsx", Title = "Загрузить из Excel" };
            if (ofd.ShowDialog() == true)
            {
                try
                {
                    using (var workbook = new XLWorkbook(ofd.FileName))
                    {
                        var ws = workbook.Worksheet(1);

                        // 1. Ищем координаты шапки таблицы (ячейку со словом "Переменные" или "x1")
                        int headerRow = -1;
                        int headerCol = -1;
                        bool found = false;

                        // Сканируем первые 50 строк и 20 столбцов (на случай если таблица далеко)
                        for (int r = 1; r <= 50; r++)
                        {
                            for (int c = 1; c <= 20; c++)
                            {
                                string cellText = ws.Cell(r, c).GetString().Trim().ToLower();
                                if (cellText.Contains("переменн") || cellText == "x1")
                                {
                                    headerRow = r;
                                    headerCol = c;
                                    found = true;
                                    break;
                                }
                            }
                            if (found) break;
                        }

                        if (!found)
                        {
                            MessageBox.Show("Не удалось найти таблицу. Убедитесь, что в таблице есть заголовок 'Переменные' или 'x1'.", "Ошибка импорта");
                            return;
                        }

                        // 2. Определяем количество переменных (x1, x2, x3...)
                        // Идем вправо от найденного заголовка, пока не встретим "Запас" или "B"
                        int numVars = 0;
                        int currentCol = headerCol + 1; // Начинаем со следующего столбца после "Переменные"

                        while (currentCol <= headerCol + 20)
                        {
                            string colHeader = ws.Cell(headerRow, currentCol).GetString().Trim().ToLower();

                            // Если пусто или это уже "Запас" - останавливаемся
                            if (string.IsNullOrEmpty(colHeader) || colHeader.Contains("запас") || colHeader == "b")
                                break;

                            // Если это x1, x2, x3...
                            if (colHeader.StartsWith("x"))
                            {
                                numVars++;
                                currentCol++;
                            }
                            else
                            {
                                // Если встретили что-то непонятное, прерываемся
                                break;
                            }
                        }

                        if (numVars == 0)
                        {
                            MessageBox.Show("Не удалось определить количество переменных (x1, x2...).", "Ошибка");
                            return;
                        }

                        // Столбец B находится сразу после переменных
                        int bCol = headerCol + numVars + 1;

                        // 3. Определяем количество ограничений
                        // Идем вниз от шапки, считая строки A1, A2..., пока не наткнемся на Z или пустоту
                        int numConstraints = 0;
                        int currentRow = headerRow + 1;

                        while (currentRow <= headerRow + 30) // Ограничим поиск 30 строками
                        {
                            string rowHeader = ws.Cell(currentRow, headerCol).GetString().Trim().ToLower();

                            // Если пустая, или начинается на "z", или "прибыль", или "результат" - останавливаемся
                            if (string.IsNullOrEmpty(rowHeader) || rowHeader.StartsWith("z") || rowHeader.Contains("прибыль") || rowHeader.Contains("результат"))
                                break;

                            // Если строка начинается на "a" (A1, A2...), значит это ограничение
                            if (rowHeader.StartsWith("a") || char.IsDigit(rowHeader[0]))
                            {
                                numConstraints++;
                                currentRow++;
                            }
                            else
                            {
                                break;
                            }
                        }

                        if (numConstraints == 0) numConstraints = 1;

                        // 4. Проверка лимитов ComboBox (у вас максимум 5 переменных и 6 ограничений)
                        if (numVars > 5 || numConstraints > 6)
                        {
                            MessageBox.Show($"В файле найдено {numVars} переменных и {numConstraints} ограничений.\nПрограмма поддерживает максимум 5 переменных и 6 ограничений.", "Слишком большая таблица");
                            return;
                        }

                        // 5. Устанавливаем настройки и перестраиваем таблицу
                        cmbVars.SelectedIndex = numVars - 1;
                        cmbConstraints.SelectedIndex = numConstraints - 1;
                        CreateDynamicGrid();

                        // 6. Заполняем ограничения
                        for (int r = 0; r < numConstraints; r++)
                        {
                            int excelRow = headerRow + 1 + r;

                            for (int c = 0; c < numVars; c++)
                            {
                                // Читаем коэффициенты
                                var val = ws.Cell(excelRow, headerCol + 1 + c).Value;
                                cells[$"{r}_{c}"].Text = val.ToString();
                            }

                            // Читаем значение B
                            var valB = ws.Cell(excelRow, bCol).Value;
                            cells[$"{r}_B"].Text = valB.ToString();
                        }

                        // 7. Заполняем целевую функцию (Z)
                        int zRowExcel = headerRow + numConstraints + 1;

                        // Проверяем, что нашли Z
                        if (ws.Cell(zRowExcel, headerCol).GetString().Trim().ToLower().StartsWith("z") ||
                            ws.Cell(zRowExcel, headerCol).GetString().Trim().ToLower().Contains("прибыль"))
                        {
                            for (int c = 0; c < numVars; c++)
                            {
                                var valC = ws.Cell(zRowExcel, headerCol + 1 + c).Value;
                                cells[$"{numConstraints}_{c}"].Text = valC.ToString();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Предупреждение: строка Z не найдена сразу под ограничениями. Проверьте данные.", "Внимание");
                        }

                        txtLog.Text = $"Данные успешно загружены.\nНайдено переменных: {numVars}\nНайдено ограничений: {numConstraints}\nТаблица была в ячейке: {ws.Cell(headerRow, headerCol).Address}";
                        MessageBox.Show("Данные успешно загружены!", "Импорт", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка при загрузке файла. Убедитесь, что файл не открыт в другой программе.\n\n" + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }
    }
}
