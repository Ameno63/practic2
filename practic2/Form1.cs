using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocColor = DocumentFormat.OpenXml.Wordprocessing.Color;
using DocFontSize = DocumentFormat.OpenXml.Wordprocessing.FontSize;
using SysFont = System.Drawing.Font;
using SysColor = System.Drawing.Color;

namespace practic2
{
    public partial class Form1 : Form
    {
        private TextBox txtFilePath;
        private Button btnBrowse;
        private Button btnProcess;
        private Button btnCreateWord;
        private Label lblStatus;
        private ProgressBar progressBar;
        private Label lblFileInfo;
        private ComboBox cmbTimeType;
        private string currentExcelPath = "";
        private DateTime currentDate = DateTime.Now;

        public Form1()
        {
            InitializeComponent();
            CreateControls();
        }

        private void CreateControls()
        {
            this.Text = "Сводная (EPPlus+OpenXml) - обработка файлов zstock";
            this.Size = new Size(700, 480);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = SysColor.WhiteSmoke;
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;

            Label lblTitle = new Label()
            {
                Text = "Программа 'Сводная' (EPPlus + OpenXml)",
                Font = new SysFont("Segoe UI", 18, FontStyle.Bold),
                Location = new Point(20, 20),
                Size = new Size(450, 40),
                ForeColor = SysColor.DarkBlue
            };
            this.Controls.Add(lblTitle);

            Label lblSubtitle = new Label()
            {
                Text = "Создание файлов Excel и Word из zstock.xlsx",
                Font = new SysFont("Segoe UI", 10),
                Location = new Point(22, 60),
                Size = new Size(450, 25),
                ForeColor = SysColor.Gray
            };
            this.Controls.Add(lblSubtitle);

            Label lblFile = new Label()
            {
                Text = "Файл zstock.xlsx:",
                Font = new SysFont("Segoe UI", 10, FontStyle.Bold),
                Location = new Point(20, 105),
                Size = new Size(120, 25),
                ForeColor = SysColor.Black
            };
            this.Controls.Add(lblFile);

            txtFilePath = new TextBox()
            {
                Location = new Point(150, 105),
                Size = new Size(380, 23),
                ReadOnly = true,
                BackColor = SysColor.White,
                Font = new SysFont("Segoe UI", 9)
            };
            this.Controls.Add(txtFilePath);

            btnBrowse = new Button()
            {
                Text = "Обзор...",
                Location = new Point(540, 104),
                Size = new Size(100, 27),
                BackColor = SysColor.LightGray,
                FlatStyle = FlatStyle.Flat
            };
            btnBrowse.Click += BtnBrowse_Click;
            this.Controls.Add(btnBrowse);

            lblFileInfo = new Label()
            {
                Text = "Файл не выбран",
                Location = new Point(150, 135),
                Size = new Size(450, 25),
                Font = new SysFont("Segoe UI", 8),
                ForeColor = SysColor.Gray
            };
            this.Controls.Add(lblFileInfo);

            Label lblTime = new Label()
            {
                Text = "Время отчёта:",
                Font = new SysFont("Segoe UI", 10, FontStyle.Bold),
                Location = new Point(20, 170),
                Size = new Size(120, 25),
                ForeColor = SysColor.Black
            };
            this.Controls.Add(lblTime);

            cmbTimeType = new ComboBox()
            {
                Location = new Point(150, 170),
                Size = new Size(150, 25),
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new SysFont("Segoe UI", 9)
            };
            cmbTimeType.Items.AddRange(new string[] { "НА УТРО (7:00)", "НА ВЕЧЕР (16:00)" });
            cmbTimeType.SelectedIndex = 0;
            this.Controls.Add(cmbTimeType);

            Panel line = new Panel()
            {
                Location = new Point(20, 210),
                Size = new Size(620, 1),
                BackColor = SysColor.LightGray
            };
            this.Controls.Add(line);

            btnProcess = new Button()
            {
                Text = "📊  Создать файл Excel  📊",
                Location = new Point(20, 230),
                Size = new Size(290, 45),
                BackColor = SysColor.FromArgb(0, 128, 0),
                ForeColor = SysColor.White,
                FlatStyle = FlatStyle.Flat,
                Font = new SysFont("Segoe UI", 11, FontStyle.Bold),
                Enabled = false
            };
            btnProcess.Click += BtnProcess_Click;
            this.Controls.Add(btnProcess);

            btnCreateWord = new Button()
            {
                Text = "📝  Создать файл Word  📝",
                Location = new Point(320, 230),
                Size = new Size(290, 45),
                BackColor = SysColor.FromArgb(0, 102, 204),
                ForeColor = SysColor.White,
                FlatStyle = FlatStyle.Flat,
                Font = new SysFont("Segoe UI", 11, FontStyle.Bold),
                Enabled = false
            };
            btnCreateWord.Click += BtnCreateWord_Click;
            this.Controls.Add(btnCreateWord);

            progressBar = new ProgressBar()
            {
                Location = new Point(20, 290),
                Size = new Size(620, 25),
                Style = ProgressBarStyle.Marquee,
                Visible = false
            };
            this.Controls.Add(progressBar);

            lblStatus = new Label()
            {
                Text = "Готов к работе. Выберите файл zstock.xlsx",
                Location = new Point(20, 330),
                Size = new Size(620, 40),
                Font = new SysFont("Segoe UI", 9),
                ForeColor = SysColor.DarkGreen
            };
            this.Controls.Add(lblStatus);

            Label lblHelp = new Label()
            {
                Text = "Инструкция: выберите файл zstock.xlsx → укажите время отчёта → создайте Excel, затем Word",
                Location = new Point(20, 380),
                Size = new Size(650, 25),
                Font = new SysFont("Segoe UI", 8),
                ForeColor = SysColor.Gray
            };
            this.Controls.Add(lblHelp);
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*";
                openFileDialog.FilterIndex = 1;
                openFileDialog.Title = "Выберите файл zstock.xlsx";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    txtFilePath.Text = openFileDialog.FileName;
                    lblFileInfo.Text = $"Выбран файл: {Path.GetFileName(openFileDialog.FileName)}";
                    lblFileInfo.ForeColor = SysColor.DarkGreen;
                    btnProcess.Enabled = true;
                    btnCreateWord.Enabled = true;
                    lblStatus.Text = "Файл выбран. Нажмите 'Создать файл Excel' для обработки.";
                    lblStatus.ForeColor = SysColor.Blue;
                }
            }
        }

        private async void BtnProcess_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtFilePath.Text) || !File.Exists(txtFilePath.Text))
            {
                MessageBox.Show("Пожалуйста, выберите корректный файл zstock.xlsx", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            btnProcess.Enabled = false;
            btnCreateWord.Enabled = false;
            btnBrowse.Enabled = false;
            progressBar.Visible = true;
            lblStatus.Text = "Обработка файла... Пожалуйста, подождите.";
            lblStatus.ForeColor = SysColor.Orange;

            try
            {
                await System.Threading.Tasks.Task.Run(() => ProcessFile(txtFilePath.Text));
                lblStatus.Text = $"✅ Готово! Файл Excel создан: {currentExcelPath}";
                lblStatus.ForeColor = SysColor.DarkGreen;

                MessageBox.Show($"Файл Excel успешно создан!\n\nПуть: {Path.Combine(Path.GetDirectoryName(txtFilePath.Text), currentExcelPath)}", "Успех",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                lblStatus.Text = $"❌ Ошибка: {ex.Message}";
                lblStatus.ForeColor = SysColor.Red;
                MessageBox.Show($"Ошибка при обработке файла:\n\n{ex.Message}", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnProcess.Enabled = true;
                btnCreateWord.Enabled = true;
                btnBrowse.Enabled = true;
                progressBar.Visible = false;
            }
        }

        private async void BtnCreateWord_Click(object sender, EventArgs e)
        {
            string excelFullPath = Path.Combine(Path.GetDirectoryName(txtFilePath.Text), currentExcelPath);

            if (string.IsNullOrEmpty(currentExcelPath) || !File.Exists(excelFullPath))
            {
                MessageBox.Show("Сначала создайте Excel-файл! Нажмите 'Создать файл Excel'.", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            btnProcess.Enabled = false;
            btnCreateWord.Enabled = false;
            btnBrowse.Enabled = false;
            progressBar.Visible = true;
            lblStatus.Text = "Создание Word-отчёта... Пожалуйста, подождите.";
            lblStatus.ForeColor = SysColor.Orange;

            try
            {
                await System.Threading.Tasks.Task.Run(() => CreateWordReport(excelFullPath));

                string fileTimeType = cmbTimeType.SelectedItem.ToString().Contains("УТРО") ? "(НА УТРО)" : "";
                string wordFileName = $"Остаток КПП {fileTimeType} {currentDate:dd.MM.yyyyг.} на складе ПДО.docx";
                string outputPath = Path.Combine(Path.GetDirectoryName(txtFilePath.Text), wordFileName);

                lblStatus.Text = $"✅ Готово! Word-файл создан: {outputPath}";
                lblStatus.ForeColor = SysColor.DarkGreen;

                MessageBox.Show($"Word-отчёт успешно создан!\n\nПуть: {outputPath}", "Успех",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                lblStatus.Text = $"❌ Ошибка: {ex.Message}";
                lblStatus.ForeColor = SysColor.Red;
                MessageBox.Show($"Ошибка при создании Word-отчёта:\n\n{ex.Message}", "Ошибка",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnProcess.Enabled = true;
                btnCreateWord.Enabled = true;
                btnBrowse.Enabled = true;
                progressBar.Visible = false;
            }
        }

        private void ProcessFile(string zstockPath)
        {
            var stockDict = new Dictionary<string, StockData>();

            using (var package = new ExcelPackage(new FileInfo(zstockPath)))
            {
                var worksheet = package.Workbook.Worksheets[1];
                int lastRow = worksheet.Dimension?.Rows ?? 0;

                if (lastRow < 2)
                {
                    throw new Exception("Файл zstock пуст или имеет неверный формат.");
                }

                for (int row = 2; row <= lastRow; row++)
                {
                    string material = worksheet.Cells[row, 3]?.Text?.Trim();
                    if (string.IsNullOrEmpty(material)) continue;

                    string plant = worksheet.Cells[row, 1]?.Text?.Trim();
                    string store = worksheet.Cells[row, 2]?.Text?.Trim();
                    if (string.IsNullOrEmpty(plant) || string.IsNullOrEmpty(store)) continue;

                    string rawStockCode = plant + store;
                    string cleanStockCode = ConvertStockCode(rawStockCode);

                    string qtyText = worksheet.Cells[row, 5]?.Text?.Trim();
                    double qty;
                    if (!double.TryParse(qtyText, out qty) || qty == 0) continue;

                    string txtVidZap = worksheet.Cells[row, 10]?.Text?.Trim();
                    string vidZapCode = GetVidZapCode(txtVidZap);
                    string krText = worksheet.Cells[row, 4]?.Text?.Trim();
                    string baseEI = worksheet.Cells[row, 6]?.Text?.Trim();

                    string key = $"{material}|{vidZapCode}|{cleanStockCode}";

                    if (stockDict.ContainsKey(key))
                    {
                        stockDict[key].Qty += qty;
                    }
                    else
                    {
                        stockDict[key] = new StockData
                        {
                            Qty = qty,
                            TxtVidZap = txtVidZap,
                            KrText = krText,
                            BaseEI = string.IsNullOrEmpty(baseEI) ? "ШТ" : baseEI
                        };
                    }
                }
            }

            if (stockDict.Count == 0)
            {
                throw new Exception("Нет данных в файле zstock!");
            }

            var uniqueMaterials = new Dictionary<string, UniqueMaterialData>();
            foreach (var kvp in stockDict)
            {
                var parts = kvp.Key.Split('|');
                string material = parts[0];
                string vidCode = parts[1];
                string comboKey = $"{material}|{vidCode}";

                if (!uniqueMaterials.ContainsKey(comboKey))
                {
                    uniqueMaterials[comboKey] = new UniqueMaterialData
                    {
                        Material = material,
                        VidZapCode = vidCode,
                        TxtVidZap = kvp.Value.TxtVidZap,
                        KrText = kvp.Value.KrText,
                        BaseEI = kvp.Value.BaseEI
                    };
                }
            }

            string[] colHeaders = { "540419", "543902", "54Z419", "541994", "600016", "602977" };

            string timeType = cmbTimeType.SelectedItem.ToString().Contains("УТРО") ? "(НА УТРО)" : "";
            currentExcelPath = $"Остаток КПП {timeType} {currentDate:dd.MM.yyyyг.}.xlsx";
            string outputPath = Path.Combine(Path.GetDirectoryName(zstockPath), currentExcelPath);

            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("Сводная по точному коду");

                ws.Cells.Style.Font.Name = "Calibri";
                ws.Cells.Style.Font.Size = 11;
                ws.Cells.Style.Font.Bold = false;

                ws.Cells[1, 1].Value = "Материал";
                ws.Cells[1, 2].Value = "КрТекстМатериала";
                ws.Cells[1, 3].Value = "Базовая ЕИ";
                ws.Cells[1, 4].Value = "Остатки";
                ws.Cells[1, 5].Value = "Общий итог";
                ws.Cells[1, 6].Value = "Вид запаса";
                ws.Cells[1, 7].Value = "ТкстВидЗап";
                for (int i = 0; i < colHeaders.Length; i++)
                {
                    ws.Cells[1, 8 + i].Value = colHeaders[i];
                }

                ws.Column(6).Style.Numberformat.Format = "@";

                using (var range = ws.Cells[1, 1, 1, 13])
                {
                    range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(200, 200, 200));
                }

                int currentRow = 2;
                foreach (var um in uniqueMaterials.Values)
                {
                    ws.Cells[currentRow, 1].Value = um.Material;
                    ws.Cells[currentRow, 1].Style.Numberformat.Format = "@";
                    ws.Cells[currentRow, 2].Value = um.KrText;
                    ws.Cells[currentRow, 3].Value = um.BaseEI;
                    ws.Cells[currentRow, 6].Value = um.VidZapCode;
                    ws.Cells[currentRow, 6].Style.Numberformat.Format = "@";
                    ws.Cells[currentRow, 7].Value = um.TxtVidZap;

                    for (int colIdx = 0; colIdx < colHeaders.Length; colIdx++)
                    {
                        string searchKey = $"{um.Material}|{um.VidZapCode}|{colHeaders[colIdx]}";
                        double foundQty = stockDict.ContainsKey(searchKey) ? stockDict[searchKey].Qty : 0;
                        if (foundQty > 0)
                        {
                            ws.Cells[currentRow, 8 + colIdx].Value = foundQty;
                        }
                    }

                    ws.Cells[currentRow, 5].Formula = $"=SUM(H{currentRow}:M{currentRow})";

                    if (um.Material == "001540170005120D11")
                    {
                        using (var range = ws.Cells[currentRow, 1, currentRow, 13])
                        {
                            range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(189, 215, 238));
                        }
                    }
                    else if (um.Material == "001540170005120D21")
                    {
                        using (var range = ws.Cells[currentRow, 1, currentRow, 13])
                        {
                            range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(248, 203, 173));
                        }
                    }

                    currentRow++;
                }

                int lastDataRow = currentRow - 1;
                ws.Cells[currentRow, 5].Formula = $"=SUM(E2:E{lastDataRow})";

                for (int row = 1; row <= currentRow; row++)
                {
                    for (int col = 1; col <= 13; col++)
                    {
                        var cell = ws.Cells[row, col];
                        cell.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                        cell.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                        cell.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                        cell.Style.Border.Right.Style = ExcelBorderStyle.Thin;
                    }
                }

                ws.Cells[1, 1, currentRow, 13].AutoFitColumns();

                if (File.Exists(outputPath))
                {
                    File.Delete(outputPath);
                }

                package.SaveAs(new FileInfo(outputPath));
            }

            using (var savePackage = new ExcelPackage(new FileInfo(outputPath)))
            {
                var saveWs = savePackage.Workbook.Worksheets[1];
                saveWs.Column(4).Hidden = true;
                savePackage.Save();
            }
        }

        private void CreateWordReport(string excelPath)
        {
            var reportData = new Dictionary<string, double>();

            using (var package = new ExcelPackage(new FileInfo(excelPath)))
            {
                var worksheet = package.Workbook.Worksheets[1];
                int lastRow = worksheet.Dimension?.Rows ?? 0;

                for (int row = 2; row <= lastRow; row++)
                {
                    string fullMaterialCode = worksheet.Cells[row, 1]?.Text?.Trim();
                    if (string.IsNullOrEmpty(fullMaterialCode)) continue;
                    if (fullMaterialCode.StartsWith("SUM")) continue;

                    string vidZap = worksheet.Cells[row, 6]?.Text?.Trim();
                    if (vidZap != "01") continue;

                    double qty602977 = 0;
                    string qtyText = worksheet.Cells[row, 13]?.Text?.Trim();
                    double qty;
                    if (double.TryParse(qtyText, out qty))
                        qty602977 = qty;

                    if (qty602977 == 0) continue;

                    if (reportData.ContainsKey(fullMaterialCode))
                        reportData[fullMaterialCode] += qty602977;
                    else
                        reportData.Add(fullMaterialCode, qty602977);
                }
            }

            if (reportData.Count == 0)
            {
                throw new Exception("Нет данных для Word-отчёта");
            }

            var reportList = new List<WordReportItem>();
            double totalSum = 0;
            foreach (var item in reportData)
            {
                string shortCode = ConvertToShortCode(item.Key);
                reportList.Add(new WordReportItem
                {
                    FullCode = item.Key,
                    ShortCode = shortCode,
                    Quantity = item.Value
                });
                totalSum += item.Value;
            }

            string fileTimeType = cmbTimeType.SelectedItem.ToString().Contains("УТРО") ? "(НА УТРО)" : "";
            string wordFileName = $"Остаток КПП {fileTimeType} {currentDate:dd.MM.yyyyг.} на складе ПДО.docx";
            string outputPath = Path.Combine(Path.GetDirectoryName(excelPath), wordFileName);

            using (WordprocessingDocument wordDoc = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDoc.AddMainDocumentPart();
                mainPart.Document = new Document();
                Body body = mainPart.Document.AppendChild(new Body());

                Paragraph titlePara = new Paragraph();
                ParagraphProperties titleParaProps = new ParagraphProperties();
                titleParaProps.AppendChild(new Justification() { Val = JustificationValues.Left });
                titleParaProps.AppendChild(new Indentation() { Left = "720" });
                titlePara.AppendChild(titleParaProps);

                Run titleRun = new Run();
                RunProperties titleRunProps = new RunProperties();
                titleRunProps.AppendChild(new DocFontSize() { Val = "56" });
                titleRun.AppendChild(titleRunProps);
                titleRun.AppendChild(new Text("ОСТАТОК КПП НА СКЛАДЕ 2977"));
                titlePara.AppendChild(titleRun);
                body.AppendChild(titlePara);

                Paragraph datePara = new Paragraph();
                ParagraphProperties dateParaProps = new ParagraphProperties();
                dateParaProps.AppendChild(new Justification() { Val = JustificationValues.Left });
                datePara.AppendChild(dateParaProps);

                Run dateRun = new Run();
                RunProperties dateRunProps = new RunProperties();
                dateRunProps.AppendChild(new DocFontSize() { Val = "56" });
                dateRun.AppendChild(dateRunProps);
                dateRun.AppendChild(new Text($"{currentDate:dd.MM.yyyyг}"));
                datePara.AppendChild(dateRun);
                body.AppendChild(datePara);

                body.AppendChild(new Paragraph());

                Table table = new Table();

                TableProperties tblProp = new TableProperties();
                TableWidth tableWidth = new TableWidth() { Width = "8500", Type = TableWidthUnitValues.Dxa };
                tblProp.AppendChild(tableWidth);

                TableBorders tableBorders = new TableBorders();
                tableBorders.AppendChild(new TopBorder() { Val = BorderValues.Single, Size = 12 });
                tableBorders.AppendChild(new BottomBorder() { Val = BorderValues.Single, Size = 12 });
                tableBorders.AppendChild(new LeftBorder() { Val = BorderValues.Single, Size = 12 });
                tableBorders.AppendChild(new RightBorder() { Val = BorderValues.Single, Size = 12 });
                tableBorders.AppendChild(new InsideHorizontalBorder() { Val = BorderValues.Single, Size = 6 });
                tableBorders.AppendChild(new InsideVerticalBorder() { Val = BorderValues.Single, Size = 6 });
                tblProp.AppendChild(tableBorders);

                table.AppendChild(tblProp);

                TableGrid tableGrid = new TableGrid();
                tableGrid.AppendChild(new GridColumn() { Width = "3000" });
                tableGrid.AppendChild(new GridColumn() { Width = "2000" });
                tableGrid.AppendChild(new GridColumn() { Width = "3000" });
                table.AppendChild(tableGrid);

                TableRow headerRow = new TableRow();
                headerRow.AppendChild(CreateTableCell("КОД ИЗДЕЛИЯ", true, 11, "Calibri"));
                headerRow.AppendChild(CreateTableCell("КОЛ-ВО", true, 11, "Calibri"));
                headerRow.AppendChild(CreateTableCell("ПРИЧИНА ОСТАТКА", true, 11, "Calibri"));
                table.AppendChild(headerRow);

                foreach (var item in reportList)
                {
                    TableRow dataRow = new TableRow();
                    dataRow.AppendChild(CreateTableCell(item.ShortCode, true, 18, "Times New Roman"));
                    dataRow.AppendChild(CreateTableCell($"{item.Quantity} шт.", true, 18, "Calibri"));
                    dataRow.AppendChild(CreateTableCell("График открыт", true, 18, "Calibri"));
                    table.AppendChild(dataRow);
                }

                TableRow totalRow = new TableRow();

                Paragraph totalPara1 = new Paragraph();
                totalPara1.AppendChild(new ParagraphProperties(new Justification() { Val = JustificationValues.Center }));
                Run totalRun1 = new Run();
                RunProperties totalRunProps1 = new RunProperties();
                totalRunProps1.AppendChild(new Bold());
                totalRunProps1.AppendChild(new DocFontSize() { Val = "36" });
                totalRunProps1.AppendChild(new DocColor() { Val = "FF0000" });
                totalRun1.AppendChild(totalRunProps1);
                totalRun1.AppendChild(new Text("Итого:"));
                totalPara1.AppendChild(totalRun1);
                TableCell totalCell1 = new TableCell(totalPara1);

                Paragraph totalPara2 = new Paragraph();
                totalPara2.AppendChild(new ParagraphProperties(new Justification() { Val = JustificationValues.Center }));
                Run totalRun2 = new Run();
                RunProperties totalRunProps2 = new RunProperties();
                totalRunProps2.AppendChild(new Bold());
                totalRunProps2.AppendChild(new DocFontSize() { Val = "36" });
                totalRunProps2.AppendChild(new DocColor() { Val = "FF0000" });
                totalRun2.AppendChild(totalRunProps2);
                totalRun2.AppendChild(new Text($"{totalSum} шт."));
                totalPara2.AppendChild(totalRun2);
                TableCell totalCell2 = new TableCell(totalPara2);

                Paragraph totalPara3 = new Paragraph();
                totalPara3.AppendChild(new ParagraphProperties(new Justification() { Val = JustificationValues.Center }));
                TableCell totalCell3 = new TableCell(totalPara3);

                totalRow.AppendChild(totalCell1);
                totalRow.AppendChild(totalCell2);
                totalRow.AppendChild(totalCell3);
                table.AppendChild(totalRow);

                body.AppendChild(table);
            }
        }

        private TableCell CreateTableCell(string text, bool bold, int fontSize, string fontName)
        {
            Paragraph para = new Paragraph();
            ParagraphProperties paraProps = new ParagraphProperties();
            paraProps.AppendChild(new Justification() { Val = JustificationValues.Center });
            para.AppendChild(paraProps);

            Run run = new Run();
            RunProperties runProps = new RunProperties();
            if (bold)
            {
                runProps.AppendChild(new Bold());
            }
            runProps.AppendChild(new DocFontSize() { Val = (fontSize * 2).ToString() });
            run.AppendChild(runProps);
            run.AppendChild(new Text(text));
            para.AppendChild(run);

            TableCell cell = new TableCell();
            cell.Append(para);
            return cell;
        }

        private string ConvertToShortCode(string fullCode)
        {
            if (fullCode.Length < 18) return fullCode;

            string part1 = fullCode.Substring(2, 3);
            string part2 = fullCode.Substring(10, 3);
            string part3 = fullCode.Substring(15, 3);

            string part2Trimmed = part2.TrimStart('0');
            if (string.IsNullOrEmpty(part2Trimmed)) part2Trimmed = "0";
            string part2Final = part2Trimmed.PadLeft(3, '0');

            return $"{part1}-{part2Final}/{part3}";
        }

        static string ConvertStockCode(string rawCode)
        {
            var mapping = new Dictionary<string, string>
            {
                { "54000419", "540419" },
                { "54003902", "543902" },
                { "60000016", "600016" },
                { "5400Z419", "54Z419" },
                { "54001994", "541994" },
                { "60002977", "602977" }
            };

            if (mapping.ContainsKey(rawCode))
                return mapping[rawCode];

            if (rawCode.Length >= 6)
            {
                string plantPart = rawCode.Substring(0, 4);
                string storePart = rawCode.Substring(4);
                while (storePart.StartsWith("0") && storePart.Length > 1)
                    storePart = storePart.Substring(1);
                return plantPart + storePart;
            }

            return rawCode;
        }

        static string GetVidZapCode(string txtVidZap)
        {
            switch (txtVidZap)
            {
                case "Свободно-используемый": return "01";
                case "Запас на контроле качества": return "02";
                case "Перемещаемый запас": return "07";
                default: return "01";
            }
        }
    }

    class StockData
    {
        public double Qty { get; set; }
        public string TxtVidZap { get; set; }
        public string KrText { get; set; }
        public string BaseEI { get; set; }
    }

    class UniqueMaterialData
    {
        public string Material { get; set; }
        public string VidZapCode { get; set; }
        public string TxtVidZap { get; set; }
        public string KrText { get; set; }
        public string BaseEI { get; set; }
    }

    class WordReportItem
    {
        public string FullCode { get; set; }
        public string ShortCode { get; set; }
        public double Quantity { get; set; }
    }
}