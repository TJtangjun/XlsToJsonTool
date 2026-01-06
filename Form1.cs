using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using ClosedXML.Excel;

namespace XlsToJsonTool
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void btnBrowse_Click(object sender, EventArgs e)
        {
            using var dialog = new OpenFileDialog
            {
                Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                Title = "选择要转换的 XLSX 文件",
                CheckFileExists = true,
                Multiselect = false
            };

            if (dialog.ShowDialog(this) == DialogResult.OK)
            {
                txtXlsxPath.Text = dialog.FileName;
                lblStatus.Text = "状态：已选择文件，等待转换";
            }
        }

        private async void btnConvert_Click(object sender, EventArgs e)
        {
            // WinForms 事件里用 async void 是常见做法；这里主要是为了避免 UI 卡死。
            try
            {
                btnConvert.Enabled = false;
                btnBrowse.Enabled = false;
                lblStatus.Text = "状态：正在转换...";

                var xlsxPath = txtXlsxPath.Text.Trim();
                if (string.IsNullOrWhiteSpace(xlsxPath) || !File.Exists(xlsxPath))
                {
                    MessageBox.Show(this, "请先选择一个有效的 .xlsx 文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // 列范围支持：A / 1 这种格式
                var startColText = txtStartCol.Text.Trim();
                var endColText = txtEndCol.Text.Trim();
                var writeIndented = chkWriteIndented.Checked;

                int startCol = ParseExcelColumn(startColText);
                int endCol = ParseExcelColumn(endColText);
                if (startCol <= 0 || endCol <= 0)
                {
                    MessageBox.Show(this, "列范围格式不正确：请输入 A、B、AA 或 1、2、27 等。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (startCol > endCol)
                {
                    // 用户可能输入了反过来的范围，这里自动纠正，减少使用门槛。
                    (startCol, endCol) = (endCol, startCol);
                }

                var jsonPath = Path.ChangeExtension(xlsxPath, ".json");

                // IO/CPU 稍重，放到后台线程，避免界面卡顿
                var result = await Task.Run(() => ConvertXlsxToJson(xlsxPath, startCol, endCol, writeIndented));

                // UTF-8 输出（无 BOM）。如果你希望带 BOM，改为 new UTF8Encoding(true)
                File.WriteAllText(jsonPath, result, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

                lblStatus.Text = $"状态：完成，已生成 {jsonPath}";
                MessageBox.Show(this, $"转换完成！\r\n已生成：{jsonPath}", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                lblStatus.Text = "状态：失败";
                MessageBox.Show(this, $"转换失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnConvert.Enabled = true;
                btnBrowse.Enabled = true;
            }
        }

        private static string ConvertXlsxToJson(string xlsxPath, int startCol, int endCol, bool writeIndented)
        {
            using var workbook = new XLWorkbook(xlsxPath);
            var worksheet = workbook.Worksheets.FirstOrDefault()
                ?? throw new InvalidOperationException("工作簿中没有任何工作表。");

            // 第一行作为字段名（header）
            var headers = new List<string>();
            for (int col = startCol; col <= endCol; col++)
            {
                var header = worksheet.Cell(1, col).GetValue<string>().Trim();
                if (string.IsNullOrWhiteSpace(header))
                {
                    // 关键约定：字段名不能为空，否则 JSON key 会不好处理
                    header = $"Column{col}";
                }
                headers.Add(header);
            }

            var rows = new List<Dictionary<string, string?>>();

            // 从第二行开始读取数据，直到遇到“选定列范围内整行都为空”的第一行就停止
            int row = 2;
            while (true)
            {
                bool isEmptyRow = true;
                var obj = new Dictionary<string, string?>(StringComparer.Ordinal);

                for (int col = startCol; col <= endCol; col++)
                {
                    var key = headers[col - startCol];
                    var value = worksheet.Cell(row, col).GetValue<string>();

                    // 这里用 Trim 判断空：空格/制表符也视为“空”
                    if (!string.IsNullOrWhiteSpace(value))
                    {
                        isEmptyRow = false;
                        obj[key] = value;
                    }
                    else
                    {
                        obj[key] = null;
                    }
                }

                if (isEmptyRow)
                {
                    break;
                }

                rows.Add(obj);
                row++;
            }

            // JSON 输出格式处理
            var encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping;

            if (writeIndented)
            {
                // 标准缩进：成员内部也会换行
                var options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Encoder = encoder
                };
                return JsonSerializer.Serialize(rows, options);
            }
            else
            {
                // 每一行 Excel 对应 JSON 数组中的一行（成员内部不换行）
                var options = new JsonSerializerOptions
                {
                    WriteIndented = false,
                    Encoder = encoder
                };

                var sb = new StringBuilder();
                sb.AppendLine("[");
                for (int i = 0; i < rows.Count; i++)
                {
                    var jsonRow = JsonSerializer.Serialize(rows[i], options);
                    sb.Append("    ").Append(jsonRow);
                    if (i < rows.Count - 1)
                    {
                        sb.Append(",");
                    }
                    sb.AppendLine();
                }
                sb.Append("]");
                return sb.ToString();
            }
        }

        private static int ParseExcelColumn(string text)
        {
            // 支持：
            // - 列字母：A, B, Z, AA, AB ...
            // - 数字列：1, 2, 27 ...
            if (string.IsNullOrWhiteSpace(text))
            {
                return -1;
            }

            // 先尝试数字
            if (int.TryParse(text, out int colNum))
            {
                return colNum > 0 ? colNum : -1;
            }

            // 再尝试字母（忽略大小写与空格）
            text = new string(text.Trim().ToUpperInvariant().Where(char.IsLetter).ToArray());
            if (text.Length == 0)
            {
                return -1;
            }

            int col = 0;
            foreach (char ch in text)
            {
                if (ch < 'A' || ch > 'Z')
                {
                    return -1;
                }
                col = col * 26 + (ch - 'A' + 1);
            }

            return col;
        }
    }
}
