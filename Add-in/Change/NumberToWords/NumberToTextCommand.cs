using ExcelTool2016.Change;
using ExcelTool2016.Commands;
using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.Change
{
    public sealed class NumberToTextCommand : ExcelCommandBase
    {
        private static NumberToTextForm openForm;
        private readonly Excel.Application app;

        public NumberToTextCommand(Excel.Application app)
        {
            this.app = app;
        }

        public void Execute()
        {
            try
            {
                if (openForm != null && !openForm.IsDisposed && openForm.Visible)
                {
                    openForm.Activate();
                    openForm.BringToFront();
                    return;
                }

                string initialValue = "";
                int selectedCount = 0;
                Excel.Range selection = null;

                try
                {
                    selection = app.Selection as Excel.Range;
                    if (selection != null)
                    {
                        selectedCount = selection.Cells.Count;

                        if (selectedCount == 1)
                        {
                            initialValue = FormatCellValueToInput(selection.Value2);
                        }
                        else if (selectedCount > 1)
                        {
                            foreach (Excel.Range c in selection.Cells)
                            {
                                try
                                {
                                    object v = c.Value2;
                                    string formatted = FormatCellValueToInput(v);
                                    if (!string.IsNullOrWhiteSpace(formatted))
                                    {
                                        initialValue = formatted;
                                        break;
                                    }
                                }
                                finally
                                {
                                    ReleaseCom(c);
                                }
                            }
                        }
                    }
                }
                catch { }
                finally
                {
                    ReleaseCom(selection);
                }

                openForm = new NumberToTextForm(app, initialValue, selectedCount);
                openForm.FormClosed += (s, e) => { openForm = null; };
                openForm.Show();
            }
            catch (Exception ex)
            {
                ShowError("Mở form đọc số", ex);
            }
        }

        internal static string FormatCellValueToInput(object val)
        {
            if (val == null) return "";
            if (val is double d)
            {
                return Convert.ToDecimal(d).ToString("0.##", CultureInfo.InvariantCulture);
            }
            if (val is decimal dec)
            {
                return dec.ToString("0.##", CultureInfo.InvariantCulture);
            }
            return val.ToString();
        }

        internal static void ReleaseCom(object comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                try { Marshal.ReleaseComObject(comObj); } catch { }
            }
        }
    }

    internal sealed class NumberToTextForm : Form
    {
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);
        private static readonly Color C_White = Color.White;
        private static readonly Color C_DangerFg = Color.FromArgb(185, 28, 28);

        private static readonly string ConfigDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelTool2016");

        private static readonly string PrefixConfigPath = Path.Combine(ConfigDir, "number_to_text_prefix.txt");
        private static readonly string SuffixTextConfigPath = Path.Combine(ConfigDir, "number_to_text_tail.txt");
        private static readonly string CurrencyConfigPath = Path.Combine(ConfigDir, "number_to_text_currency.txt");

        private readonly Excel.Application app;
        private readonly int initialSelectedCount;

        private TextBox txtPrefix;
        private TextBox txtTail;
        private TextBox txtInput;
        private TextBox txtOutput;
        private ComboBox cbSuffix;
        private CheckBox chkUseLinh;
        private Label statusLabel;
        private Timer statusTimer;
        private bool isInitializing;

        public NumberToTextForm(Excel.Application app, string initialValue, int selectedCount)
        {
            this.app = app;
            this.initialSelectedCount = selectedCount;
            isInitializing = true;

            Text = "Đọc Số Thành Chữ (Tiền tệ)";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(540, 515);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;

            var lblTitle = new Label
            {
                Text = "Chuyển Số Thành Chữ",
                Font = new Font("Segoe UI", 16F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(20, 15)
            };

            var lblSubTitle = new Label
            {
                Text = "Chuyển đổi số tiền thành chữ phục vụ kế toán, chuyển khoản.",
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(22, 50)
            };

            var lblPrefix = new Label
            {
                Text = "Cụm từ đầu:",
                Location = new Point(22, 78),
                AutoSize = true,
                ForeColor = C_Text
            };

            txtPrefix = new TextBox
            {
                Location = new Point(140, 75),
                Width = 352,
                Font = new Font("Segoe UI", 9.75F),
                Text = LoadTextSetting(PrefixConfigPath, "Bằng chữ: ")
            };
            txtPrefix.TextChanged += (s, e) =>
            {
                if (!isInitializing) SaveTextSetting(PrefixConfigPath, txtPrefix.Text);
                ConvertText();
            };

            var lblInput = new Label
            {
                Text = "Nhập số tiền (hoặc xem trước 1 ô):",
                Location = new Point(22, 112),
                AutoSize = true,
                ForeColor = C_Text
            };

            txtInput = new TextBox
            {
                Location = new Point(22, 137),
                Width = 380,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                Text = initialValue,
                TextAlign = HorizontalAlignment.Right
            };
            txtInput.TextChanged += (s, e) => ConvertText();

            var btnPickCell = new Button
            {
                Text = "Lấy ô",
                Location = new Point(410, 137),
                Width = 82,
                Height = 29,
                FlatStyle = FlatStyle.Flat,
                BackColor = C_SecondaryBg,
                ForeColor = C_SecondaryFg,
                Font = new Font("Segoe UI", 9F),
                Cursor = Cursors.Hand
            };
            btnPickCell.FlatAppearance.BorderSize = 0;
            btnPickCell.Click += (s, e) => PickCellFromExcel();

            var lblSuffix = new Label
            {
                Text = "Hậu tố tiền tệ:",
                Location = new Point(22, 178),
                AutoSize = true,
                ForeColor = C_Text
            };

            cbSuffix = new ComboBox
            {
                Location = new Point(140, 176),
                Width = 155,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9.75F)
            };
            cbSuffix.Items.AddRange(new object[]
            {
                "đồng chẵn",
                "đồng",
                "VNĐ",
                "Việt Nam đồng",
                "USD",
                "đô la Mỹ",
                "EUR",
                "euro",
                "JPY",
                "yên Nhật",
                "(Không có)"
            });

            string savedCurrency = LoadTextSetting(CurrencyConfigPath, "đồng chẵn");
            int savedIndex = cbSuffix.Items.IndexOf(savedCurrency);
            cbSuffix.SelectedIndex = savedIndex >= 0 ? savedIndex : 0;

            cbSuffix.SelectedIndexChanged += (s, e) =>
            {
                if (!isInitializing && cbSuffix.SelectedItem != null)
                {
                    SaveTextSetting(CurrencyConfigPath, cbSuffix.SelectedItem.ToString());
                }
                ConvertText();
            };

            chkUseLinh = new CheckBox
            {
                Text = "Đọc \"linh\" (thay vì \"lẻ\")",
                Location = new Point(310, 177),
                AutoSize = true,
                ForeColor = C_Text
            };
            chkUseLinh.CheckedChanged += (s, e) => ConvertText();

            var lblTail = new Label
            {
                Text = "Cụm từ đuôi:",
                Location = new Point(22, 214),
                AutoSize = true,
                ForeColor = C_Text
            };

            txtTail = new TextBox
            {
                Location = new Point(140, 211),
                Width = 352,
                Font = new Font("Segoe UI", 9.75F),
                Text = LoadTextSetting(SuffixTextConfigPath, "")
            };
            txtTail.TextChanged += (s, e) =>
            {
                if (!isInitializing) SaveTextSetting(SuffixTextConfigPath, txtTail.Text);
                ConvertText();
            };

            var lblOutput = new Label
            {
                Text = "Kết quả bằng chữ:",
                Location = new Point(22, 248),
                AutoSize = true,
                ForeColor = C_Text
            };

            txtOutput = new TextBox
            {
                Location = new Point(22, 273),
                Width = 470,
                Height = 85,
                Multiline = true,
                ReadOnly = true,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                BackColor = C_White,
                ForeColor = C_Primary,
                ScrollBars = ScrollBars.Vertical
            };

            var btnWrite = MakeFlatButton("Ghi vào ô bên cạnh", 170, C_Primary, C_White, C_PrimaryHover);
            btnWrite.Location = new Point(22, 378);
            btnWrite.Click += BtnWrite_Click;

            var btnCopy = MakeFlatButton("Copy", 100, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCopy.Location = new Point(202, 378);
            btnCopy.Click += BtnCopy_Click;

            var btnClose = MakeFlatButton("Đóng", 100, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnClose.Location = new Point(392, 378);
            btnClose.Click += (s, e) => Close();

            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 30,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(22, 0, 22, 0),
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted
            };
            statusTimer = new Timer { Interval = 4000 };
            statusTimer.Tick += (s, e) => { statusTimer.Stop(); statusLabel.Text = ""; };

            Controls.AddRange(new Control[] {
                lblTitle, lblSubTitle,
                lblPrefix, txtPrefix,
                lblInput, txtInput, btnPickCell,
                lblSuffix, cbSuffix, chkUseLinh,
                lblTail, txtTail,
                lblOutput, txtOutput,
                btnWrite, btnCopy, btnClose, statusLabel
            });

            FormClosing += (s, e) => SaveAllSettings();

            isInitializing = false;
            ConvertText();

            if (initialSelectedCount > 1)
            {
                SetStatus("Đang chọn " + initialSelectedCount + " ô — bấm \"Ghi vào ô bên cạnh\" sẽ ghi hàng loạt.");
            }
        }

        private static string LoadTextSetting(string path, string defaultValue)
        {
            try
            {
                if (File.Exists(path))
                {
                    return File.ReadAllText(path, Encoding.UTF8);
                }
            }
            catch { }

            return defaultValue;
        }

        private static void SaveTextSetting(string path, string value)
        {
            try
            {
                if (!Directory.Exists(ConfigDir))
                {
                    Directory.CreateDirectory(ConfigDir);
                }
                File.WriteAllText(path, value ?? "", Encoding.UTF8);
            }
            catch { }
        }

        private void SaveAllSettings()
        {
            SaveTextSetting(PrefixConfigPath, txtPrefix != null ? txtPrefix.Text : "");
            SaveTextSetting(SuffixTextConfigPath, txtTail != null ? txtTail.Text : "");
            if (cbSuffix != null && cbSuffix.SelectedItem != null)
            {
                SaveTextSetting(CurrencyConfigPath, cbSuffix.SelectedItem.ToString());
            }
        }

        private string BuildWordsFromDecimal(decimal money)
        {
            string prefix = txtPrefix != null ? txtPrefix.Text : "";
            string suffix = cbSuffix.SelectedItem != null ? cbSuffix.SelectedItem.ToString() : "";
            string tail = txtTail != null ? txtTail.Text : "";

            if (suffix == "(Không có)") suffix = "";

            bool useLinh = chkUseLinh != null && chkUseLinh.Checked;
            string words = NumberToWords.ConvertToText(money, false, useLinh);

            if (!string.IsNullOrEmpty(words))
            {
                words = char.ToUpper(words[0]) + words.Substring(1);
            }

            if (!string.IsNullOrEmpty(suffix))
            {
                words += " " + suffix;
            }

            return (prefix ?? "") + words + (tail ?? "");
        }

        private void ConvertText()
        {
            string input = txtInput.Text.Trim();
            if (string.IsNullOrEmpty(input))
            {
                txtOutput.Text = "";
                return;
            }

            try
            {
                decimal money;
                if (!TryParseMoneyInput(input, out money))
                {
                    txtOutput.Text = "Số không hợp lệ!";
                    return;
                }

                txtOutput.Text = BuildWordsFromDecimal(money);
            }
            catch
            {
                txtOutput.Text = "Lỗi chuyển đổi!";
            }
        }

        private static bool TryParseMoneyInput(string raw, out decimal result)
        {
            result = 0m;
            if (string.IsNullOrWhiteSpace(raw)) return false;

            string s = raw.Trim().Replace(" ", "");

            if (s.IndexOf('E') >= 0 || s.IndexOf('e') >= 0)
            {
                return decimal.TryParse(
                    s,
                    NumberStyles.Float,
                    CultureInfo.InvariantCulture,
                    out result);
            }

            int lastDot = s.LastIndexOf('.');
            int lastComma = s.LastIndexOf(',');

            if (lastDot >= 0 && lastComma >= 0)
            {
                if (lastComma > lastDot)
                {
                    s = s.Replace(".", "").Replace(',', '.');
                }
                else
                {
                    s = s.Replace(",", "");
                }
                return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out result);
            }

            if (lastComma >= 0)
            {
                int commaCount = CountChar(s, ',');
                if (commaCount == 1)
                {
                    int decimals = s.Length - lastComma - 1;
                    if (decimals > 0 && decimals <= 2)
                    {
                        s = s.Replace(',', '.');
                        return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out result);
                    }
                }
                s = s.Replace(",", "");
                return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out result);
            }

            if (lastDot >= 0)
            {
                int dotCount = CountChar(s, '.');
                if (dotCount == 1)
                {
                    int decimals = s.Length - lastDot - 1;
                    if (decimals > 0 && decimals <= 2)
                    {
                        return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out result);
                    }
                }
                s = s.Replace(".", "");
                return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out result);
            }

            return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out result);
        }

        private static int CountChar(string text, char target)
        {
            int count = 0;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] == target) count++;
            }
            return count;
        }

        private void PickCellFromExcel()
        {
            Excel.Range cell = null;
            try
            {
                this.TopMost = false;
                this.SendToBack();
                Application.DoEvents();
                System.Threading.Thread.Sleep(100);

                cell = this.app.InputBox(
                    "Chọn ô chứa số tiền cần đọc",
                    "Lấy dữ liệu từ Excel",
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null && cell.Value2 != null)
                {
                    txtInput.Text = NumberToTextCommand.FormatCellValueToInput(cell.Value2);

                    string format = cell.NumberFormat != null ? cell.NumberFormat.ToString().ToUpper() : "";
                    if (format.Contains("$") || format.Contains("USD"))
                    {
                        cbSuffix.SelectedItem = "USD";
                    }
                    else if (format.Contains("€") || format.Contains("EUR"))
                    {
                        cbSuffix.SelectedItem = "EUR";
                    }
                    else if (format.Contains("¥") || format.Contains("JPY"))
                    {
                        cbSuffix.SelectedItem = "JPY";
                    }
                    else if (format.Contains("₫") || format.Contains("VND") || format.Contains("Đ"))
                    {
                        cbSuffix.SelectedItem = "đồng chẵn";
                    }
                }
            }
            catch { }
            finally
            {
                NumberToTextCommand.ReleaseCom(cell);
                this.TopMost = true;
                this.Activate();
                this.BringToFront();
            }
        }

        private void BtnWrite_Click(object sender, EventArgs e)
        {
            SaveAllSettings();

            Excel.Range selection = null;
            bool oldScreenUpdating = true;

            try
            {
                selection = app.Selection as Excel.Range;
                if (selection == null)
                {
                    SetStatus("Vui lòng chọn một hoặc nhiều ô trên Excel trước khi ghi!", true);
                    return;
                }

                int totalCells = selection.Cells.Count;

                if (totalCells == 1)
                {
                    if (string.IsNullOrWhiteSpace(txtOutput.Text) ||
                        txtOutput.Text.Contains("không hợp lệ") ||
                        txtOutput.Text.Contains("Lỗi"))
                    {
                        SetStatus("Số đang nhập không hợp lệ để ghi!", true);
                        return;
                    }

                    Excel.Range target = null;
                    try
                    {
                        target = selection.Offset[0, 1] as Excel.Range;
                        if (target != null)
                        {
                            target.Value2 = txtOutput.Text;
                            SetStatus("Đã ghi kết quả vào ô bên cạnh.");
                            this.Close();
                        }
                    }
                    finally
                    {
                        NumberToTextCommand.ReleaseCom(target);
                    }
                    return;
                }

                oldScreenUpdating = app.ScreenUpdating;
                app.ScreenUpdating = false;

                int writtenCount = 0;
                int skippedCount = 0;

                foreach (Excel.Range cellItem in selection.Cells)
                {
                    Excel.Range targetItem = null;
                    try
                    {
                        object rawVal = cellItem.Value2;
                        string rawStr = NumberToTextCommand.FormatCellValueToInput(rawVal);

                        if (string.IsNullOrWhiteSpace(rawStr))
                        {
                            skippedCount++;
                            continue;
                        }

                        decimal money;
                        if (!TryParseMoneyInput(rawStr, out money))
                        {
                            skippedCount++;
                            continue;
                        }

                        string words = BuildWordsFromDecimal(money);
                        if (string.IsNullOrEmpty(words))
                        {
                            skippedCount++;
                            continue;
                        }

                        targetItem = cellItem.Offset[0, 1] as Excel.Range;
                        if (targetItem != null)
                        {
                            targetItem.Value2 = words;
                            writtenCount++;
                        }
                    }
                    finally
                    {
                        NumberToTextCommand.ReleaseCom(targetItem);
                        NumberToTextCommand.ReleaseCom(cellItem);
                    }
                }

                if (writtenCount > 0)
                {
                    SetStatus("Đã ghi " + writtenCount + " ô (bỏ qua " + skippedCount + " ô trống/không phải số).");
                    this.Close();
                }
                else
                {
                    SetStatus("Không có ô số hợp lệ nào được ghi (" + skippedCount + " ô bỏ qua).", true);
                }
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi khi ghi: " + ex.Message, true);
            }
            finally
            {
                try { app.ScreenUpdating = oldScreenUpdating; } catch { }
                NumberToTextCommand.ReleaseCom(selection);
            }
        }

        private void BtnCopy_Click(object sender, EventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(txtOutput.Text))
            {
                Clipboard.SetText(txtOutput.Text);
                SetStatus("Đã copy vào Clipboard.");
            }
        }

        private void SetStatus(string text, bool isError = false)
        {
            statusLabel.Text = text;
            statusLabel.ForeColor = isError ? C_DangerFg : C_Primary;
            statusTimer.Stop();
            statusTimer.Start();
        }

        private static Button MakeFlatButton(string text, int width, Color bg, Color fg, Color hover)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = 36,
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = fg,
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.MouseEnter += (s, e) => btn.BackColor = hover;
            btn.MouseLeave += (s, e) => btn.BackColor = bg;
            return btn;
        }
    }
}