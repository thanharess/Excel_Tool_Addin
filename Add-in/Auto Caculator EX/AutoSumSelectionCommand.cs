using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.ACaculater
{
    public sealed class AutoSumSelectionCommand : ExcelCommandBase
    {
        private static AutoSumForm openForm;
        private readonly Excel.Application app;

        public AutoSumSelectionCommand(Excel.Application app)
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

                Excel.Range selection = app.Selection as Excel.Range;
                if (selection == null)
                {
                    MessageBox.Show("Vui lòng chọn vùng dữ liệu cần tính tổng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                openForm = new AutoSumForm(app);
                openForm.FormClosed += (s, e) => { openForm = null; };
                openForm.Show();
            }
            catch (Exception ex)
            {
                ShowError("Mở form AutoSum", ex);
            }
        }
    }

    internal sealed class AutoSumForm : Form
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

        private readonly Excel.Application app;

        private RadioButton rdoVertical;
        private RadioButton rdoHorizontal;
        private CheckBox chkStopAtFormula;
        private CheckBox chkOverwriteFormula;
        private Label statusLabel;
        private Timer statusTimer;

        private readonly string SettingsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelTool2016", "autosum_settings.txt");

        public AutoSumForm(Excel.Application app)
        {
            this.app = app;

            Text = "AutoSum Hàng Loạt";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(420, 340);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;

            var lblTitle = new Label
            {
                Text = "Tính Tổng Tự Động",
                Font = new Font("Segoe UI", 15F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(20, 15)
            };

            var lblSubTitle = new Label
            {
                Text = "Tự động điền SUM vào các ô trống đang chọn.",
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(22, 45)
            };

            var grpOptions = new GroupBox
            {
                Text = "Tùy chọn tính tổng",
                Location = new Point(20, 75),
                Size = new Size(380, 170),
                ForeColor = C_Text
            };

            rdoVertical = new RadioButton
            {
                Text = "Tính theo chiều Dọc (nhìn lên trên)",
                Checked = true,
                Location = new Point(15, 25),
                AutoSize = true,
                ForeColor = C_Text
            };

            rdoHorizontal = new RadioButton
            {
                Text = "Tính theo chiều Ngang (nhìn sang trái)",
                Location = new Point(15, 55),
                AutoSize = true,
                ForeColor = C_Text
            };

            chkStopAtFormula = new CheckBox
            {
                Text = "Dừng lại khi gặp ô TỔNG (SUM)",
                Location = new Point(15, 85),
                AutoSize = true,
                ForeColor = C_Text
            };

            chkOverwriteFormula = new CheckBox
            {
                Text = "Ghi đè lên ô đã có công thức",
                Location = new Point(15, 115),
                AutoSize = true,
                ForeColor = C_Primary,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            LoadSettings();

            grpOptions.Controls.AddRange(new Control[] { rdoVertical, rdoHorizontal, chkStopAtFormula, chkOverwriteFormula });

            var btnExecute = MakeFlatButton("THỰC HIỆN", 150, C_Primary, C_White, C_PrimaryHover);
            btnExecute.Location = new Point(50, 270);
            btnExecute.Click += BtnExecute_Click;

            var btnClose = MakeFlatButton("Đóng", 100, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnClose.Location = new Point(240, 270);
            btnClose.Click += (s, e) => Close();

            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 30,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(20, 0, 20, 0),
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted
            };
            statusTimer = new Timer { Interval = 4000 };
            statusTimer.Tick += (s, e) => { statusTimer.Stop(); statusLabel.Text = ""; };

            Controls.AddRange(new Control[] { lblTitle, lblSubTitle, grpOptions, btnExecute, btnClose, statusLabel });
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            Excel.Range selection = app.Selection as Excel.Range;
            if (selection == null)
            {
                SetStatus("Vui lòng chọn vùng dữ liệu!", true);
                return;
            }

            if (selection.Cells.Count > 100000)
            {
                if (MessageBox.Show("Vùng chọn quá lớn (hơn 100.000 ô). Tiếp tục?", "Cảnh báo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.No)
                    return;
            }

            bool doVertical = rdoVertical.Checked;
            bool doHorizontal = rdoHorizontal.Checked;
            bool stopAtSum = chkStopAtFormula.Checked;
            bool overwrite = chkOverwriteFormula.Checked;

            SaveSettings();

            bool oldScreen = app.ScreenUpdating;
            app.ScreenUpdating = false;
            int sumCount = 0;

            try
            {
                foreach (Excel.Range area in selection.Areas)
                {
                    if (doVertical)
                    {
                        sumCount += ProcessAreaVertical(area, stopAtSum, overwrite);
                    }
                    else if (doHorizontal)
                    {
                        sumCount += ProcessAreaHorizontal(area, stopAtSum, overwrite);
                    }
                }

                if (sumCount > 0)
                {
                    SetStatus($"Đã tính tổng thành công {sumCount} ô.");
                }
                else
                {
                    SetStatus("Không tìm thấy dãy số hợp lệ liền kề.", true);
                }
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi: " + ex.Message, true);
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
            }
        }

        private int ProcessAreaVertical(Excel.Range area, bool stopAtSum, bool overwrite)
        {
            Excel.Worksheet ws = area.Worksheet;
            int firstRow = area.Row;
            int lastRow = area.Row + area.Rows.Count - 1;
            int firstCol = area.Column;
            int lastCol = area.Column + area.Columns.Count - 1;
            int count = 0;

            for (int col = firstCol; col <= lastCol; col++)
            {
                // Nếu chỉ chọn 1 ô: dò lên trên từ chính ô đó (vẫn cho phép ghi đè nếu ô đó có công thức và bật overwrite)
                if (area.Cells.Count == 1)
                {
                    Excel.Range singleCell = ws.Cells[firstRow, col] as Excel.Range;
                    if (CanWriteTarget(singleCell, overwrite) && TryAutoSumVerticalUpward(singleCell, stopAtSum))
                    {
                        count++;
                    }
                    continue;
                }

                // Nếu chọn nhiều ô theo cột:
                // Gom các ô số liên tiếp; nếu gặp ô trống hoặc ô có công thức (và được phép ghi đè) thì điền SUM
                List<Excel.Range> runNumbers = new List<Excel.Range>();

                for (int row = firstRow; row <= lastRow; row++)
                {
                    Excel.Range cell = ws.Cells[row, col] as Excel.Range;
                    bool isNumeric = IsNumericCell(cell);
                    bool canOverwriteHere = overwrite && HasFormula(cell);

                    // Ô đích tiềm năng: ô trống, hoặc ô có công thức khi bật ghi đè công thức
                    if ((IsBlankCell(cell) || canOverwriteHere) && runNumbers.Count > 0)
                    {
                        Excel.Range startCell = runNumbers[0];
                        Excel.Range endCell = runNumbers[runNumbers.Count - 1];
                        cell.Formula = startCell.Row == endCell.Row
                            ? $"=SUM({startCell.Address})"
                            : $"=SUM({startCell.Address}:{endCell.Address})";
                        count++;
                        runNumbers.Clear();
                        continue;
                    }

                    // Nếu gặp ô SUM khi bật dừng tại ô SUM: dừng gom nhóm hiện tại để không cộng tràn qua ô SUM
                    if (stopAtSum && IsSumFormula(cell))
                    {
                        runNumbers.Clear();
                        continue;
                    }

                    if (isNumeric)
                    {
                        runNumbers.Add(cell);
                    }
                    else
                    {
                        runNumbers.Clear();
                    }
                }
            }

            return count;
        }

        private int ProcessAreaHorizontal(Excel.Range area, bool stopAtSum, bool overwrite)
        {
            Excel.Worksheet ws = area.Worksheet;
            int firstRow = area.Row;
            int lastRow = area.Row + area.Rows.Count - 1;
            int firstCol = area.Column;
            int lastCol = area.Column + area.Columns.Count - 1;
            int count = 0;

            for (int row = firstRow; row <= lastRow; row++)
            {
                if (area.Cells.Count == 1)
                {
                    Excel.Range singleCell = ws.Cells[row, firstCol] as Excel.Range;
                    if (CanWriteTarget(singleCell, overwrite) && TryAutoSumHorizontalLeftward(singleCell, stopAtSum))
                    {
                        count++;
                    }
                    continue;
                }

                List<Excel.Range> runNumbers = new List<Excel.Range>();

                for (int col = firstCol; col <= lastCol; col++)
                {
                    Excel.Range cell = ws.Cells[row, col] as Excel.Range;
                    bool isNumeric = IsNumericCell(cell);
                    bool canOverwriteHere = overwrite && HasFormula(cell);

                    if ((IsBlankCell(cell) || canOverwriteHere) && runNumbers.Count > 0)
                    {
                        Excel.Range startCell = runNumbers[0];
                        Excel.Range endCell = runNumbers[runNumbers.Count - 1];
                        cell.Formula = startCell.Column == endCell.Column
                            ? $"=SUM({startCell.Address})"
                            : $"=SUM({startCell.Address}:{endCell.Address})";
                        count++;
                        runNumbers.Clear();
                        continue;
                    }

                    if (stopAtSum && IsSumFormula(cell))
                    {
                        runNumbers.Clear();
                        continue;
                    }

                    if (isNumeric)
                    {
                        runNumbers.Add(cell);
                    }
                    else
                    {
                        runNumbers.Clear();
                    }
                }
            }

            return count;
        }

        private bool TryAutoSumVerticalUpward(Excel.Range targetCell, bool stopAtSum)
        {
            if (targetCell.Row <= 1) return false;

            Excel.Range above = targetCell.Offset[-1, 0] as Excel.Range;
            if (stopAtSum && IsSumFormula(above)) return false;
            if (!IsNumericCell(above)) return false;

            Excel.Range start = above;
            Excel.Range current = above;

            while (current.Row > 1)
            {
                Excel.Range prev = current.Offset[-1, 0] as Excel.Range;
                if (stopAtSum && IsSumFormula(prev)) break;
                if (!IsNumericCell(prev)) break;

                start = prev;
                current = prev;
            }

            targetCell.Formula = start.Row == above.Row
                ? $"=SUM({above.Address})"
                : $"=SUM({start.Address}:{above.Address})";

            return true;
        }

        private bool TryAutoSumHorizontalLeftward(Excel.Range targetCell, bool stopAtSum)
        {
            if (targetCell.Column <= 1) return false;

            Excel.Range left = targetCell.Offset[0, -1] as Excel.Range;
            if (stopAtSum && IsSumFormula(left)) return false;
            if (!IsNumericCell(left)) return false;

            Excel.Range start = left;
            Excel.Range current = left;

            while (current.Column > 1)
            {
                Excel.Range prev = current.Offset[0, -1] as Excel.Range;
                if (stopAtSum && IsSumFormula(prev)) break;
                if (!IsNumericCell(prev)) break;

                start = prev;
                current = prev;
            }

            targetCell.Formula = start.Column == left.Column
                ? $"=SUM({left.Address})"
                : $"=SUM({start.Address}:{left.Address})";

            return true;
        }

        private bool CanWriteTarget(Excel.Range cell, bool overwrite)
        {
            if (cell == null) return false;
            return IsBlankCell(cell) || (overwrite && HasFormula(cell));
        }

        private bool IsBlankCell(Excel.Range cell)
        {
            if (cell == null) return false;
            object val = cell.Value2;
            return val == null || string.IsNullOrWhiteSpace(val.ToString());
        }

        private bool HasFormula(Excel.Range cell)
        {
            if (cell == null) return false;
            try
            {
                object f = cell.HasFormula;
                return f != null && f != DBNull.Value && Convert.ToBoolean(f);
            }
            catch
            {
                return false;
            }
        }

        private bool IsNumericCell(Excel.Range cell)
        {
            if (cell == null) return false;
            object val = cell.Value2;
            if (val == null) return false;

            if (val is int errCode && errCode < 0) return false;

            if (val is double d) return !double.IsNaN(d) && !double.IsInfinity(d);
            if (val is decimal || val is long || val is float || val is short || val is int) return true;
            if (val is string str && double.TryParse(str.Trim(), out double parsed))
            {
                return !double.IsNaN(parsed) && !double.IsInfinity(parsed);
            }

            return false;
        }

        private bool IsSumFormula(Excel.Range r)
        {
            if (r == null) return false;
            try
            {
                if (HasFormula(r))
                {
                    string f = (r.Formula?.ToString() ?? string.Empty).ToUpperInvariant();
                    if (f.Contains("SUM(") || f.Contains("TỔNG(") || f.Contains("TONG("))
                        return true;
                }
            }
            catch (COMException)
            {
            }
            catch { }

            return false;
        }

        private void LoadSettings()
        {
            try
            {
                if (File.Exists(SettingsPath))
                {
                    string[] parts = File.ReadAllText(SettingsPath).Split(';');
                    if (parts.Length >= 3)
                    {
                        bool isVertical = bool.Parse(parts[0]);
                        rdoVertical.Checked = isVertical;
                        rdoHorizontal.Checked = !isVertical;

                        chkStopAtFormula.Checked = bool.Parse(parts[2]);
                        chkOverwriteFormula.Checked = parts.Length == 4 && bool.Parse(parts[3]);
                        return;
                    }
                }
            }
            catch { }

            rdoVertical.Checked = true;
            rdoHorizontal.Checked = false;
            chkStopAtFormula.Checked = true;
            chkOverwriteFormula.Checked = false;
        }

        private void SaveSettings()
        {
            try
            {
                string dir = Path.GetDirectoryName(SettingsPath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.WriteAllText(SettingsPath, $"{rdoVertical.Checked};{rdoHorizontal.Checked};{chkStopAtFormula.Checked};{chkOverwriteFormula.Checked}");
            }
            catch { }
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