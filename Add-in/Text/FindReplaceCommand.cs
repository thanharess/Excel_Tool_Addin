using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.text
{
    public sealed class FindReplaceCommand : ExcelCommandBase
    {
        private static FindReplaceForm openForm;
        private readonly Excel.Application app;

        private static readonly string HistoryFile = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelTool2016", "replace_history.txt");

        public FindReplaceCommand(Excel.Application app) => this.app = app;

        public void Execute()
        {
            try
            {
                if (openForm != null && !openForm.IsDisposed && openForm.Visible)
                {
                    if (openForm.WindowState == FormWindowState.Minimized)
                        openForm.WindowState = FormWindowState.Normal;
                    openForm.Activate();
                    openForm.BringToFront();
                    return;
                }

                var history = LoadHistory();
                openForm = new FindReplaceForm(app, history);
                openForm.FormClosed += (s, e) => { openForm = null; };
                openForm.Show();
            }
            catch (Exception ex)
            {
                ShowError("Tìm & Thay thế", ex);
            }
        }

        public static void CloseIfOpen()
        {
            try { if (openForm != null && !openForm.IsDisposed) openForm.Close(); }
            catch { }
            openForm = null;
        }

        internal static List<(string Find, string Replace)> LoadHistory()
        {
            var list = new List<(string, string)>();
            try
            {
                if (File.Exists(HistoryFile))
                {
                    foreach (string line in File.ReadAllLines(HistoryFile, Encoding.UTF8))
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        var parts = line.Split('\t');
                        if (parts.Length >= 2) list.Add((parts[0], parts[1]));
                        else if (parts.Length == 1) list.Add((parts[0], ""));
                    }
                }
            }
            catch { }
            return list;
        }

        internal static void SaveHistory(List<(string Find, string Replace)> list)
        {
            try
            {
                string dir = Path.GetDirectoryName(HistoryFile);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);

                var sb = new StringBuilder();
                foreach (var p in list)
                {
                    if (string.IsNullOrEmpty(p.Find)) continue;
                    sb.AppendLine(p.Find.Replace('\t', ' ') + "\t" + (p.Replace ?? "").Replace('\t', ' '));
                }
                File.WriteAllText(HistoryFile, sb.ToString(), Encoding.UTF8);
            }
            catch { }
        }

        internal static void ClearHistoryFile()
        {
            try { if (File.Exists(HistoryFile)) File.Delete(HistoryFile); } catch { }
        }
    }

    internal sealed class FindReplaceForm : Form
    {
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_DangerBg = Color.FromArgb(254, 226, 226);
        private static readonly Color C_DangerBgHover = Color.FromArgb(254, 202, 202);
        private static readonly Color C_DangerFg = Color.FromArgb(185, 28, 28);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);

        private readonly Excel.Application app;
        private DataGridView dgv;
        private RadioButton rbSelected, rbCurrent, rbAll;
        private CheckBox chkSaveHistory;
        private CheckBox topMostCheck;
        private Label statusLabel;
        private Timer statusTimer;

        public FindReplaceForm(Excel.Application app, List<(string Find, string Replace)> history)
        {
            this.app = app;
            Text = "Tìm & Thay thế chữ";
            ClientSize = new Size(620, 600);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            ShowInTaskbar = false;
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;

            topMostCheck = new CheckBox
            {
                Text = "Luôn nổi trên Excel",
                Checked = true,
                AutoSize = true,
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_Text,
                Cursor = Cursors.Hand,
                Location = new Point(480, 10)
            };
            topMostCheck.CheckedChanged += (s, e) => TopMost = topMostCheck.Checked;

            var lblHint = new Label
            {
                Text = "• Cột 'Thay bằng' để trống = XÓA cụm từ\n• Không phân biệt hoa thường",
                Left = 20,
                Top = 35,
                Width = 580,
                Height = 34,
                ForeColor = Color.DimGray
            };

            var grpScope = new GroupBox { Text = "Phạm vi áp dụng", Left = 20, Top = 75, Width = 580, Height = 100, ForeColor = C_Text };
            rbSelected = new RadioButton { Text = "Vùng đang chọn trên Excel", Left = 10, Top = 22, Width = 550 };
            rbCurrent = new RadioButton { Text = "Toàn bộ Sheet hiện tại", Left = 10, Top = 45, Width = 550 };
            rbAll = new RadioButton { Text = "Toàn bộ tất cả các Sheet", Left = 10, Top = 68, Width = 550 };
            grpScope.Controls.AddRange(new Control[] { rbSelected, rbCurrent, rbAll });
            rbSelected.Checked = true;

            dgv = new DataGridView
            {
                Left = 20,
                Top = 185,
                Width = 580,
                Height = 260,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                EditMode = DataGridViewEditMode.EditOnEnter,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                MultiSelect = false,
                BackgroundColor = Color.White
            };
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colFind", HeaderText = "Tìm", FillWeight = 50 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colReplace", HeaderText = "Thay bằng  (để trống = xóa)", FillWeight = 50 });

            if (history != null && history.Count > 0)
            {
                foreach (var p in history) dgv.Rows.Add(p.Find, p.Replace);
            }
            else dgv.Rows.Add("", "");

            var btnAdd = MakeFlatButton("Thêm dòng", 100, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnAdd.Left = 20; btnAdd.Top = 455;
            btnAdd.Click += (s, e) =>
            {
                int idx = dgv.Rows.Add("", "");
                dgv.CurrentCell = dgv.Rows[idx].Cells[0];
                dgv.BeginEdit(true);
            };

            var btnRemove = MakeFlatButton("Xóa dòng", 100, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnRemove.Left = 130; btnRemove.Top = 455;
            btnRemove.Click += (s, e) =>
            {
                if (dgv.CurrentRow != null) dgv.Rows.Remove(dgv.CurrentRow);
                if (dgv.Rows.Count == 0) dgv.Rows.Add("", "");
            };

            chkSaveHistory = new CheckBox { Text = "Lưu lịch sử cho lần sau", Left = 250, Top = 465, Width = 300, Checked = true, ForeColor = C_Text };

            var btnClearHistory = MakeFlatButton("Xóa lịch sử", 130, C_DangerBg, C_DangerFg, C_DangerBgHover);
            btnClearHistory.Left = 20; btnClearHistory.Top = 505;
            btnClearHistory.Click += (s, e) =>
            {
                if (MessageBox.Show("Xóa toàn bộ lịch sử đã lưu?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    FindReplaceCommand.ClearHistoryFile();
                    dgv.Rows.Clear();
                    dgv.Rows.Add("", "");
                }
            };

            var btnExecute = MakeFlatButton("Thực hiện", 100, C_Primary, Color.White, C_PrimaryHover);
            btnExecute.Left = 380; btnExecute.Top = 505;
            btnExecute.Click += BtnExecute_Click;

            var btnClose = MakeFlatButton("Đóng", 90, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnClose.Left = 490; btnClose.Top = 505;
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

            Controls.AddRange(new Control[] { topMostCheck, lblHint, grpScope, dgv, btnAdd, btnRemove, chkSaveHistory, btnClearHistory, btnExecute, btnClose, statusLabel });
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            dgv.EndEdit();
            var pairs = new List<(string Find, string Replace)>();
            foreach (DataGridViewRow row in dgv.Rows)
            {
                string f = row.Cells[0].Value?.ToString() ?? "";
                string r = row.Cells[1].Value?.ToString() ?? "";
                if (!string.IsNullOrEmpty(f)) pairs.Add((f, r));
            }

            if (pairs.Count == 0)
            {
                SetStatus("Vui lòng nhập ít nhất 1 cặp TÌM/THAY.", true);
                return;
            }

            ApplyScope scope = rbSelected.Checked ? ApplyScope.SelectedObjects
                              : rbCurrent.Checked ? ApplyScope.CurrentSheet
                              : ApplyScope.AllSheets;

            try
            {
                if (chkSaveHistory.Checked) FindReplaceCommand.SaveHistory(pairs);

                var ranges = TextEditHelper.GetTargetRanges(app, scope);
                if (ranges.Count == 0)
                {
                    SetStatus("Không tìm thấy vùng dữ liệu nào.", true);
                    return;
                }

                int count = TextEditHelper.ProcessRanges(ranges, str =>
                {
                    string res = str;
                    foreach (var p in pairs)
                    {
                        res = TextEditHelper.ReplaceIgnoreCase(res, p.Find, p.Replace);
                    }
                    return res;
                });

                SetStatus($"Đã thay thế thành công {count} ô.", false);
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi: " + ex.Message, true);
            }
        }

        private void SetStatus(string text, bool isError)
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