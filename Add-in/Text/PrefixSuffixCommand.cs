using System;
using System.Drawing;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.text
{
    public sealed class PrefixSuffixCommand : ExcelCommandBase
    {
        private static PrefixSuffixForm openForm;
        private readonly Excel.Application app;

        public PrefixSuffixCommand(Excel.Application app) => this.app = app;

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

                openForm = new PrefixSuffixForm(app);
                openForm.FormClosed += (s, e) => { openForm = null; };
                openForm.Show();
            }
            catch (Exception ex)
            {
                ShowError("Thêm Tiền tố / Hậu tố", ex);
            }
        }

        public static void CloseIfOpen()
        {
            try { if (openForm != null && !openForm.IsDisposed) openForm.Close(); }
            catch { }
            openForm = null;
        }
    }

    internal sealed class PrefixSuffixForm : Form
    {
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);
        private static readonly Color C_DangerFg = Color.FromArgb(185, 28, 28);

        private readonly Excel.Application app;
        private TextBox txtPrefix, txtSuffix;
        private CheckBox chkOnlyIfMissing;
        private RadioButton rbSelected, rbCurrent, rbAll;
        private CheckBox topMostCheck;
        private Label statusLabel;
        private Timer statusTimer;

        public PrefixSuffixForm(Excel.Application app)
        {
            this.app = app;
            Text = "Thêm Tiền tố / Hậu tố";
            ClientSize = new Size(460, 420);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            ShowInTaskbar = false;
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;

            // --- TopMost Checkbox ---
            topMostCheck = new CheckBox
            {
                Text = "Luôn nổi trên Excel",
                Checked = true,
                AutoSize = true,
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_Text,
                Cursor = Cursors.Hand,
                Location = new Point(320, 10)
            };
            topMostCheck.CheckedChanged += (s, e) => TopMost = topMostCheck.Checked;

            // --- Inputs ---
            var lblP = new Label { Text = "Tiền tố (thêm vào đầu):", Left = 20, Top = 35, Width = 200, ForeColor = C_Text };
            txtPrefix = new TextBox { Left = 20, Top = 58, Width = 400, Font = new Font("Segoe UI", 11F) };

            var lblS = new Label { Text = "Hậu tố (thêm vào cuối):", Left = 20, Top = 95, Width = 200, ForeColor = C_Text };
            txtSuffix = new TextBox { Left = 20, Top = 118, Width = 400, Font = new Font("Segoe UI", 11F) };

            chkOnlyIfMissing = new CheckBox
            {
                Text = "Chỉ thêm nếu chưa có (tránh nhân đôi)",
                Left = 20,
                Top = 160,
                Width = 400,
                Checked = true,
                ForeColor = C_Text
            };

            // --- Scope ---
            var grpScope = new GroupBox { Text = "Phạm vi áp dụng", Left = 20, Top = 190, Width = 400, Height = 100, ForeColor = C_Text };
            rbSelected = new RadioButton { Text = "Vùng đang chọn trên Excel", Left = 10, Top = 22, Width = 380 };
            rbCurrent = new RadioButton { Text = "Toàn bộ Sheet hiện tại", Left = 10, Top = 45, Width = 380 };
            rbAll = new RadioButton { Text = "Toàn bộ tất cả các Sheet", Left = 10, Top = 68, Width = 380 };
            grpScope.Controls.AddRange(new Control[] { rbSelected, rbCurrent, rbAll });

            // --- Status bar ---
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

            // --- Buttons ---
            var btnOK = MakeFlatButton("Thực hiện", 100, C_Primary, Color.White, C_PrimaryHover);
            btnOK.Left = 210; btnOK.Top = 305;
            btnOK.Click += BtnExecute_Click;

            var btnCancel = MakeFlatButton("Đóng", 90, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCancel.Left = 320; btnCancel.Top = 305;
            btnCancel.Click += (s, e) => Close();

            Controls.AddRange(new Control[] { topMostCheck, lblP, txtPrefix, lblS, txtSuffix, chkOnlyIfMissing, grpScope, btnOK, btnCancel, statusLabel });

            // Fix default selection on open (không bắt buộc chọn vùng, người dùng có thể chọn sau khi form đã mở)
            rbSelected.Checked = true;
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            string p = txtPrefix.Text;
            string s = txtSuffix.Text;
            if (string.IsNullOrEmpty(p) && string.IsNullOrEmpty(s))
            {
                SetStatus("Vui lòng nhập ít nhất Tiền tố hoặc Hậu tố.", true);
                return;
            }

            ApplyScope scope = rbSelected.Checked ? ApplyScope.SelectedObjects
                              : rbCurrent.Checked ? ApplyScope.CurrentSheet
                              : ApplyScope.AllSheets;

            bool onlyIfMissing = chkOnlyIfMissing.Checked;

            try
            {
                // Lấy vùng chọn MỚI NHẤT (hỗ trợ cả chọn nhiều vùng bằng Ctrl+Click)
                var ranges = TextEditHelper.GetTargetRanges(app, scope);
                if (ranges.Count == 0)
                {
                    SetStatus("Không tìm thấy vùng dữ liệu nào.", true);
                    return;
                }

                int count = TextEditHelper.ProcessRanges(ranges, str =>
                {
                    string res = str;
                    if (onlyIfMissing)
                    {
                        if (!string.IsNullOrEmpty(p) && !res.StartsWith(p)) res = p + res;
                        if (!string.IsNullOrEmpty(s) && !res.EndsWith(s)) res = res + s;
                    }
                    else
                    {
                        res = p + res + s;
                    }
                    return res;
                });

                SetStatus($"Đã xử lý thành công {count} ô.", false);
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