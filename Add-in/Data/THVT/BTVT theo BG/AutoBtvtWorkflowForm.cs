using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    internal sealed class AutoBtvtWorkflowForm : Form
    {
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_DangerFg = Color.FromArgb(185, 28, 28);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);
        private static readonly Color C_White = Color.White;
        private static readonly Color C_RowError = Color.FromArgb(254, 226, 226);
        private static readonly Color C_RowWarn = Color.FromArgb(254, 243, 199);

        private readonly Excel.Application app;
        private readonly Excel.Worksheet wsQuote;
        private List<QuoteItem> items;
        private readonly AutoBtvtSettings settings;

        private DataGridView dgvItems;
        private TextBox txtDestFile;
        private TextBox txtDestStart;
        private ComboBox cbDestSheet;
        private Label lblCount;
        private Label lblConfig;
        private Label statusLabel;
        private System.Windows.Forms.Timer statusTimer;

        private readonly float dataDpiScale;
        private readonly int dataRowHeight;

        private Excel.Worksheet lastDestWs;
        private Excel.Workbook lastDestWb;

        private Excel.Workbook btvtTemplateWb;
        private bool btvtTemplateOpenedByUs;

        public AutoBtvtWorkflowForm(
            Excel.Application app,
            Excel.Worksheet wsQuote,
            List<QuoteItem> items,
            AutoBtvtSettings settings)
        {
            this.app = app;
            this.wsQuote = wsQuote;
            this.items = items ?? new List<QuoteItem>();
            this.settings = settings ?? new AutoBtvtSettings();

            if (string.IsNullOrWhiteSpace(this.settings.DestSheetName))
                this.settings.DestSheetName = "THCL";
            if (string.IsNullOrWhiteSpace(this.settings.DestStartCell))
                this.settings.DestStartCell = "A1";

            dataDpiScale = Math.Max(1f, FixedUi.GetDpiScale());
            dataRowHeight = (int)Math.Round(24 * dataDpiScale);

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(13F);

            Text = "Auto BTVT - Bước 1a/1b → 2 → 3a/3b/3c/3d → 4/6 → 5";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(1260, 710);
            MinimumSize = new Size(1100, 660);
            BackColor = C_FormBg;
            TopMost = false;

            int marginLeft = 16;
            int contentWidth = 1226;

            var lblTitle = new Label
            {
                Text = "AUTO BTVT - ĐỌC BÁO GIÁ, PHÂN LOẠI 3a/3b/3c/3d, COPY BTVT",
                Font = FixedUi.CreateFont(19F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(marginLeft, 8)
            };

            lblConfig = new Label
            {
                Text = BuildConfigSummary(),
                Font = FixedUi.CreateFont(11.5F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(marginLeft + 2, 36)
            };

            var btnPickStart = MakeFlatButton("1. Chọn ô bắt đầu (1a)", 175,
                Color.FromArgb(16, 120, 200), C_White, Color.FromArgb(5, 150, 105));
            btnPickStart.Location = new Point(marginLeft, 62);
            btnPickStart.Height = 30;
            btnPickStart.Click += BtnPickStart_Click;

            var btnPickEndCol = MakeFlatButton("2. Chọn cột cuối (1b)", 165,
                Color.FromArgb(16, 120, 200), C_White, Color.FromArgb(5, 150, 105));
            btnPickEndCol.Location = new Point(marginLeft + 182, 62);
            btnPickEndCol.Height = 30;
            btnPickEndCol.Click += BtnPickEndCol_Click;

            var btnAutoDetect = MakeFlatButton("Tự động dò bảng", 140,
                C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnAutoDetect.Location = new Point(marginLeft + 355, 62);
            btnAutoDetect.Height = 30;
            btnAutoDetect.Click += (s, e) =>
            {
                if (AutoBtvtService.AutoDetectQuoteColumns(wsQuote, settings))
                {
                    AutoBtvtService.SaveSettings(settings);
                    ReloadItems();
                    SetStatus("Đã tự dò bảng & cột báo giá.", false);
                }
                else SetStatus("Không tìm thấy tiêu đề bảng báo giá.", true);
            };

            var btnReload = MakeFlatButton("Tải lại danh sách", 135,
                C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnReload.Location = new Point(marginLeft + 502, 62);
            btnReload.Height = 30;
            btnReload.Click += (s, e) => { ReloadItems(); SetStatus("Đã tải lại danh sách.", false); };

            var btnSettings = MakeFlatButton("Cấu hình 2/3a/3b/3c/3d/2c", 215,
                Color.FromArgb(71, 85, 105), C_White, Color.FromArgb(51, 65, 85));
            btnSettings.Location = new Point(marginLeft + 645, 62);
            btnSettings.Height = 30;
            btnSettings.Click += BtnSettings_Click;

            var btnReclassify = MakeFlatButton("Phân loại + dò 3d lại", 155,
                C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnReclassify.Location = new Point(marginLeft + 868, 62);
            btnReclassify.Height = 30;
            btnReclassify.Click += (s, e) => { ReclassifyAll(); SetStatus("Đã phân loại và dò 3d lại.", false); };

            var btnCheckAll = MakeFlatButton("Chọn tất cả", 100,
                C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCheckAll.Location = new Point(marginLeft + 1030, 62);
            btnCheckAll.Height = 30;
            btnCheckAll.Click += (s, e) => SetAllSelected(true);

            var btnUncheckAll = MakeFlatButton("Bỏ chọn", 80,
                C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnUncheckAll.Location = new Point(marginLeft + 1136, 62);
            btnUncheckAll.Height = 30;
            btnUncheckAll.Click += (s, e) => SetAllSelected(false);

            // ===== Grid — height 430 =====
            dgvItems = new DataGridView
            {
                Location = new Point(marginLeft, 100),
                Size = new Size(contentWidth, 430),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeColumns = true,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                ColumnHeadersVisible = true,
                ColumnHeadersHeight = dataRowHeight + 6,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BorderStyle = BorderStyle.FixedSingle,
                BackgroundColor = C_White,
                GridColor = Color.FromArgb(229, 231, 235),
                Font = FixedUi.CreateFont(12F * dataDpiScale),
                RowTemplate = { Height = dataRowHeight }
            };
            dgvItems.EnableHeadersVisualStyles = false;
            dgvItems.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = C_SecondaryBg,
                ForeColor = C_Text,
                Font = FixedUi.CreateFont(11F * dataDpiScale, FontStyle.Bold),
                Alignment = DataGridViewContentAlignment.MiddleCenter,
                WrapMode = DataGridViewTriState.True
            };

            dgvItems.Columns.AddRange(new DataGridViewColumn[]
            {
                new DataGridViewCheckBoxColumn { Name = "Select", HeaderText = "Chọn", Width = 44, ThreeState = false, FalseValue = false, TrueValue = true },
                new DataGridViewTextBoxColumn { Name = "Row", HeaderText = "Dòng", Width = 48, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "Name", HeaderText = "Tên vật tư (1a)", ReadOnly = true,
                    AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, MinimumWidth = 160 },
                new DataGridViewTextBoxColumn { Name = "Seal", HeaderText = "Kiểu làm kín", Width = 120, ReadOnly = true },
                new DataGridViewTextBoxColumn { Name = "EndCap", HeaderText = "EndCap", Width = 110, ReadOnly = true },
                new DataGridViewTextBoxColumn { Name = "Bearing", HeaderText = "Bearing", Width = 105, ReadOnly = true },
                new DataGridViewTextBoxColumn { Name = "Sheet", HeaderText = "Sheet BTVT (3b)", Width = 110, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "EndCapType", HeaderText = "EndCap (3c)", Width = 115, ReadOnly = true },
                new DataGridViewTextBoxColumn { Name = "BearingGroup", HeaderText = "Nhóm bi (3c)", Width = 85, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "Size", HeaderText = "Size", Width = 48, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "IndexRow", HeaderText = "Dòng chỉ mục (3d)", Width = 90, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "BlockRows", HeaderText = "Số dòng copy (3d)", Width = 90, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "DestRow", HeaderText = "Dòng đích", Width = 70, ReadOnly = true,
                    DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter } },
                new DataGridViewTextBoxColumn { Name = "Status", HeaderText = "Trạng thái", Width = 230, ReadOnly = true }
            });

            dgvItems.Columns["Seal"].Visible = false;
            dgvItems.Columns["EndCap"].Visible = false;

            dgvItems.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgvItems.IsCurrentCellDirty)
                    dgvItems.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            dgvItems.CellValueChanged += DgvItems_CellValueChanged;

            // ===== Hàng File đích (y=538) — nút Chọn file... neo phải =====
            int yFileRow = 538;

            var lblDestFile = new Label
            {
                Text = "File đích (file bóc vật tư):",
                Location = new Point(marginLeft, yFileRow + 6),
                AutoSize = true,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                ForeColor = C_Text,
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };

            txtDestFile = new TextBox
            {
                Location = new Point(marginLeft + 220, yFileRow),
                Width = contentWidth - 220 - 95 - 8,   // fills up to button
                Font = FixedUi.CreateFont(12F),
                Text = settings.DestFilePath ?? "",
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };
            txtDestFile.TextChanged += (s, e) =>
            {
                string v = txtDestFile.Text?.Trim() ?? "";
                if (!string.Equals(v, settings.DestFilePath, StringComparison.Ordinal))
                {
                    settings.DestFilePath = v;
                    AutoBtvtService.SaveSettings(settings);
                    lblConfig.Text = BuildConfigSummary();
                }
            };

            var btnPickDestFile = MakeFlatButton("Chọn file...", 95,
                Color.FromArgb(16, 120, 200), C_White, Color.FromArgb(5, 150, 105));
            btnPickDestFile.Location = new Point(ClientSize.Width - marginLeft - 95, yFileRow);
            btnPickDestFile.Height = 28;
            btnPickDestFile.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnPickDestFile.Click += (s, e) => PickDestFile();

            // ===== Hàng Sheet đích + Ô bắt đầu ghi (y=572) =====
            int yRow2 = 572;

            var lblDestSheet = new Label
            {
                Text = "Sheet đích (2c):",
                Location = new Point(marginLeft, yRow2 + 6),
                AutoSize = true,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                ForeColor = C_Text,
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };

            cbDestSheet = new ComboBox
            {
                Location = new Point(marginLeft + 130, yRow2),
                Width = 220,
                DropDownStyle = ComboBoxStyle.DropDown,
                Font = FixedUi.CreateFont(12F),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };
            cbDestSheet.Items.Add(settings.DestSheetName);
            cbDestSheet.Text = settings.DestSheetName;
            cbDestSheet.TextChanged += (s, e) =>
            {
                string v = cbDestSheet.Text?.Trim() ?? "";
                if (!string.IsNullOrEmpty(v) &&
                    !string.Equals(v, settings.DestSheetName, StringComparison.Ordinal))
                {
                    settings.DestSheetName = v;
                    AutoBtvtService.SaveSettings(settings);
                    lblConfig.Text = BuildConfigSummary();
                }
            };

            var btnLoadDestSheets = MakeFlatButton("Nạp sheet đích", 130,
                Color.FromArgb(5, 150, 105), C_White, Color.FromArgb(4, 120, 87));
            btnLoadDestSheets.Location = new Point(marginLeft + 360, yRow2);
            btnLoadDestSheets.Height = 28;
            btnLoadDestSheets.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnLoadDestSheets.Click += (s, e) => LoadDestSheets();

            // Ô bắt đầu ghi — bên phải Nạp sheet đích
            var lblDestStart = new Label
            {
                Text = "Ô bắt đầu ghi:",
                Location = new Point(marginLeft + 508, yRow2 + 6),
                AutoSize = true,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                ForeColor = C_Text,
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };

            txtDestStart = new TextBox
            {
                Location = new Point(marginLeft + 630, yRow2),
                Width = 100,
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold),
                Text = settings.DestStartCell ?? "A1",
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left
            };
            txtDestStart.TextChanged += (s, e) =>
            {
                string v = txtDestStart.Text?.Trim().Replace("$", "") ?? "";
                if (!string.IsNullOrEmpty(v) && !string.Equals(v, settings.DestStartCell, StringComparison.Ordinal))
                {
                    settings.DestStartCell = v;
                    AutoBtvtService.SaveSettings(settings);
                    lblConfig.Text = BuildConfigSummary();
                }
            };

            var btnPickDestStart = MakeFlatButton("Chọn…", 80,
                Color.FromArgb(16, 120, 200), C_White, Color.FromArgb(5, 150, 105));
            btnPickDestStart.Location = new Point(marginLeft + 738, yRow2);
            btnPickDestStart.Height = 28;
            btnPickDestStart.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnPickDestStart.Click += (s, e) => PickDestStartCell();

            // ===== Row 3: lblCount + Xóa hết dữ liệu sheet đích (right-aligned) =====
            int yRow3 = 606;
            int btnW = 210;
            int gap = 8;

            lblCount = new Label
            {
                Text = "0 mục được chọn",
                Location = new Point(marginLeft, yRow3 + 4),
                MaximumSize = new Size(560, 0),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                AutoSize = true,
                ForeColor = C_Primary,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold)
            };

            var btnClearDest = MakeFlatButton("Xóa hết dữ liệu sheet đích", btnW,
                Color.FromArgb(185, 28, 28), C_White, Color.FromArgb(153, 27, 27));
            btnClearDest.Height = 28;
            btnClearDest.Location = new Point(ClientSize.Width - marginLeft - btnW, yRow3);
            btnClearDest.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnClearDest.Click += BtnClearDestSheet_Click;

            // ===== Row 4: 3 nút cuối cùng kích thước 210 =====
            int yButtons = 638;

            var btnExecute = MakeFlatButton("CHẠY BƯỚC 4+6", btnW,
                C_Primary, C_White, C_PrimaryHover);
            btnExecute.Height = 38;
            btnExecute.Location = new Point(ClientSize.Width - marginLeft - btnW, yButtons);
            btnExecute.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnExecute.Click += BtnExecute_Click;

            var btnStep5Config = MakeFlatButton("Cấu hình Bước 5", btnW,
                Color.FromArgb(107, 114, 128), C_White, Color.FromArgb(75, 85, 99));
            btnStep5Config.Height = 38;
            btnStep5Config.Location = new Point(btnExecute.Left - btnW - gap, yButtons);
            btnStep5Config.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnStep5Config.Click += BtnStep5Settings_Click;

            var btnFillStep5 = MakeFlatButton("Bước 5: Điền dữ liệu mới", btnW,
                Color.FromArgb(5, 150, 105), C_White, Color.FromArgb(4, 120, 87));
            btnFillStep5.Height = 38;
            btnFillStep5.Location = new Point(btnStep5Config.Left - btnW - gap, yButtons);
            btnFillStep5.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnFillStep5.Click += BtnFillStep5_Click;

            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 20,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(marginLeft, 0, marginLeft, 0),
                Font = FixedUi.CreateFont(12F),
                ForeColor = C_TextMuted,
                Text = ""
            };

            statusTimer = new System.Windows.Forms.Timer { Interval = 4500 };
            statusTimer.Tick += (s, e) => { statusTimer.Stop(); statusLabel.Text = ""; };

            Controls.AddRange(new Control[]
            {
                lblTitle, lblConfig, btnPickStart, btnPickEndCol, btnAutoDetect, btnReload,
                btnSettings, btnReclassify, btnCheckAll, btnUncheckAll,
                dgvItems,
                lblDestFile, txtDestFile, btnPickDestFile,
                lblDestSheet, cbDestSheet, btnLoadDestSheets,
                lblDestStart, txtDestStart, btnPickDestStart,
                lblCount, btnClearDest,
                btnFillStep5, btnStep5Config, btnExecute, statusLabel
            });

            ReloadItems();
        }

        // ===== Chọn file đích (mở + activate file trong Excel) =====
        // ===== Chọn file đích: mở + hiện cửa sổ + activate =====
        private void PickDestFile()
        {
            try
            {
                using (var dlg = new OpenFileDialog())
                {
                    dlg.Title = "Chọn file Excel đích (file bóc vật tư)";
                    dlg.Filter = "Excel Files (*.xls;*.xlsx;*.xlsm)|*.xls;*.xlsx;*.xlsm|All Files (*.*)|*.*";
                    dlg.CheckFileExists = true;

                    if (!string.IsNullOrWhiteSpace(txtDestFile.Text))
                    {
                        try
                        {
                            string dir = System.IO.Path.GetDirectoryName(txtDestFile.Text);
                            if (System.IO.Directory.Exists(dir)) dlg.InitialDirectory = dir;
                        }
                        catch { }
                    }

                    if (dlg.ShowDialog(this) != DialogResult.OK) return;

                    settings.DestFilePath = dlg.FileName;
                    txtDestFile.Text = dlg.FileName;
                    AutoBtvtService.SaveSettings(settings);
                    lblConfig.Text = BuildConfigSummary();

                    // Mở file đích + đảm bảo window hiển thị
                    var wb = OpenOrActivateDestFile(dlg.FileName);
                    if (wb != null)
                    {
                        try
                        {
                            foreach (Excel.Window w in wb.Windows)
                            {
                                try { w.Visible = true; } catch { }
                                try { w.WindowState = Excel.XlWindowState.xlNormal; } catch { }
                            }
                        }
                        catch { }
                        try { wb.Activate(); } catch { }
                    }

                    LoadDestSheets();
                    SetStatus($"Đã chọn file đích: {System.IO.Path.GetFileName(dlg.FileName)}", false);
                }
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi chọn file đích: " + ex.Message, true);
            }
        }

        // ===== Mở hoặc activate file đích =====
        // ===== Mở file đích (không activate window) =====
        private Excel.Workbook OpenOrActivateDestFile(string path)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(path) || !System.IO.File.Exists(path)) return null;

                Excel.Workbook wb = null;
                foreach (Excel.Workbook w in app.Workbooks)
                    if (string.Equals(w.FullName, path, StringComparison.OrdinalIgnoreCase))
                    { wb = w; break; }

                if (wb == null)
                    wb = app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: false, AddToMru: false);

                lastDestWb = wb;
                return wb;
            }
            catch { return null; }
        }

        // ===== Nạp sheet từ file đích =====
        private void LoadDestSheets()
        {
            try
            {
                string path = settings.DestFilePath;
                if (string.IsNullOrWhiteSpace(path))
                {
                    SetStatus("Chưa cấu hình File đích. Bấm 'Chọn file...' trước.", true);
                    return;
                }

                var names = AutoBtvtService.GetSheetNames(app, path);
                cbDestSheet.Items.Clear();
                foreach (var n in names) cbDestSheet.Items.Add(n);

                if (names.Count > 0)
                {
                    if (!string.IsNullOrWhiteSpace(settings.DestSheetName) &&
                        names.Contains(settings.DestSheetName))
                    {
                        cbDestSheet.SelectedItem = settings.DestSheetName;
                    }
                    else
                    {
                        cbDestSheet.SelectedIndex = 0;
                        settings.DestSheetName = names[0];
                        AutoBtvtService.SaveSettings(settings);
                    }
                    lblConfig.Text = BuildConfigSummary();
                    SetStatus($"Đã nạp {names.Count} sheet từ File đích.", false);
                }
                else SetStatus("Không đọc được sheet từ File đích.", true);
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi nạp sheet đích: " + ex.Message, true);
            }
        }

        // ===== Chọn ô bắt đầu ghi (mở file + chuyển sang sheet đích TRƯỚC khi Hide) =====
        private void PickDestStartCell()
        {
            Excel.Workbook targetWb = null;
            Excel.Worksheet targetSh = null;
            try
            {
                if (string.IsNullOrWhiteSpace(settings.DestFilePath) ||
                    !System.IO.File.Exists(settings.DestFilePath))
                {
                    SetStatus("Chưa chọn File đích. Bấm 'Chọn file...' trước.", true);
                    return;
                }

                // 1) Mở / lấy file đích
                targetWb = OpenOrActivateDestFile(settings.DestFilePath);
                if (targetWb == null)
                {
                    SetStatus("Không mở được file đích. Kiểm tra file có bị khóa không.", true);
                    return;
                }

                // 2) Đảm bảo window hiển thị + bình thường
                try
                {
                    foreach (Excel.Window w in targetWb.Windows)
                    {
                        try { w.Visible = true; } catch { }
                        try { w.WindowState = Excel.XlWindowState.xlNormal; } catch { }
                    }
                }
                catch { }

                // 3) Tìm sheet đích (fallback sheet 1 nếu không có)
                try
                {
                    if (!string.IsNullOrWhiteSpace(settings.DestSheetName))
                        targetSh = targetWb.Worksheets[settings.DestSheetName] as Excel.Worksheet;
                    if (targetSh == null && targetWb.Worksheets.Count > 0)
                        targetSh = targetWb.Worksheets[1] as Excel.Worksheet;
                }
                catch { targetSh = null; }

                // 4) Ẩn form trước khi activate Excel
                TopMost = false;
                Hide();
                Thread.Sleep(200);

                // 5) Hiển thị Excel
                try { app.Visible = true; } catch { }
                try
                {
                    if (app.WindowState == Excel.XlWindowState.xlMinimized)
                        app.WindowState = Excel.XlWindowState.xlNormal;
                }
                catch { }

                // 6) Activate window của file đích (trước khi chuyển sheet)
                try
                {
                    if (targetWb.Windows.Count > 0)
                    {
                        try { targetWb.Windows[1].Visible = true; } catch { }
                        try { targetWb.Windows[1].WindowState = Excel.XlWindowState.xlNormal; } catch { }
                        try { targetWb.Windows[1].Activate(); } catch { }
                    }
                    try { targetWb.Activate(); } catch { }
                }
                catch { }

                // 7) CHUYỂN SANG SHEET ĐÍCH + scroll + chọn ô hiện tại
                try
                {
                    if (targetSh != null)
                    {
                        targetSh.Activate();

                        try
                        {
                            string cellAddr = string.IsNullOrWhiteSpace(settings.DestStartCell)
                                ? "A1" : settings.DestStartCell;

                            Excel.Range r = null;
                            try { r = targetSh.Range[cellAddr]; } catch { }
                            if (r != null)
                            {
                                // Scroll + chọn ô để user thấy vị trí
                                try
                                {
                                    string addr = "'" + targetSh.Name.Replace("'", "''") + "'!" + cellAddr;
                                    app.Goto(addr, true);
                                }
                                catch { }
                                try { r.Select(); } catch { }
                                AutoBtvtService.ReleaseCom(r);
                            }
                        }
                        catch { }
                    }
                }
                catch { }

                // ===== MỚI =====
                // 8) Đảm bảo ActiveWindow của Excel là file đích
                try
                {
                    // Activate window của file đích qua collection Windows
                    if (targetWb.Windows != null && targetWb.Windows.Count > 0)
                    {
                        try { targetWb.Windows[1].Activate(); } catch { }
                    }

                    // Fallback: dùng Application.ActiveWindow (không dùng Workbook.ActiveWindow)
                    if (app.ActiveWindow != null)
                        app.ActiveWindow.Activate();
                }
                catch { }

                // 9) InputBox — bây giờ sheet đích đang hiện
                Excel.Range cell = app.InputBox(
                    "Chọn ô ĐẦU TIÊN cần ghi dữ liệu trong file đích (VD A1)",
                    "Ô bắt đầu ghi (file đích)",
                    string.IsNullOrWhiteSpace(settings.DestStartCell) ? "A1" : settings.DestStartCell,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    settings.DestStartCell = cell.Address[false, false].Replace("$", "");
                    txtDestStart.Text = settings.DestStartCell;
                    AutoBtvtService.SaveSettings(settings);

                    // Nếu user pick ở sheet khác → cập nhật Sheet đích
                    try
                    {
                        if (cell.Worksheet != null)
                        {
                            string sn = cell.Worksheet.Name;
                            if (!string.Equals(sn, settings.DestSheetName, StringComparison.Ordinal))
                            {
                                settings.DestSheetName = sn;
                                if (cbDestSheet != null)
                                {
                                    if (!cbDestSheet.Items.Contains(sn)) cbDestSheet.Items.Add(sn);
                                    cbDestSheet.SelectedItem = sn;
                                }
                                AutoBtvtService.SaveSettings(settings);
                            }
                        }
                    }
                    catch { }

                    AutoBtvtService.ReleaseCom(cell);
                    lblConfig.Text = BuildConfigSummary();
                    SetStatus($"Đã chọn ô bắt đầu ghi: {settings.DestStartCell}", false);
                }
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi chọn ô bắt đầu ghi: " + ex.Message, true);
            }
            finally
            {
                TopMost = false;
                Show();
                Activate();
                BringToFront();
            }
        }

        // ===== Xóa hết dữ liệu sheet đích (cả nội dung + màu sắc + format) =====
        private void BtnClearDestSheet_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(settings.DestFilePath) ||
                    !System.IO.File.Exists(settings.DestFilePath))
                {
                    SetStatus("Chưa chọn File đích. Bấm 'Chọn file...' trước.", true);
                    return;
                }
                if (string.IsNullOrWhiteSpace(settings.DestSheetName))
                {
                    SetStatus("Chưa chọn Sheet đích.", true);
                    return;
                }

                var dr = MessageBox.Show(
                    $"Xóa toàn bộ dữ liệu + màu sắc + định dạng trong sheet '{settings.DestSheetName}'?\n\n" +
                    $"File: {System.IO.Path.GetFileName(settings.DestFilePath)}\n" +
                    "Hành động này KHÔNG THỂ HOÀN TÁC.\n\nTiếp tục?",
                    "Xác nhận xóa sheet đích",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning,
                    MessageBoxDefaultButton.Button2);

                if (dr != DialogResult.Yes) return;

                // Mở + activate file đích
                Excel.Workbook targetWb = OpenOrActivateDestFile(settings.DestFilePath);
                if (targetWb == null)
                {
                    SetStatus("Không mở được File đích.", true);
                    return;
                }

                Excel.Worksheet dstWs = null;
                try { dstWs = (Excel.Worksheet)targetWb.Worksheets[settings.DestSheetName]; }
                catch { }
                if (dstWs == null)
                {
                    SetStatus($"Sheet '{settings.DestSheetName}' không tồn tại trong file đích.", true);
                    return;
                }

                lastDestWs = dstWs;
                lastDestWb = targetWb;

                bool oldScreen = app.ScreenUpdating;
                bool oldAlerts = app.DisplayAlerts;
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;

                try
                {
                    // 1) Xóa ListObjects (Excel Tables) nếu có — tránh còn style
                    try
                    {
                        for (int i = dstWs.ListObjects.Count; i >= 1; i--)
                        {
                            try { dstWs.ListObjects[i].Delete(); } catch { }
                        }
                    }
                    catch { }

                    // 2) Xử lý vùng used range
                    Excel.Range used = null;
                    try
                    {
                        used = dstWs.UsedRange;
                        if (used != null)
                        {
                            // Bỏ merge cells
                            try { used.UnMerge(); } catch { }

                            // Xóa conditional formatting
                            try { used.FormatConditions.Delete(); } catch { }

                            // Clear tất cả (content + format + comment + hyperlink)
                            used.Clear();

                            // Bỏ fill màu
                            try { used.Interior.Pattern = Excel.XlPattern.xlPatternNone; } catch { }
                            try { used.Interior.ColorIndex = Excel.XlColorIndex.xlColorIndexNone; } catch { }

                            // Reset font màu + bold
                            try { used.Font.ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic; } catch { }
                            try { used.Font.Bold = false; } catch { }

                            // Bỏ border
                            try { used.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone; } catch { }
                        }
                    }
                    finally
                    {
                        if (used != null) AutoBtvtService.ReleaseCom(used);
                    }

                    // 3) Nếu UsedRange trống (sheet mới) → vẫn clear toàn bộ cells
                    try
                    {
                        if (dstWs.UsedRange == null || dstWs.UsedRange.Cells.Count == 0)
                            dstWs.Cells.Clear();
                    }
                    catch { }

                    // 4) Reset cột Dòng đích
                    foreach (var it in items) it.DestStartRow = -1;
                    PopulateGrid();
                }
                finally
                {
                    app.ScreenUpdating = oldScreen;
                    app.DisplayAlerts = oldAlerts;
                }

                try { targetWb.Activate(); } catch { }
                try { dstWs.Activate(); } catch { }

                SetStatus($"Đã xóa trắng sheet '{settings.DestSheetName}'.", false);
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi xóa sheet đích: " + ex.Message, true);
            }
        }

        // ===== BTVT template ẩn trong session =====
        private Excel.Workbook EnsureBtvtTemplateOpen()
        {
            if (btvtTemplateWb != null)
            {
                try
                {
                    var _ = btvtTemplateWb.Name;
                    return btvtTemplateWb;
                }
                catch { btvtTemplateWb = null; btvtTemplateOpenedByUs = false; }
            }

            if (string.IsNullOrWhiteSpace(settings.BtvtFilePath) ||
                !System.IO.File.Exists(settings.BtvtFilePath))
                return null;

            try
            {
                foreach (Excel.Workbook wb in app.Workbooks)
                {
                    if (string.Equals(wb.FullName, settings.BtvtFilePath, StringComparison.OrdinalIgnoreCase))
                    {
                        btvtTemplateWb = wb;
                        btvtTemplateOpenedByUs = false;
                        return wb;
                    }
                }
            }
            catch { }

            bool oldScreen = app.ScreenUpdating;
            bool oldAlerts = app.DisplayAlerts;
            app.ScreenUpdating = false;
            app.DisplayAlerts = false;
            try
            {
                btvtTemplateWb = app.Workbooks.Open(
                    settings.BtvtFilePath,
                    UpdateLinks: 0,
                    ReadOnly: true,
                    AddToMru: false);
                btvtTemplateOpenedByUs = true;

                try
                {
                    foreach (Excel.Window w in btvtTemplateWb.Windows)
                        w.Visible = false;
                }
                catch { }

                try
                {
                    if (wsQuote != null && wsQuote.Parent is Excel.Workbook wbQuote)
                        try { wbQuote.Activate(); } catch { }
                    try { wsQuote.Activate(); } catch { }
                }
                catch { }
            }
            catch { btvtTemplateWb = null; btvtTemplateOpenedByUs = false; }
            finally
            {
                app.ScreenUpdating = oldScreen;
                app.DisplayAlerts = oldAlerts;
            }

            return btvtTemplateWb;
        }

        // Lấy workbook của sheet báo giá (không dùng ActiveWorkbook để tránh nhầm khi user đổi active)
        private Excel.Workbook GetQuoteWorkbook()
        {
            try
            {
                if (wsQuote != null && wsQuote.Parent is Excel.Workbook wb)
                    return wb;
            }
            catch { }
            try { return app.ActiveWorkbook; } catch { return null; }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try
            {
                if (btvtTemplateWb != null && btvtTemplateOpenedByUs)
                {
                    try { btvtTemplateWb.Close(false); } catch { }
                }
            }
            catch { }
            try { btvtTemplateWb = null; btvtTemplateOpenedByUs = false; } catch { }
            base.OnFormClosed(e);
        }

        private void UpdateRowHighlight(int rowIndex)
        {
            if (dgvItems == null || rowIndex < 0 || rowIndex >= dgvItems.Rows.Count) return;
            if (rowIndex >= items.Count) return;

            var item = items[rowIndex];
            var style = dgvItems.Rows[rowIndex].DefaultCellStyle;

            if (!item.IsValid && item.IsSelected)
            {
                style.BackColor = C_RowWarn;
                style.ForeColor = C_DangerFg;
            }
            else if (!item.IsValid)
            {
                style.BackColor = C_RowError;
                style.ForeColor = C_DangerFg;
            }
            else if (!item.IsSelected)
            {
                style.BackColor = C_SecondaryBg;
                style.ForeColor = C_TextMuted;
            }
            else
            {
                style.BackColor = C_White;
                style.ForeColor = C_Text;
            }
        }

        private void UpdateCount()
        {
            int validSelected = items.Count(x => x.IsSelected && x.IsValid);
            int invalidSelected = items.Count(x => x.IsSelected && !x.IsValid);
            int totalValid = items.Count(x => x.IsValid);
            lblCount.Text =
                $"{validSelected}/{totalValid} hợp lệ + {invalidSelected} mục Bước 6 | Tổng {items.Count} dòng";
        }

        private string BuildConfigSummary()
        {
            var s = settings;
            return $"Sheet BG: {wsQuote.Name} | 1a: {s.QuoteStartCell} | 1b: {s.QuoteEndCol} | " +
                   $"EndCap: {s.QuoteEndCapCol} | Seal: {s.QuoteSealTypeCol} | Bearing: {s.QuoteBearingCol} | " +
                   $"3b: {s.ClassifyCol1}/{s.ClassifyCol2}/{s.FormulaCol} | " +
                   $"3d: {s.BtvtIndexCol}+{s.BtvtShiftCols} → {s.BtvtBlockEndCol} | " +
                   $"B6: {(s.CopyFallbackMissing ? "ON" : "OFF")} | " +
                   $"Đích: {s.DestSheetName}!{s.DestStartCell}";
        }

        private void ReloadItems()
        {
            if (string.Equals(settings.QuoteSealTypeCol, settings.QuoteBearingCol, StringComparison.OrdinalIgnoreCase) ||
                AutoBtvtService.ColIndexFromLetter(settings.QuoteEndCol) < AutoBtvtService.GetMaxConfiguredColIndex(settings))
            {
                AutoBtvtService.AutoDetectQuoteColumns(wsQuote, settings);
                AutoBtvtService.SaveSettings(settings);
            }

            var oldDest = items.Where(x => x.DestStartRow > 0)
                               .GroupBy(x => x.Name)
                               .ToDictionary(g => g.Key, g => g.First().DestStartRow);
            var oldSelected = items.GroupBy(x => x.Name)
                                   .ToDictionary(g => g.Key, g => g.First().IsSelected);

            items = AutoBtvtService.DetectQuoteItems(wsQuote, settings);
            items = items.Where(x => !AutoBtvtService.IsStopKeyword(x.Name, settings)).ToList();

            foreach (var it in items)
            {
                if (oldDest.TryGetValue(it.Name, out int dr)) it.DestStartRow = dr;
                if (oldSelected.TryGetValue(it.Name, out bool sel)) it.IsSelected = sel;
            }

            ReclassifyAll();
            lblConfig.Text = BuildConfigSummary();

            if (items.Count == 0)
                SetStatus("Chưa đọc được tên. Bấm '1. Chọn ô bắt đầu (1a)' và chọn ô tên đầu tiên (VD B9).", true);
        }

        private void ReclassifyAll()
        {
            Excel.Workbook wbBtvt = EnsureBtvtTemplateOpen();

            foreach (var it in items)
            {
                bool wasSelected = it.IsSelected;

                AutoBtvtService.LoadQuoteRowData(wsQuote, it, settings);
                AutoBtvtService.ApplyClassification(it, settings);

                it.BtvtIndexRow = -1;
                it.BtvtBlockStartRow = -1;
                it.BtvtBlockEndRow = -1;

                if (wbBtvt != null && it.IsValid && !string.IsNullOrEmpty(it.RollerSheet))
                {
                    Excel.Worksheet btvtWs = null;
                    try { btvtWs = (Excel.Worksheet)wbBtvt.Worksheets[it.RollerSheet]; }
                    catch { }

                    if (btvtWs != null)
                    {
                        var blk = AutoBtvtService.FindBtvtBlock_Step3d(btvtWs, it, settings);
                        if (blk != null)
                        {
                            it.BtvtIndexRow = blk.IndexRow;
                            it.BtvtBlockStartRow = blk.StartRow;
                            it.BtvtBlockEndRow = blk.EndRow;
                            it.BtvtBlockEndCol = blk.EndCol;
                        }
                        else
                        {
                            it.ErrorMessage = "Không dò được block 3d trên BTVT";
                        }
                    }
                    else
                    {
                        it.ErrorMessage = $"Không có sheet '{it.RollerSheet}' trong BTVT";
                    }
                }

                it.IsSelected = it.IsValid ? true : wasSelected;
            }

            PopulateGrid();
        }

        private void PopulateGrid()
        {
            dgvItems.Rows.Clear();
            foreach (var it in items)
            {
                string status;
                if (!it.IsValid)
                    status = it.ErrorMessage + " → Pick để copy bảng mẫu (Bước 6)";
                else if (it.BtvtBlockStartRow > 0)
                    status = $"OK | Index {it.BtvtIndexRow} | {it.BtvtBlockRowCount} dòng";
                else
                    status = "OK";

                int rIdx = dgvItems.Rows.Add(
                    it.IsSelected,
                    it.RowIndex,
                    it.Name,
                    it.SealType ?? "",
                    it.EndCap ?? "",
                    it.Bearing ?? "",
                    it.RollerSheet ?? "",
                    it.EndCapType ?? "",
                    it.BearingGroup ?? "",
                    it.RollerSize ?? "",
                    it.BtvtIndexRow > 0 ? it.BtvtIndexRow.ToString() : "",
                    it.BtvtBlockRowCount > 0 ? it.BtvtBlockRowCount.ToString() : "",
                    it.DestStartRow > 0 ? it.DestStartRow.ToString() : "",
                    status
                );
                dgvItems.Rows[rIdx].Height = dataRowHeight;
                UpdateRowHighlight(rIdx);
            }
            UpdateCount();
        }

        private void DgvItems_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= items.Count) return;
            if (e.ColumnIndex != 0) return;

            var item = items[e.RowIndex];
            bool check = dgvItems.Rows[e.RowIndex].Cells[0].Value is bool b && b;

            item.IsSelected = check;
            dgvItems.Rows[e.RowIndex].Cells[0].Value = check;
            UpdateRowHighlight(e.RowIndex);
            UpdateCount();
        }

        private void SetAllSelected(bool check)
        {
            for (int i = 0; i < items.Count; i++)
            {
                items[i].IsSelected = check;
                dgvItems.Rows[i].Cells[0].Value = check;
                UpdateRowHighlight(i);
            }
            UpdateCount();
        }

        private void BtnPickStart_Click(object sender, EventArgs e)
        {
            try
            {
                TopMost = false;
                Hide();
                Thread.Sleep(150);
                ActivateExcel();

                Excel.Range cell = app.InputBox(
                    "Chọn ô ĐẦU TIÊN chứa tên vật tư (VD B9)",
                    "Ô bắt đầu đọc tên (1a)",
                    string.IsNullOrWhiteSpace(settings.QuoteStartCell) ? "B9" : settings.QuoteStartCell,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    settings.QuoteStartCell = cell.Address[false, false].Replace("$", "");
                    settings.QuoteNameCol = AutoBtvtService.ColLetterFromIndex(cell.Column);
                    AutoBtvtService.SaveSettings(settings);
                    AutoBtvtService.ReleaseCom(cell);
                    ReloadItems();
                    SetStatus($"Đã chọn ô bắt đầu: {settings.QuoteStartCell}", false);
                }
            }
            catch { }
            finally
            {
                TopMost = false;
                Show();
                Activate();
                BringToFront();
            }
        }

        private void BtnPickEndCol_Click(object sender, EventArgs e)
        {
            try
            {
                TopMost = false;
                Hide();
                Thread.Sleep(150);
                ActivateExcel();

                string def = string.IsNullOrWhiteSpace(settings.QuoteEndCol) ? "AY1" : settings.QuoteEndCol + "1";
                Excel.Range cell = app.InputBox(
                    "Chọn 1 ô thuộc CỘT CUỐI cần đọc dữ liệu (VD AY1)",
                    "Cột cuối đọc dữ liệu (1b)",
                    def, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    settings.QuoteEndCol = AutoBtvtService.ColLetterFromIndex(cell.Column);
                    AutoBtvtService.SaveSettings(settings);
                    AutoBtvtService.ReleaseCom(cell);
                    lblConfig.Text = BuildConfigSummary();
                    SetStatus($"Đã chọn cột cuối: {settings.QuoteEndCol}", false);
                }
            }
            catch { }
            finally
            {
                TopMost = false;
                Show();
                Activate();
                BringToFront();
            }
        }

        // ===== Activate Excel, ưu tiên workbook báo giá =====
        private void ActivateExcel()
        {
            try
            {
                app.Visible = true;
                if (app.WindowState == Excel.XlWindowState.xlMinimized)
                    app.WindowState = Excel.XlWindowState.xlNormal;

                // Ưu tiên activate workbook của sheet báo giá (không phụ thuộc ActiveWindow)
                try
                {
                    if (wsQuote != null && wsQuote.Parent is Excel.Workbook wbQ)
                    {
                        try { wbQ.Activate(); } catch { }
                        try { wsQuote.Activate(); } catch { }
                    }
                }
                catch { }

                // Fallback: nếu ActiveWindow tồn tại thì activate
                try
                {
                    if (app.ActiveWindow != null)
                        app.ActiveWindow.Activate();
                }
                catch { }
            }
            catch { }
        }

        private void BtnSettings_Click(object sender, EventArgs e)
        {
            using (var cfg = new AutoBtvtSettingsForm(app, settings))
            {
                this.Hide();
                if (cfg.ShowDialog() == DialogResult.OK)
                {
                    AutoBtvtService.SaveSettings(settings);
                }
                this.Show();
                this.Activate();

                try
                {
                    if (btvtTemplateWb != null && btvtTemplateOpenedByUs &&
                        !string.Equals(btvtTemplateWb.FullName, settings.BtvtFilePath, StringComparison.OrdinalIgnoreCase))
                    {
                        try { btvtTemplateWb.Close(false); } catch { }
                        btvtTemplateWb = null;
                        btvtTemplateOpenedByUs = false;
                    }
                }
                catch { }

                ReloadItems();
                SetStatus("Đã cập nhật cấu hình.", false);
            }
        }

        private void BtnStep5Settings_Click(object sender, EventArgs e)
        {
            bool wasVis = this.Visible;
            try
            {
                this.Hide();
                using (var frm = new AutoBtvtStep5SettingsForm(app, settings))
                {
                    frm.Owner = this;
                    if (frm.ShowDialog() == DialogResult.OK)
                        AutoBtvtService.SaveSettings(settings);
                }
            }
            finally
            {
                if (wasVis) this.Show();
                this.Activate();
            }
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            var selected = items.Where(x => x.IsSelected).ToList();
            if (selected.Count == 0)
            {
                SetStatus("Chưa chọn mục nào.", true);
                return;
            }

            if (selected.Any(x => !x.IsValid) && !settings.CopyFallbackMissing)
            {
                var dr = MessageBox.Show(
                    "Có mục không hợp lệ đã chọn nhưng Bước 6 đang TẮT.\nBật Bước 6 để copy bảng mẫu?",
                    "Bước 6", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dr == DialogResult.Yes)
                {
                    settings.CopyFallbackMissing = true;
                    AutoBtvtService.SaveSettings(settings);
                }
                else
                {
                    selected = selected.Where(x => x.IsValid).ToList();
                    if (selected.Count == 0)
                    {
                        SetStatus("Không có mục hợp lệ nào để chạy.", true);
                        return;
                    }
                }
            }

            if (string.IsNullOrWhiteSpace(settings.BtvtFilePath) ||
                !System.IO.File.Exists(settings.BtvtFilePath))
            {
                SetStatus("Chưa cấu hình file BTVT mẫu (nội bộ). Vào 'Cấu hình' → Chọn file BTVT.", true);
                return;
            }

            if (string.IsNullOrWhiteSpace(settings.DestFilePath) ||
                !System.IO.File.Exists(settings.DestFilePath))
            {
                SetStatus("Chưa chọn File đích. Bấm 'Chọn file...' cạnh File đích.", true);
                return;
            }

            // Đồng bộ UI → settings
            if (!string.IsNullOrWhiteSpace(txtDestFile.Text))
            {
                string v = txtDestFile.Text.Trim();
                if (!string.Equals(v, settings.DestFilePath, StringComparison.Ordinal))
                {
                    settings.DestFilePath = v;
                    AutoBtvtService.SaveSettings(settings);
                }
            }
            if (!string.IsNullOrWhiteSpace(txtDestStart.Text))
            {
                string v = txtDestStart.Text.Trim().Replace("$", "");
                if (!string.Equals(v, settings.DestStartCell, StringComparison.Ordinal))
                {
                    settings.DestStartCell = v;
                    AutoBtvtService.SaveSettings(settings);
                }
            }
            if (!string.IsNullOrWhiteSpace(cbDestSheet.Text))
            {
                string v = cbDestSheet.Text.Trim();
                if (!string.Equals(v, settings.DestSheetName, StringComparison.Ordinal))
                {
                    settings.DestSheetName = v;
                    AutoBtvtService.SaveSettings(settings);
                }
            }

            try
            {
                Excel.Workbook btvtWb = EnsureBtvtTemplateOpen();
                if (btvtWb == null)
                {
                    SetStatus("Không mở được file BTVT nguồn nội bộ.", true);
                    return;
                }

                Excel.Workbook quoteWb = GetQuoteWorkbook();
                if (quoteWb == null)
                {
                    SetStatus("Không xác định được file báo giá.", true);
                    return;
                }

                Excel.Worksheet dstWs = AutoBtvtService.EnsureDestinationSheet(app, quoteWb, settings);
                if (dstWs == null)
                {
                    SetStatus("Không mở được File đích. Kiểm tra: (1) File đích khác file báo giá, (2) sheet đích hợp lệ.", true);
                    return;
                }

                lastDestWs = dstWs;
                lastDestWb = dstWs.Parent as Excel.Workbook;

                var res = AutoBtvtService.ApplyToDestination(app, quoteWb, btvtWb, dstWs, selected, settings);

                // Refresh grid trước khi MessageBox
                PopulateGrid();

                // Tìm dòng nhỏ nhất vừa copy
                int firstRow = int.MaxValue;
                foreach (var it in selected)
                    if (it.DestStartRow > 0 && it.DestStartRow < firstRow) firstRow = it.DestStartRow;

                // Scroll Excel tới vị trí đã ghi TRƯỚC khi hiện MessageBox
                try
                {
                    if (lastDestWb != null)
                    {
                        try
                        {
                            foreach (Excel.Window w in lastDestWb.Windows)
                            {
                                try { w.Visible = true; } catch { }
                                try { w.WindowState = Excel.XlWindowState.xlNormal; } catch { }
                            }
                        }
                        catch { }
                        try { lastDestWb.Activate(); } catch { }
                    }
                    try { dstWs.Activate(); } catch { }

                    if (firstRow != int.MaxValue)
                    {
                        try
                        {
                            string addr = "'" + dstWs.Name.Replace("'", "''") + "'!A" + firstRow;
                            app.Goto(addr, true);
                        }
                        catch { }
                        try
                        {
                            var r = dstWs.Range["A" + firstRow];
                            try { r.Select(); } catch { }
                            AutoBtvtService.ReleaseCom(r);
                        }
                        catch { }
                    }
                }
                catch { }

                string msg =
                    $"Hoàn tất!\n" +
                    $"- Copy block BTVT (3d): {res.CopiedBlocks} block / {res.CopiedRows} dòng\n" +
                    $"- Copy bảng mẫu cho mục thiếu dữ liệu (Bước 6): {res.CopiedTemplateBlocks}\n" +
                    $"- Bỏ qua: {res.SkippedItems}\n" +
                    $"- File đích: {System.IO.Path.GetFileName(settings.DestFilePath)}\n" +
                    $"- Sheet đích: {settings.DestSheetName}!{settings.DestStartCell}";

                if (firstRow != int.MaxValue)
                    msg += $"\n- Đã di chuyển tới dòng {firstRow}.";

                if (res.TemplateItems != null && res.TemplateItems.Count > 0)
                    msg += "\n- Bảng mẫu đã ghi:\n  " + string.Join("\n  ", res.TemplateItems.Take(8));

                if (res.Errors.Count > 0)
                    msg += $"\n- Chi tiết ({res.Errors.Count}):\n  " + string.Join("\n  ", res.Errors.Take(8));

                MessageBox.Show(msg, "Kết quả", MessageBoxButtons.OK, MessageBoxIcon.Information);

                // Sau khi đóng MessageBox → form chính hiện lên trên cùng (không bị khuất sau Excel)
                try
                {
                    this.Show();
                    this.WindowState = FormWindowState.Normal;
                    this.Activate();
                    this.BringToFront();
                }
                catch { }
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi thực thi: " + ex.Message, true);
            }
        }

        private void BtnFillStep5_Click(object sender, EventArgs e)
        {
            var copiedItems = items.Where(x => x.DestStartRow > 0).ToList();
            if (copiedItems.Count == 0)
            {
                MessageBox.Show(
                    "Chưa có vị trí dòng đích. Hãy bấm 'CHẠY BƯỚC 4+6' trước, sau đó mới điền dữ liệu Bước 5.",
                    "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            AutoBtvtFillDataForm frm = null;
            try
            {
                Excel.Workbook quoteWb = GetQuoteWorkbook();
                Excel.Worksheet dstWs = lastDestWs
                    ?? AutoBtvtService.EnsureDestinationSheet(app, quoteWb, settings);

                if (dstWs == null)
                {
                    MessageBox.Show("Không xác định được sheet đích cho Bước 5.", "Thông báo");
                    return;
                }

                // Trước khi mở form Bước 5: activate file đích + sheet đích + scroll tới dòng đầu
                try
                {
                    int firstRow = int.MaxValue;
                    foreach (var it in copiedItems)
                        if (it.DestStartRow > 0 && it.DestStartRow < firstRow) firstRow = it.DestStartRow;

                    if (lastDestWb != null)
                    {
                        try
                        {
                            foreach (Excel.Window w in lastDestWb.Windows)
                            {
                                try { w.Visible = true; } catch { }
                                try { w.WindowState = Excel.XlWindowState.xlNormal; } catch { }
                            }
                        }
                        catch { }
                        try { lastDestWb.Activate(); } catch { }
                    }
                    try { dstWs.Activate(); } catch { }

                    if (firstRow != int.MaxValue)
                    {
                        try
                        {
                            string addr = "'" + dstWs.Name.Replace("'", "''") + "'!A" + firstRow;
                            app.Goto(addr, true);
                        }
                        catch { }
                        try
                        {
                            var r = dstWs.Range["A" + firstRow];
                            try { r.Select(); } catch { }
                            AutoBtvtService.ReleaseCom(r);
                        }
                        catch { }
                    }
                }
                catch { }

                this.Hide();
                frm = new AutoBtvtFillDataForm(app, wsQuote, copiedItems, settings, dstWs);
                frm.Owner = this;
                var dr = frm.ShowDialog();

                if (dr == DialogResult.Abort)
                {
                    // "Đóng (thoát)" → đóng cả chuỗi form
                    this.Close();
                    return;
                }

                // Quay về form chính (kể cả khi user bấm X hoặc "Quay về form chính")
                this.Show();
                this.WindowState = FormWindowState.Normal;
                this.Activate();
                this.BringToFront();

                SetStatus($"Đã hoàn tất điền dữ liệu Bước 5 cho {copiedItems.Count} mục.", false);
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi mở Bước 5: " + ex.Message, true);
                try
                {
                    this.Show();
                    this.WindowState = FormWindowState.Normal;
                    this.Activate();
                    this.BringToFront();
                }
                catch { }
            }
            finally
            {
                try { frm?.Dispose(); } catch { }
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
                Height = 30,
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = fg,
                Font = FixedUi.CreateFont(11F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.MouseEnter += (s, e) => btn.BackColor = hover;
            btn.MouseLeave += (s, e) => btn.BackColor = bg;
            return btn;
        }
    }
}