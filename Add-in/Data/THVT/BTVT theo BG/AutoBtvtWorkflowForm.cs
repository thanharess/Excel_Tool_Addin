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
        private Label lblCount;
        private Label lblConfig;
        private Label statusLabel;
        private System.Windows.Forms.Timer statusTimer;

        private readonly float dataDpiScale;
        private readonly int dataRowHeight;

        private Excel.Worksheet lastDestWs;
        private Excel.Workbook lastDestWb;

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

            dataDpiScale = Math.Max(1f, FixedUi.GetDpiScale());
            dataRowHeight = (int)Math.Round(24 * dataDpiScale);

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(13F);

            Text = "Auto BTVT - Bước 1a/1b → 2 → 3a/3b/3c/3d → 4/6 → 5";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(1260, 720);
            MinimumSize = new Size(1050, 520);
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

            dgvItems = new DataGridView
            {
                Location = new Point(marginLeft, 100),
                Size = new Size(contentWidth, 520),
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

            // Ẩn 2 cột không cần thiết (yêu cầu trước)
            dgvItems.Columns["Seal"].Visible = false;
            dgvItems.Columns["EndCap"].Visible = false;

            dgvItems.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgvItems.IsCurrentCellDirty)
                    dgvItems.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            dgvItems.CellValueChanged += DgvItems_CellValueChanged;

            lblCount = new Label
            {
                Text = "0 mục được chọn",
                Location = new Point(marginLeft, 636),
                MaximumSize = new Size(560, 0),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                AutoSize = true,
                ForeColor = C_Primary,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold)
            };

            // ===== 3 nút cuối — sắp từ phải sang trái, KHÔNG chồng nhau =====
            int yButtons = 630;
            int gap = 8;

            var btnExecute = MakeFlatButton("CHẠY BƯỚC 4+6", 460,
                C_Primary, C_White, C_PrimaryHover);
            btnExecute.Height = 38;
            btnExecute.Location = new Point(ClientSize.Width - marginLeft - 460, yButtons);
            btnExecute.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnExecute.Click += BtnExecute_Click;

            var btnStep5Config = MakeFlatButton("Cấu hình Bước 5", 170,
                Color.FromArgb(107, 114, 128), C_White, Color.FromArgb(75, 85, 99));
            btnStep5Config.Height = 38;
            btnStep5Config.Location = new Point(btnExecute.Left - 170 - gap, yButtons);
            btnStep5Config.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnStep5Config.Click += BtnStep5Settings_Click;

            var btnFillStep5 = MakeFlatButton("Bước 5: Điền dữ liệu mới", 210,
                Color.FromArgb(5, 150, 105), C_White, Color.FromArgb(4, 120, 87));
            btnFillStep5.Height = 38;
            btnFillStep5.Location = new Point(btnStep5Config.Left - 210 - gap, yButtons);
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
                dgvItems, lblCount, btnFillStep5, btnStep5Config, btnExecute, statusLabel
            });

            ReloadItems();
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
            return $"Sheet: {wsQuote.Name} | 1a: {s.QuoteStartCell} | 1b: {s.QuoteEndCol} | " +
                   $"EndCap: {s.QuoteEndCapCol} | Seal: {s.QuoteSealTypeCol} | Bearing: {s.QuoteBearingCol} | " +
                   $"3b: {s.ClassifyCol1}/{s.ClassifyCol2}/{s.FormulaCol} | " +
                   $"3d: {s.BtvtIndexCol}+{s.BtvtShiftCols} → {s.BtvtBlockEndCol} | " +
                   $"B6: {(s.CopyFallbackMissing ? "ON" : "OFF")} | " +
                   $"Đích: {s.DestMode} ({s.DestSheetName}!{s.DestStartCell})";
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
            Excel.Workbook wbBtvt = null;
            try
            {
                if (!string.IsNullOrWhiteSpace(settings.BtvtFilePath) &&
                    System.IO.File.Exists(settings.BtvtFilePath))
                {
                    foreach (Excel.Workbook wb in app.Workbooks)
                        if (string.Equals(wb.FullName, settings.BtvtFilePath, StringComparison.OrdinalIgnoreCase))
                        { wbBtvt = wb; break; }
                    if (wbBtvt == null) wbBtvt = app.Workbooks.Open(settings.BtvtFilePath);
                }
                else wbBtvt = app.ActiveWorkbook;
            }
            catch { }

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

        private void ActivateExcel()
        {
            try
            {
                app.Visible = true;
                if (app.WindowState == Excel.XlWindowState.xlMinimized)
                    app.WindowState = Excel.XlWindowState.xlNormal;
                if (app.ActiveWindow != null)
                    app.ActiveWindow.Activate();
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
                ReloadItems();
                SetStatus("Đã cập nhật cấu hình.", false);
            }
        }

        // ===== Nút Cấu hình Bước 5 (khôi phục) =====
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

            try
            {
                Excel.Workbook quoteWb = app.ActiveWorkbook;
                Excel.Workbook btvtWb = quoteWb;

                if (!string.IsNullOrWhiteSpace(settings.BtvtFilePath) &&
                    System.IO.File.Exists(settings.BtvtFilePath))
                {
                    btvtWb = null;
                    foreach (Excel.Workbook wb in app.Workbooks)
                        if (string.Equals(wb.FullName, settings.BtvtFilePath, StringComparison.OrdinalIgnoreCase))
                        { btvtWb = wb; break; }
                    if (btvtWb == null) btvtWb = app.Workbooks.Open(settings.BtvtFilePath);
                }

                Excel.Worksheet dstWs = AutoBtvtService.EnsureDestinationSheet(app, quoteWb, settings);
                if (dstWs == null) { SetStatus("Không mở được sheet đích.", true); return; }

                lastDestWs = dstWs;
                lastDestWb = dstWs.Parent as Excel.Workbook;

                var res = AutoBtvtService.ApplyToDestination(app, quoteWb, btvtWb, dstWs, selected, settings);

                string msg =
                    $"Hoàn tất!\n" +
                    $"- Copy block BTVT (3d): {res.CopiedBlocks} block / {res.CopiedRows} dòng\n" +
                    $"- Copy bảng mẫu cho mục thiếu dữ liệu (Bước 6): {res.CopiedTemplateBlocks}\n" +
                    $"- Bỏ qua: {res.SkippedItems}";

                if (res.TemplateItems != null && res.TemplateItems.Count > 0)
                    msg += "\n- Bảng mẫu đã ghi:\n  " + string.Join("\n  ", res.TemplateItems.Take(8));

                if (res.Errors.Count > 0)
                    msg += $"\n- Chi tiết ({res.Errors.Count}):\n  " + string.Join("\n  ", res.Errors.Take(8));

                MessageBox.Show(msg, "Kết quả", MessageBoxButtons.OK, MessageBoxIcon.Information);
                PopulateGrid();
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
                Excel.Workbook quoteWb = app.ActiveWorkbook;
                Excel.Worksheet dstWs = lastDestWs
                    ?? AutoBtvtService.EnsureDestinationSheet(app, quoteWb, settings);

                if (dstWs == null)
                {
                    MessageBox.Show("Không xác định được sheet đích cho Bước 5.", "Thông báo");
                    return;
                }

                if (lastDestWb != null)
                {
                    try { lastDestWb.Activate(); } catch { }
                }

                this.Hide();
                frm = new AutoBtvtFillDataForm(app, wsQuote, copiedItems, settings, dstWs);
                frm.Owner = this;
                var dr = frm.ShowDialog();

                // Nếu bấm nút "Đóng" trong form Bước 5 → đóng luôn form chính (1 phát tắt cả chuỗi)
                if (dr == DialogResult.Abort)
                {
                    this.Close();
                    return;
                }

                this.Show();
                this.Activate();
                SetStatus($"Đã hoàn tất điền dữ liệu Bước 5 cho {copiedItems.Count} mục.", false);
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi mở Bước 5: " + ex.Message, true);
                try { this.Show(); this.Activate(); } catch { }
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

        private void InitializeComponent()
        {
            this.SuspendLayout();
            // 
            // AutoBtvtWorkflowForm
            // 
            this.ClientSize = new System.Drawing.Size(284, 261);
            this.Name = "AutoBtvtWorkflowForm";
            this.Load += new System.EventHandler(this.AutoBtvtWorkflowForm_Load);
            this.ResumeLayout(false);

        }

        private void AutoBtvtWorkflowForm_Load(object sender, EventArgs e)
        {

        }
    }
}