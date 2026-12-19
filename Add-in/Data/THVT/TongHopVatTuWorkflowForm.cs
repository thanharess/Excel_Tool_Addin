using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.data
{
    internal static class FixedUi
    {
        public static Font CreateFont(float pixelSize, FontStyle style = FontStyle.Regular)
        {
            return new Font("Segoe UI", pixelSize, style, GraphicsUnit.Pixel);
        }

        public static float GetDpiScale()
        {
            using (var g = Graphics.FromHwnd(IntPtr.Zero))
            {
                return g.DpiX / 96f;
            }
        }
    }

    public sealed class TongHopVatTuWorkflowCommand : ExcelCommandBase
    {
        private readonly Excel.Application app;

        public TongHopVatTuWorkflowCommand(Excel.Application app)
        {
            this.app = app;
        }

        public void Execute()
        {
            try
            {
                TongHopSettings settings = TongHopVatTuService.LoadSettings();

                Excel.Range targetRange = TongHopVatTuService.NormalizeSelectedColumnRange(
                    app, out Excel.Worksheet wsSrc, out int selectedCol);

                if (targetRange == null || wsSrc == null)
                {
                    MessageBox.Show("Cần chọn cột, vùng dữ liệu cột chứa tên cần tổng hợp dữ liệu", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                int maxDataRow = TongHopVatTuService.GetMaxDataRow(
                    wsSrc, selectedCol, settings.SrcSumCol1, settings.SrcSumCol2);
                List<string> uniqueNames = TongHopVatTuService.ExtractUniqueNamesExact(targetRange);

                if (uniqueNames.Count == 0)
                {
                    MessageBox.Show("Nội dung thông báo...", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                using (var form = new TongHopVatTuWorkflowForm(app, wsSrc, uniqueNames, maxDataRow, settings))
                {
                    form.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("Tổng hợp vật tư THCL -> Mẫu THVT", ex);
            }
        }
    }

    internal sealed class TongHopVatTuWorkflowForm : Form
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
        private static readonly Color C_UncheckedRowBg = Color.FromArgb(254, 226, 226);

        private readonly Excel.Application app;
        private readonly Excel.Worksheet wsSrc;
        private readonly List<string> baseUniqueNames;
        private readonly int maxSrcRow;
        private readonly TongHopSettings settings;
        private readonly HashSet<string> secondColSet;

        // Scale riêng cho vùng dữ liệu (DataGridView)
        private readonly float dataDpiScale;
        private readonly int dataRowHeight;
        private readonly int dataHeaderHeight;

        private CheckBox chkSkipGroupHeader;
        private ComboBox cbSort;
        private DataGridView dgvItems;
        private Button btnMoveUp;
        private Button btnMoveDown;
        private Button btnMoveTop;
        private Button btnMoveBottom;
        private Label lblCount;
        private Label lblConfigSummary;
        private Label statusLabel;
        private System.Windows.Forms.Timer statusTimer;
        private bool isPopulatingGrid;

        public TongHopVatTuWorkflowForm(
            Excel.Application app,
            Excel.Worksheet wsSrc,
            List<string> uniqueNames,
            int maxSrcRow,
            TongHopSettings settings)
        {
            this.app = app;
            this.wsSrc = wsSrc;
            this.baseUniqueNames = uniqueNames;
            this.maxSrcRow = maxSrcRow;
            this.settings = settings ?? new TongHopSettings();
            this.secondColSet = new HashSet<string>(
                this.settings.SecondRefItems ?? new List<string>(),
                StringComparer.Ordinal);
            ApplyClusterSecondColToSet();

            dataDpiScale = Math.Max(1f, FixedUi.GetDpiScale());
            dataRowHeight = (int)Math.Round(26 * dataDpiScale);
            dataHeaderHeight = (int)Math.Round(26 * dataDpiScale);

            // Cố định form + menu, không cho WinForms tự scale theo màn hình
            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(13F);

            Text = "Tổng Hợp Vật Tư Con Lăn";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(740, 630); // 625 -> 630 để đủ chỗ thở phía dưới
            MinimumSize = new Size(680, 410); // hạ min height để form thu gọn được khi ít mục
            BackColor = C_FormBg;
            TopMost = true;

            int marginLeft = 22;
            int contentWidth = 696;
            int actionColX = marginLeft + contentWidth - 125;
            int gridWidth = actionColX - marginLeft - 12;

            var lblTitle = new Label
            {
                Text = "TỔNG HỢP VẬT TƯ CON LĂN TỰ ĐỘNG",
                Font = FixedUi.CreateFont(21F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(marginLeft, 12)
            };

            var lblSubTitle = new Label
            {
                Text = $"Sheet nguồn: {wsSrc.Name}  |  MaxRow: {maxSrcRow}",
                Font = FixedUi.CreateFont(12F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(marginLeft + 2, 44)
            };

            var grpB1 = new GroupBox
            {
                Text = "Lọc tên, sắp xếp, cài đặt",
                Location = new Point(marginLeft, 68),
                Size = new Size(contentWidth, 88),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                ForeColor = C_Text
            };

            chkSkipGroupHeader = new CheckBox
            {
                Text = "Bỏ qua dòng tiêu đề, khoảng trắng (VD: \"1, Con lăn...\", \"2, Con lăn...\")",
                Checked = this.settings.SkipGroupHeader,
                Location = new Point(15, 22),
                AutoSize = true,
                ForeColor = C_Text
            };
            chkSkipGroupHeader.CheckedChanged += (s, e) => { this.settings.SkipGroupHeader = chkSkipGroupHeader.Checked; RefreshList(); };

            var lblSort = new Label
            {
                Text = "Sắp xếp:",
                Location = new Point(15, 53),
                AutoSize = true,
                ForeColor = C_Text
            };

            cbSort = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(82, 50),
                Width = 235
            };
            cbSort.Items.AddRange(new object[]
            {
                "Theo cụm ưu tiên",
                "Giữ thứ tự gốc",
                "Tên A - Z",
                "Tên Z - A"
            });
            cbSort.SelectedIndex = Math.Max(0, Math.Min(3, this.settings.SortMode));
            cbSort.SelectedIndexChanged += (s, e) => { this.settings.SortMode = cbSort.SelectedIndex; RefreshList(); };

            Color clusterBg = Color.FromArgb(59, 130, 246);
            Color clusterHover = Color.FromArgb(37, 99, 235);

            Color settingsBg = Color.FromArgb(71, 85, 105);
            Color settingsHover = Color.FromArgb(51, 65, 85);

            var btnManageClusters = MakeFlatButton("Sắp xếp, chọn cột dữ liệu", 180, clusterBg, Color.White, clusterHover);
            btnManageClusters.Location = new Point(330, 48);
            btnManageClusters.Height = 29;
            btnManageClusters.Click += BtnManageClusters_Click;

            var btnOpenSettings = MakeFlatButton("Cài đặt", 100, settingsBg, Color.White, settingsHover);
            btnOpenSettings.Location = new Point(520, 48);
            btnOpenSettings.Height = 29;
            btnOpenSettings.Click += BtnOpenSettings_Click;

            grpB1.Controls.AddRange(new Control[] { chkSkipGroupHeader, lblSort, cbSort, btnManageClusters, btnOpenSettings });

            var lblList = new Label
            {
                Text = "Danh sách tên vật tư không trùng (Chỉ ghi các mục được tích chọn):",
                Location = new Point(marginLeft, 164),
                AutoSize = true,
                ForeColor = C_Text,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            dgvItems = new DataGridView
            {
                Location = new Point(marginLeft, 190),
                Size = new Size(gridWidth, 285),//chỉnh form dataGridView cao thấp
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeColumns = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                ColumnHeadersVisible = true,
                ColumnHeadersHeight = dataHeaderHeight,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BorderStyle = BorderStyle.FixedSingle,
                BackgroundColor = C_White,
                GridColor = Color.FromArgb(229, 231, 235),

                // Vùng data được scale theo DPI màn hình
                Font = FixedUi.CreateFont(13.5F * dataDpiScale),
                RowTemplate = { Height = dataRowHeight }
            };
            dgvItems.EnableHeadersVisualStyles = false;
            dgvItems.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = C_SecondaryBg,
                ForeColor = C_Text,
                Font = FixedUi.CreateFont(12F * dataDpiScale, FontStyle.Bold),
                Alignment = DataGridViewContentAlignment.MiddleCenter
            };

            var colSelect = new DataGridViewCheckBoxColumn
            {
                Name = "SelectItem",
                HeaderText = "Chọn",
                Width = (int)Math.Round(48 * dataDpiScale),
                ThreeState = false,
                FalseValue = false,
                TrueValue = true
            };
            var colName = new DataGridViewTextBoxColumn
            {
                Name = "ItemName",
                HeaderText = "Tên vật tư",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleLeft }
            };
            var colUseSecond = new DataGridViewCheckBoxColumn
            {
                Name = "UseCol2",
                HeaderText = "Theo m",
                Width = (int)Math.Round(58 * dataDpiScale),
                ThreeState = false,
                FalseValue = false,
                TrueValue = true
            };
            dgvItems.Columns.AddRange(colSelect, colName, colUseSecond);

            dgvItems.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgvItems.IsCurrentCellDirty)
                    dgvItems.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            dgvItems.CellValueChanged += DgvItems_CellValueChanged;

            btnMoveUp = MakeFlatButton("Lên ▲", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveUp.Location = new Point(actionColX, 190);
            btnMoveUp.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveUp.Click += (s, e) => MoveItemUp();

            btnMoveDown = MakeFlatButton("Xuống ▼", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveDown.Location = new Point(actionColX, 232);
            btnMoveDown.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveDown.Click += (s, e) => MoveItemDown();

            btnMoveTop = MakeFlatButton("Lên đầu ⤒", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveTop.Location = new Point(actionColX, 274);
            btnMoveTop.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveTop.Click += (s, e) => MoveItemToIndex(0);

            btnMoveBottom = MakeFlatButton("Xuống cuối ⤓", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveBottom.Location = new Point(actionColX, 316);
            btnMoveBottom.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveBottom.Click += (s, e) => MoveItemToIndex(dgvItems.Rows.Count - 1);

            var btnCheckAll = MakeFlatButton("Chọn tất cả", 115, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCheckAll.Location = new Point(marginLeft, 487);
            btnCheckAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnCheckAll.Click += (s, e) => SetAllSelected(true);

            var btnUncheckAll = MakeFlatButton("Bỏ chọn", 115, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnUncheckAll.Location = new Point(marginLeft + 125, 487);
            btnUncheckAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnUncheckAll.Click += (s, e) => SetAllSelected(false);

            lblCount = new Label
            {
                Text = "0 mục được chọn",
                Location = new Point(marginLeft + 255, 495),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                AutoSize = true,
                ForeColor = C_Primary,
                Font = FixedUi.CreateFont(13.5F, FontStyle.Bold)
            };

            Color bgCustom = Color.FromArgb(16, 120, 200);
            Color hoverCustom = Color.FromArgb(5, 150, 105);
            Color fgCustom = Color.White;

            var btnPickStartOutside = MakeFlatButton("Chọn ô đầu ra", 130, bgCustom, fgCustom, hoverCustom);
            btnPickStartOutside.Location = new Point(marginLeft + contentWidth - 130, 534); // 522 -> 534
            btnPickStartOutside.Height = 30;
            btnPickStartOutside.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnPickStartOutside.Click += BtnPickStart_Click;

            lblConfigSummary = new Label
            {
                Text = "",
                Location = new Point(marginLeft, 531), // 519 -> 531 (cách đáy nút trên ~10px)
                Size = new Size(contentWidth - 135, 36),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                ForeColor = C_TextMuted,
                Font = FixedUi.CreateFont(11.5F, FontStyle.Italic)
            };

            var btnExecute = MakeFlatButton("CHẠY XỬ LÝ (CHÈN DÒNG, ĐIỀN TÊN)", contentWidth, C_Primary, C_White, C_PrimaryHover);
            btnExecute.Location = new Point(marginLeft, 575); 
            btnExecute.Height = 38;
            btnExecute.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            btnExecute.Click += BtnExecute_Click;

            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 18,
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
                lblTitle, lblSubTitle,
                grpB1, lblList, dgvItems, btnMoveUp, btnMoveDown, btnMoveTop, btnMoveBottom,
                btnCheckAll, btnUncheckAll, lblCount,
                lblConfigSummary, btnPickStartOutside, btnExecute, statusLabel
            });

            RefreshList();
            UpdateConfigSummary();
        }

        private void MoveItemToIndex(int targetIdx)
        {
            if (dgvItems.CurrentRow == null || dgvItems.Rows.Count <= 1) return;
            int idx = dgvItems.CurrentRow.Index;
            if (targetIdx < 0 || targetIdx >= dgvItems.Rows.Count || idx == targetIdx) return;

            isPopulatingGrid = true;
            bool sel = dgvItems.Rows[idx].Cells[0].Value is bool b0 && b0;
            object name = dgvItems.Rows[idx].Cells[1].Value;
            bool col2 = dgvItems.Rows[idx].Cells[2].Value is bool b2 && b2;

            dgvItems.Rows.RemoveAt(idx);
            dgvItems.Rows.Insert(targetIdx, sel, name, col2);
            dgvItems.Rows[targetIdx].Height = dataRowHeight;
            UpdateRowHighlight(targetIdx);
            dgvItems.ClearSelection();
            dgvItems.Rows[targetIdx].Selected = true;
            dgvItems.CurrentCell = dgvItems.Rows[targetIdx].Cells[1];
            dgvItems.FirstDisplayedScrollingRowIndex = Math.Max(0, targetIdx - 2);
            isPopulatingGrid = false;
        }

        private void DgvItems_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (isPopulatingGrid || e.RowIndex < 0 || e.RowIndex >= dgvItems.Rows.Count) return;

            if (e.ColumnIndex == 0)
            {
                UpdateRowHighlight(e.RowIndex);
                UpdateCount();
            }
            else if (e.ColumnIndex == 2)
            {
                string itemName = dgvItems.Rows[e.RowIndex].Cells[1].Value?.ToString() ?? string.Empty;
                bool isCol2 = dgvItems.Rows[e.RowIndex].Cells[2].Value is bool b && b;
                if (!string.IsNullOrEmpty(itemName))
                {
                    if (isCol2) secondColSet.Add(itemName);
                    else secondColSet.Remove(itemName);

                    settings.SecondRefItems = secondColSet.ToList();
                    TongHopVatTuService.SaveSettings(settings);
                    UpdateConfigSummary();
                }
            }
        }

        private void UpdateRowHighlight(int rowIndex)
        {
            if (dgvItems == null || rowIndex < 0 || rowIndex >= dgvItems.Rows.Count) return;

            bool isSelected = dgvItems.Rows[rowIndex].Cells[0].Value is bool b && b;
            DataGridViewCellStyle style = dgvItems.Rows[rowIndex].DefaultCellStyle;

            if (!isSelected)
            {
                style.BackColor = C_UncheckedRowBg;
                style.ForeColor = Color.FromArgb(127, 29, 29);
            }
            else
            {
                style.BackColor = C_White;
                style.ForeColor = C_Text;
            }
        }

        private void ApplyClusterSecondColToSet()
        {
            var secondClusters = new HashSet<string>(
                settings.SecondRefClusters ?? new List<string>(),
                StringComparer.OrdinalIgnoreCase);

            bool isUnlistedSelected = secondClusters.Contains(TongHopVatTuService.UnlistedClusterLabel);

            foreach (string name in baseUniqueNames)
            {
                bool isUnlisted;
                TongHopVatTuService.GetPriorityRank(
                    name,
                    settings.PriorityClusters,
                    settings.ShowAndSortUnlistedGroup,
                    out isUnlisted);

                if (isUnlisted)
                {
                    if (isUnlistedSelected) secondColSet.Add(name);
                    else secondColSet.Remove(name);
                    continue;
                }

                string prefix = TongHopVatTuService.ExtractClusterPrefix(name);
                bool matchedCheckedCluster = false;

                foreach (string cluster in secondClusters)
                {
                    if (string.Equals(cluster, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (name.StartsWith(cluster, StringComparison.OrdinalIgnoreCase) ||
                        prefix.Equals(cluster, StringComparison.OrdinalIgnoreCase) ||
                        prefix.IndexOf(cluster, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        matchedCheckedCluster = true;
                        break;
                    }
                }

                if (matchedCheckedCluster) secondColSet.Add(name);
                else secondColSet.Remove(name);
            }
        }

        private void SyncFromClusterManager(List<string> clusters, List<string> checkedClusters, bool showUnlisted)
        {
            settings.PriorityClusters = clusters;
            settings.ShowAndSortUnlistedGroup = showUnlisted;
            settings.SecondRefClusters = checkedClusters;
            ApplyClusterSecondColToSet();
            settings.SecondRefItems = secondColSet.ToList();
            TongHopVatTuService.SaveSettings(settings);
            RefreshList();
            UpdateConfigSummary();
        }

        private void BtnPickStart_Click(object sender, EventArgs e)
        {
            try
            {
                this.TopMost = false;
                this.Hide();
                Thread.Sleep(150);

                Excel.Range cell = app.InputBox(
                    "Chọn ô đầu tiên bắt đầu điền danh sách vật tư tại bảng đích (ví dụ B8)",
                    "Vị trí ô bắt đầu",
                    settings.StartCellAddress, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    settings.StartCellAddress = cell.Address[false, false];
                    if (cell.Worksheet != null)
                        settings.DestSheetName = cell.Worksheet.Name;
                    TongHopVatTuService.SaveSettings(settings);
                    TongHopVatTuService.ReleaseCom(cell);
                    UpdateConfigSummary();
                    SetStatus($"Đã chọn ô bắt đầu: {settings.StartCellAddress} ({settings.DestSheetName})", false);
                }
            }
            catch { }
            finally
            {
                this.TopMost = true;
                this.Show();
                this.Activate();
                this.BringToFront();
            }
        }

        private void UpdateConfigSummary()
        {
            string d1 = TongHopVatTuService.SanitizeColumnLetter(settings.DestCol1, "J");
            string d2 = TongHopVatTuService.SanitizeColumnLetter(settings.DestCol2, "K");
            string s1 = TongHopVatTuService.SanitizeColumnLetter(settings.SrcSumCol1, "F");
            string s2 = TongHopVatTuService.SanitizeColumnLetter(settings.SrcSumCol2, "I");
            string refCol = TongHopVatTuService.SanitizeColumnLetter(settings.RefTargetCol, "D");
            string stopCol = TongHopVatTuService.SanitizeColumnLetter(settings.StopScanCol, "A");
            string stopMarker = string.IsNullOrWhiteSpace(settings.StopMarkerText) ? "Ghi chú" : settings.StopMarkerText.Trim();
            string sumText = settings.WriteFooterSum ? "Có SUM dưới" : "Không SUM";

            var extras = new List<string> { $"Dừng@{stopCol}: \"{stopMarker}\"" };
            if (settings.MaxInsertRows > 0) extras.Add($"Max dòng: {settings.MaxInsertRows}");
            if (settings.MaxCopyCols > 0) extras.Add($"Max cột: {settings.MaxCopyCols}");
            int c2ItemCount = secondColSet?.Count ?? 0;
            if (c2ItemCount > 0) extras.Add($"Theo m: {c2ItemCount} mục");

            string extraStr = extras.Count > 0 ? "  |  " + string.Join(" | ", extras) : "";

            lblConfigSummary.Text =
                $"Đích: {settings.DestSheetName} ({settings.StartCellAddress})  |  Cột {refCol}  |  " +
                $"SL/mm: {d1}←{s1}  |  Mét: {d2}←{s2}  |  {sumText}{extraStr}";
        }

        private void BtnOpenSettings_Click(object sender, EventArgs e)
        {
            using (var cfgForm = new TongHopSettingsForm(settings))
            {
                this.TopMost = false;
                if (cfgForm.ShowDialog(this) == DialogResult.OK)
                {
                    TongHopVatTuService.SaveSettings(settings);
                    UpdateConfigSummary();
                    SetStatus("Đã lưu cài đặt chèn dòng và cột.", false);
                }
                this.TopMost = true;
                this.Activate();
            }
        }

        private void BtnManageClusters_Click(object sender, EventArgs e)
        {
            var currentList = new List<string>(settings.PriorityClusters ?? TongHopVatTuService.DefaultPriorityClusters);
            if (!currentList.Any(x => string.Equals(x, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase)))
            {
                currentList.Add(TongHopVatTuService.UnlistedClusterLabel);
            }

            using (var mgr = new PriorityGroupManagerForm(
                currentList,
                settings.ShowAndSortUnlistedGroup,
                settings.SecondRefClusters,
                (clusters, checkedClusters, showUnlisted) =>
                {
                    SyncFromClusterManager(clusters, checkedClusters, showUnlisted);
                    SetStatus("Đã đồng bộ tích cột (theo m) sang bảng chính.", false);
                }))
            {
                this.TopMost = false;
                if (mgr.ShowDialog(this) == DialogResult.OK)
                {
                    SyncFromClusterManager(mgr.ResultClusters, mgr.ResultSecondRefClusters, mgr.ShowAndSortUnlistedGroup);
                    cbSort.SelectedIndex = 0;
                    SetStatus("Đã lưu danh sách ưu tiên và đồng bộ tích cột (theo m).", false);
                }
                this.TopMost = true;
                this.Activate();
            }
        }

        private void RefreshList()
        {
            var uncheckedSet = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < dgvItems.Rows.Count; i++)
            {
                bool isSel = dgvItems.Rows[i].Cells[0].Value is bool b && b;
                string name = dgvItems.Rows[i].Cells[1].Value?.ToString() ?? string.Empty;
                if (!isSel && !string.IsNullOrEmpty(name))
                    uncheckedSet.Add(name);
            }

            IEnumerable<string> query = baseUniqueNames;
            if (chkSkipGroupHeader.Checked)
                query = query.Where(x => !TongHopVatTuService.IsGroupHeader(x));

            List<string> list = TongHopVatTuService.SortItems(
                query,
                cbSort.SelectedIndex,
                settings.PriorityClusters,
                settings.ShowAndSortUnlistedGroup);

            isPopulatingGrid = true;
            dgvItems.Rows.Clear();
            foreach (var item in list)
            {
                bool isSelected = !uncheckedSet.Contains(item);
                bool isCol2 = secondColSet.Contains(item);
                int rowIdx = dgvItems.Rows.Add(isSelected, item, isCol2);
                dgvItems.Rows[rowIdx].Height = dataRowHeight;
                UpdateRowHighlight(rowIdx);
            }
            isPopulatingGrid = false;
            UpdateCount();
        }

        private void MoveItemUp()
        {
            if (dgvItems.CurrentRow == null) return;
            int idx = dgvItems.CurrentRow.Index;
            if (idx > 0)
            {
                isPopulatingGrid = true;
                bool sel = dgvItems.Rows[idx].Cells[0].Value is bool b0 && b0;
                object name = dgvItems.Rows[idx].Cells[1].Value;
                bool col2 = dgvItems.Rows[idx].Cells[2].Value is bool b2 && b2;

                dgvItems.Rows.RemoveAt(idx);
                dgvItems.Rows.Insert(idx - 1, sel, name, col2);
                dgvItems.Rows[idx - 1].Height = dataRowHeight;
                UpdateRowHighlight(idx - 1);
                dgvItems.CurrentCell = dgvItems.Rows[idx - 1].Cells[1];
                isPopulatingGrid = false;
            }
        }

        private void MoveItemDown()
        {
            if (dgvItems.CurrentRow == null) return;
            int idx = dgvItems.CurrentRow.Index;
            if (idx >= 0 && idx < dgvItems.Rows.Count - 1)
            {
                isPopulatingGrid = true;
                bool sel = dgvItems.Rows[idx].Cells[0].Value is bool b0 && b0;
                object name = dgvItems.Rows[idx].Cells[1].Value;
                bool col2 = dgvItems.Rows[idx].Cells[2].Value is bool b2 && b2;

                dgvItems.Rows.RemoveAt(idx);
                dgvItems.Rows.Insert(idx + 1, sel, name, col2);
                dgvItems.Rows[idx + 1].Height = dataRowHeight;
                UpdateRowHighlight(idx + 1);
                dgvItems.CurrentCell = dgvItems.Rows[idx + 1].Cells[1];
                isPopulatingGrid = false;
            }
        }

        private void SetAllSelected(bool check)
        {
            isPopulatingGrid = true;
            for (int i = 0; i < dgvItems.Rows.Count; i++)
            {
                dgvItems.Rows[i].Cells[0].Value = check;
                UpdateRowHighlight(i);
            }
            isPopulatingGrid = false;
            UpdateCount();
        }

        private void UpdateCount()
        {
            if (lblCount.IsDisposed) return;
            int count = 0;
            for (int i = 0; i < dgvItems.Rows.Count; i++)
            {
                if (dgvItems.Rows[i].Cells[0].Value is bool b && b)
                    count++;
            }
            lblCount.Text = $"{count} mục được chọn";
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            var selectedNames = new List<string>();
            var activeSecondColSet = new HashSet<string>(StringComparer.Ordinal);

            for (int i = 0; i < dgvItems.Rows.Count; i++)
            {
                bool isSel = dgvItems.Rows[i].Cells[0].Value is bool b0 && b0;
                string name = dgvItems.Rows[i].Cells[1].Value?.ToString() ?? string.Empty;
                bool isCol2 = dgvItems.Rows[i].Cells[2].Value is bool b2 && b2;

                if (!string.IsNullOrEmpty(name))
                {
                    if (isSel) selectedNames.Add(name);
                    if (isCol2) activeSecondColSet.Add(name);
                }
            }

            if (selectedNames.Count == 0)
            {
                SetStatus("Vui lòng chọn ít nhất 1 tên vật tư để xử lý.", true);
                return;
            }

            settings.SkipGroupHeader = chkSkipGroupHeader.Checked;
            settings.SortMode = cbSort.SelectedIndex;
            settings.SecondRefItems = activeSecondColSet.ToList();
            TongHopVatTuService.SaveSettings(settings);

            try
            {
                TongHopApplyResult result = TongHopVatTuService.ApplyToDestinationSheet(
                    app, wsSrc, maxSrcRow, selectedNames, settings, activeSecondColSet);

                string sumInfo = settings.WriteFooterSum
                    ? $"\n- Dòng tổng SUM: dòng {result.TotalRowIndex} ({settings.DestCol1}{result.TotalRowIndex}, {settings.DestCol2}{result.TotalRowIndex})"
                    : "";

                string capWarning = result.WrittenNamesCount < selectedNames.Count
                    ? $"\n- Đã giới hạn ghi {result.WrittenNamesCount}/{selectedNames.Count} mục theo mức chèn tối đa ({settings.MaxInsertRows} dòng)."
                    : "";

                MessageBox.Show(
                    $"Hoàn tất!\n- Đã điền: {result.WrittenNamesCount} tên vật tư\n- Chèn thêm: {result.InsertedRowsCount} hàng\n- Ghi công thức: {result.FormulaRowsCount} dòng{sumInfo}{capWarning}",
                    "Thành công",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                this.Close();
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi thực thi: " + ex.Message, true);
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
                Height = 34,
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = fg,
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.MouseEnter += (s, e) => btn.BackColor = hover;
            btn.MouseLeave += (s, e) => btn.BackColor = bg;
            return btn;
        }
    }

    internal sealed class TongHopSettingsForm : Form
    {
        private readonly TongHopSettings settings;

        private TextBox txtStartCell;
        private TextBox txtDestSheet;
        private TextBox txtRefTargetCol;
        private ComboBox cbColDRef;
        private TextBox txtDstCol1;
        private TextBox txtSrcCol1;
        private TextBox txtDstCol2;
        private TextBox txtSrcCol2;
        private TextBox txtMaxInsertRows;
        private TextBox txtMaxCopyCols;
        private TextBox txtStopScanCol;
        private TextBox txtStopMarkerText;
        private CheckBox chkWriteFormulas;
        private CheckBox chkWriteFooterSum;

        public TongHopSettingsForm(TongHopSettings settings)
        {
            this.settings = settings;

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(13F);

            Text = "Cài Đặt Chèn Dòng và Cột";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(580, 565);
            BackColor = Color.FromArgb(249, 250, 251);

            var lblStart = new Label
            {
                Text = "Ô bắt đầu:",
                Location = new Point(18, 22),
                AutoSize = true
            };

            txtStartCell = new TextBox
            {
                Location = new Point(98, 19),
                Width = 72,
                Text = settings.StartCellAddress,
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13.5F, FontStyle.Bold)
            };

            var lblSheet = new Label
            {
                Text = "Sheet đích:",
                Location = new Point(190, 22),
                AutoSize = true
            };

            txtDestSheet = new TextBox
            {
                Location = new Point(268, 19),
                Width = 294,
                Text = settings.DestSheetName
            };

            var lblRefCol = new Label
            {
                Text = "Cột tham chiếu:",
                Location = new Point(18, 60),
                AutoSize = true
            };

            txtRefTargetCol = new TextBox
            {
                Location = new Point(130, 57),
                Width = 40,
                Text = TongHopVatTuService.SanitizeColumnLetter(settings.RefTargetCol, "D"),
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            var lblColD = new Label
            {
                Text = "= lấy theo:",
                Location = new Point(182, 60),
                AutoSize = true
            };

            cbColDRef = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(268, 57),
                Width = 294
            };
            cbColDRef.Items.AddRange(new object[] { "1 > số lượng,mm", "2 > theo mét" });
            cbColDRef.SelectedIndex = settings.ColDReferencesCol1 ? 0 : 1;

            var grpType1 = new GroupBox
            {
                Text = "1 > số lượng,mm",
                Location = new Point(18, 102),
                Size = new Size(544, 68),
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold)
            };

            var lblDst1 = new Label
            {
                Text = "Cột đích:",
                Location = new Point(14, 30),
                AutoSize = true,
                Font = FixedUi.CreateFont(12.5F)
            };

            txtDstCol1 = new TextBox
            {
                Location = new Point(78, 27),
                Width = 48,
                Text = settings.DestCol1,
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            var lblSrc1 = new Label
            {
                Text = "Cột nguồn lấy dữ liệu tổng hợp:",
                Location = new Point(142, 30),
                AutoSize = true,
                Font = FixedUi.CreateFont(12.5F)
            };

            txtSrcCol1 = new TextBox
            {
                Location = new Point(362, 27),
                Width = 48,
                Text = settings.SrcSumCol1,
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            grpType1.Controls.AddRange(new Control[] { lblDst1, txtDstCol1, lblSrc1, txtSrcCol1 });

            var grpType2 = new GroupBox
            {
                Text = "2 > theo mét",
                Location = new Point(18, 180),
                Size = new Size(544, 68),
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold)
            };

            var lblDst2 = new Label
            {
                Text = "Cột đích:",
                Location = new Point(14, 30),
                AutoSize = true,
                Font = FixedUi.CreateFont(12.5F)
            };

            txtDstCol2 = new TextBox
            {
                Location = new Point(78, 27),
                Width = 48,
                Text = settings.DestCol2,
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            var lblSrc2 = new Label
            {
                Text = "Cột nguồn lấy dữ liệu tổng hợp:",
                Location = new Point(142, 30),
                AutoSize = true,
                Font = FixedUi.CreateFont(12.5F)
            };

            txtSrcCol2 = new TextBox
            {
                Location = new Point(362, 27),
                Width = 48,
                Text = settings.SrcSumCol2,
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            grpType2.Controls.AddRange(new Control[] { lblDst2, txtDstCol2, lblSrc2, txtSrcCol2 });

            chkWriteFormulas = new CheckBox
            {
                Text = "Ghi công thức cho các cột đã chọn từ dòng đầu đến dòng cuối",
                Checked = settings.WriteFormulas,
                Location = new Point(18, 264),
                AutoSize = true
            };

            chkWriteFooterSum = new CheckBox
            {
                Text = "Tự động ghi thêm 1 ô SUM tổng ngay dưới cột đích để kiểm tra",
                Checked = settings.WriteFooterSum,
                Location = new Point(18, 294),
                AutoSize = true
            };

            var lblMaxInsert = new Label
            {
                Text = "Giới hạn số dòng copy chèn tối đa (0 = không giới hạn):",
                Location = new Point(18, 328),
                AutoSize = true
            };

            txtMaxInsertRows = new TextBox
            {
                Location = new Point(362, 325),
                Width = 72,
                Text = Math.Max(0, settings.MaxInsertRows).ToString(),
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            var lblMaxCols = new Label
            {
                Text = "Giới hạn số cột copy chèn tối đa (0 = cả dòng):",
                Location = new Point(18, 362),
                AutoSize = true
            };

            txtMaxCopyCols = new TextBox
            {
                Location = new Point(362, 359),
                Width = 72,
                Text = Math.Max(0, settings.MaxCopyCols).ToString(),
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            var lblStopCol = new Label
            {
                Text = "Cột rà dừng (VD: A):",
                Location = new Point(18, 396),
                AutoSize = true
            };

            txtStopScanCol = new TextBox
            {
                Location = new Point(168, 393),
                Width = 42,
                Text = TongHopVatTuService.SanitizeColumnLetter(settings.StopScanCol, "A"),
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(13F, FontStyle.Bold)
            };

            var lblStopVal = new Label
            {
                Text = "Giá trị dừng:",
                Location = new Point(226, 396),
                AutoSize = true
            };

            txtStopMarkerText = new TextBox
            {
                Location = new Point(316, 393),
                Width = 246,
                Text = string.IsNullOrWhiteSpace(settings.StopMarkerText) ? "Ghi chú" : settings.StopMarkerText
            };

            var btnSave = new Button
            {
                Text = "Lưu cài đặt",
                Location = new Point(320, 508),
                Size = new Size(130, 36),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold)
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += BtnSave_Click;

            var btnCancel = new Button
            {
                Text = "Hủy",
                Location = new Point(460, 508),
                Size = new Size(102, 36)
            };
            btnCancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[]
            {
                lblStart, txtStartCell, lblSheet, txtDestSheet,
                lblRefCol, txtRefTargetCol, lblColD, cbColDRef,
                grpType1, grpType2, chkWriteFormulas, chkWriteFooterSum,
                lblMaxInsert, txtMaxInsertRows, lblMaxCols, txtMaxCopyCols,
                lblStopCol, txtStopScanCol, lblStopVal, txtStopMarkerText,
                btnSave, btnCancel
            });
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            string startAddr = txtStartCell.Text?.Trim();
            if (string.IsNullOrEmpty(startAddr))
            {
                MessageBox.Show("Vui lòng nhập ô bắt đầu (ví dụ: B8).", "Thông báo");
                return;
            }

            if (!int.TryParse(txtMaxInsertRows.Text?.Trim(), out int maxIns) || maxIns < 0)
            {
                MessageBox.Show("Giới hạn số dòng copy chèn phải là số nguyên >= 0 (0 = không giới hạn).", "Thông báo");
                return;
            }

            if (!int.TryParse(txtMaxCopyCols.Text?.Trim(), out int maxCols) || maxCols < 0)
            {
                MessageBox.Show("Giới hạn số cột copy chèn phải là số nguyên >= 0 (0 = cả dòng).", "Thông báo");
                return;
            }

            settings.StartCellAddress = startAddr;
            settings.DestSheetName = string.IsNullOrWhiteSpace(txtDestSheet.Text) ? "Mẫu THVT" : txtDestSheet.Text.Trim();
            settings.RefTargetCol = TongHopVatTuService.SanitizeColumnLetter(txtRefTargetCol.Text, "D");
            settings.ColDReferencesCol1 = cbColDRef.SelectedIndex == 0;
            settings.DestCol1 = TongHopVatTuService.SanitizeColumnLetter(txtDstCol1.Text, "J");
            settings.SrcSumCol1 = TongHopVatTuService.SanitizeColumnLetter(txtSrcCol1.Text, "F");
            settings.DestCol2 = TongHopVatTuService.SanitizeColumnLetter(txtDstCol2.Text, "K");
            settings.SrcSumCol2 = TongHopVatTuService.SanitizeColumnLetter(txtSrcCol2.Text, "I");
            settings.WriteFormulas = chkWriteFormulas.Checked;
            settings.WriteFooterSum = chkWriteFooterSum.Checked;
            settings.MaxInsertRows = maxIns;
            settings.MaxCopyCols = maxCols;
            settings.StopScanCol = TongHopVatTuService.SanitizeColumnLetter(txtStopScanCol.Text, "A");
            settings.StopMarkerText = string.IsNullOrWhiteSpace(txtStopMarkerText.Text) ? "Ghi chú" : txtStopMarkerText.Text.Trim();

            DialogResult = DialogResult.OK;
            Close();
        }
    }

    internal sealed class PriorityGroupManagerForm : Form
    {
        private readonly DataGridView dgvClusters;
        private readonly TextBox txtNewCluster;
        private readonly CheckBox chkShowUnlistedGroup;
        private readonly CheckBox chkAutoSyncToMain;
        private readonly Button btnUp;
        private readonly Button btnDown;
        private readonly Button btnTop;
        private readonly Button btnBottom;
        private readonly Button btnRemove;
        private readonly Action<List<string>, List<string>, bool> onSyncToMain;
        private bool isLoadingRows;

        public List<string> ResultClusters { get; private set; }
        public bool ShowAndSortUnlistedGroup { get; private set; }
        public List<string> ResultSecondRefClusters { get; private set; }

        public PriorityGroupManagerForm(
            IEnumerable<string> initialClusters,
            bool showAndSortUnlistedGroup,
            IEnumerable<string> initialSecondRefClusters,
            Action<List<string>, List<string>, bool> onSyncToMain = null)
        {
            this.onSyncToMain = onSyncToMain;

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(13F);

            var initialSecondSet = new HashSet<string>(
                initialSecondRefClusters ?? Enumerable.Empty<string>(),
                StringComparer.OrdinalIgnoreCase);

            Text = "Quản Lý Thứ Tự Ưu Tiên Cụm Từ";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(585, 555);
            BackColor = Color.FromArgb(249, 250, 251);

            int listLeft = 18;
            int gridWidth = 402;
            int btnLeft = listLeft + gridWidth + 12;

            var lblDesc = new Label
            {
                Text = "Tích cột (theo m) cho từng cụm. Các mục cùng cụm gom cạnh nhau:",
                Location = new Point(listLeft, 14),
                Size = new Size(548, 24),
                ForeColor = Color.FromArgb(31, 41, 55),
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold)
            };

            chkShowUnlistedGroup = new CheckBox
            {
                Text = "Hiện & sắp xếp nhóm \"Tên không có trong danh sách\" (gộp mục ngoài danh sách)",
                Checked = showAndSortUnlistedGroup,
                Location = new Point(listLeft, 40),
                Size = new Size(548, 24),
                ForeColor = Color.FromArgb(31, 41, 55)
            };
            chkShowUnlistedGroup.CheckedChanged += (s, e) => SyncUnlistedGroupState();

            dgvClusters = new DataGridView
            {
                Location = new Point(listLeft, 72),
                Size = new Size(gridWidth, 345),
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeColumns = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                ColumnHeadersVisible = true,
                ColumnHeadersHeight = 26,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BorderStyle = BorderStyle.FixedSingle,
                BackgroundColor = Color.White,
                GridColor = Color.FromArgb(229, 231, 235),
                Font = FixedUi.CreateFont(13.5F),
                RowTemplate = { Height = 26 }
            };
            dgvClusters.EnableHeadersVisualStyles = false;
            dgvClusters.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.FromArgb(243, 244, 246),
                ForeColor = Color.FromArgb(31, 41, 55),
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                Alignment = DataGridViewContentAlignment.MiddleCenter
            };

            var colClusterName = new DataGridViewTextBoxColumn
            {
                Name = "ClusterName",
                HeaderText = "Bảng sắp xếp tên theo cụm từ",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleLeft }
            };
            var colClusterCol2 = new DataGridViewCheckBoxColumn
            {
                Name = "ClusterCol2",
                HeaderText = "Theo m",
                Width = 60,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                ThreeState = false,
                FalseValue = false,
                TrueValue = true
            };
            dgvClusters.Columns.AddRange(colClusterName, colClusterCol2);

            dgvClusters.CellContentClick += (s, e) =>
            {
                if (isLoadingRows || e.RowIndex < 0 || e.RowIndex >= dgvClusters.Rows.Count) return;
                if (e.ColumnIndex == 1 && dgvClusters.IsCurrentCellDirty)
                    dgvClusters.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            dgvClusters.CellValueChanged += (s, e) =>
            {
                if (isLoadingRows || e.RowIndex < 0 || e.RowIndex >= dgvClusters.Rows.Count || e.ColumnIndex != 1) return;
                if (chkAutoSyncToMain.Checked)
                    TriggerSyncToMain();
            };
            dgvClusters.SelectionChanged += (s, e) =>
            {
                if (!isLoadingRows) SyncUnlistedGroupState();
            };

            isLoadingRows = true;
            foreach (var c in initialClusters)
            {
                if (!string.IsNullOrWhiteSpace(c))
                {
                    string clean = c.Trim();
                    int rIdx = dgvClusters.Rows.Add(clean, initialSecondSet.Contains(clean));
                    dgvClusters.Rows[rIdx].Height = 26;
                }
            }
            isLoadingRows = false;

            btnUp = new Button { Text = "Lên ▲", Location = new Point(btnLeft, 72), Size = new Size(140, 34) };
            btnUp.Click += (s, e) => MoveSelected(-1);

            btnDown = new Button { Text = "Xuống ▼", Location = new Point(btnLeft, 114), Size = new Size(140, 34) };
            btnDown.Click += (s, e) => MoveSelected(1);

            btnTop = new Button { Text = "Lên đầu ⤒", Location = new Point(btnLeft, 156), Size = new Size(140, 34) };
            btnTop.Click += (s, e) => MoveSelectedToIndex(0);

            btnBottom = new Button { Text = "Xuống cuối ⤓", Location = new Point(btnLeft, 198), Size = new Size(140, 34) };
            btnBottom.Click += (s, e) => MoveSelectedToIndex(dgvClusters.Rows.Count - 1);

            btnRemove = new Button { Text = "Xóa cụm", Location = new Point(btnLeft, 240), Size = new Size(140, 34) };
            btnRemove.Click += (s, e) =>
            {
                int idx = GetSelectedRowIndex();
                if (idx >= 0 && idx < dgvClusters.Rows.Count)
                {
                    string selected = dgvClusters.Rows[idx].Cells[0].Value?.ToString() ?? string.Empty;
                    if (string.Equals(selected, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                    {
                        MessageBox.Show("Nhóm \"Tên không có trong danh sách\" cần giữ lại để gộp các mục ngoài danh sách.", "Thông báo");
                        return;
                    }

                    isLoadingRows = true;
                    dgvClusters.Rows.RemoveAt(idx);
                    isLoadingRows = false;

                    if (chkAutoSyncToMain.Checked)
                        TriggerSyncToMain();

                    SyncUnlistedGroupState();
                }
            };

            chkAutoSyncToMain = new CheckBox
            {
                Text = "Đồng bộ tích\nbảng chính",
                Checked = true,
                Location = new Point(btnLeft, 282),
                Size = new Size(145, 44),
                ForeColor = Color.FromArgb(31, 41, 55),
                Font = FixedUi.CreateFont(12F, FontStyle.Bold)
            };
            chkAutoSyncToMain.CheckedChanged += (s, e) =>
            {
                if (!isLoadingRows && chkAutoSyncToMain.Checked)
                    TriggerSyncToMain();
            };

            txtNewCluster = new TextBox
            {
                Location = new Point(listLeft, 428),
                Width = gridWidth - 116,
                Height = 30,
                Font = FixedUi.CreateFont(13F)
            };

            var btnAdd = new Button
            {
                Text = "+ Cụm từ",
                Location = new Point(listLeft + txtNewCluster.Width + 6, 427),
                Size = new Size(110, 32),
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold)
            };
            btnAdd.Click += (s, e) =>
            {
                string val = txtNewCluster.Text?.Trim();
                if (!string.IsNullOrEmpty(val))
                {
                    isLoadingRows = true;
                    int newIdx = dgvClusters.Rows.Add(val, false);
                    dgvClusters.Rows[newIdx].Height = 26;
                    dgvClusters.ClearSelection();
                    dgvClusters.Rows[newIdx].Selected = true;
                    if (dgvClusters.Columns.Count > 0)
                        dgvClusters.CurrentCell = dgvClusters.Rows[newIdx].Cells[0];
                    dgvClusters.FirstDisplayedScrollingRowIndex = Math.Max(0, newIdx - 2);
                    isLoadingRows = false;
                    txtNewCluster.Clear();
                    SyncUnlistedGroupState();
                }
            };

            var btnSave = new Button
            {
                Text = "Áp dụng và Lưu",
                Location = new Point(315, 492),
                Size = new Size(145, 36),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(12.5F, FontStyle.Bold)
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += (s, e) =>
            {
                CollectResults(out var clusters, out var checkedClusters, out bool showUnlisted);
                ResultClusters = clusters;
                ResultSecondRefClusters = checkedClusters;
                ShowAndSortUnlistedGroup = showUnlisted;
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnCancel = new Button
            {
                Text = "Hủy",
                Location = new Point(470, 492),
                Size = new Size(97, 36),
                Font = FixedUi.CreateFont(12.5F)
            };
            btnCancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[]
            {
                lblDesc, chkShowUnlistedGroup,
                dgvClusters, btnUp, btnDown, btnTop, btnBottom, btnRemove, chkAutoSyncToMain,
                txtNewCluster, btnAdd, btnSave, btnCancel
            });

            if (dgvClusters.Rows.Count > 0)
            {
                isLoadingRows = true;
                dgvClusters.Rows[0].Selected = true;
                if (dgvClusters.Columns.Count > 0)
                    dgvClusters.CurrentCell = dgvClusters.Rows[0].Cells[0];
                isLoadingRows = false;
            }

            SyncUnlistedGroupState();
        }

        private void TriggerSyncToMain()
        {
            CollectResults(out var clusters, out var checkedClusters, out bool showUnlisted);
            ResultClusters = clusters;
            ResultSecondRefClusters = checkedClusters;
            ShowAndSortUnlistedGroup = showUnlisted;
            onSyncToMain?.Invoke(clusters, checkedClusters, showUnlisted);
        }

        private void CollectResults(out List<string> clusters, out List<string> checkedClusters, out bool showUnlisted)
        {
            if (dgvClusters.IsCurrentCellDirty)
                dgvClusters.CommitEdit(DataGridViewDataErrorContexts.Commit);

            showUnlisted = chkShowUnlistedGroup.Checked;
            clusters = new List<string>();
            checkedClusters = new List<string>();

            for (int i = 0; i < dgvClusters.Rows.Count; i++)
            {
                string name = dgvClusters.Rows[i].Cells[0].Value?.ToString() ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(name))
                {
                    clusters.Add(name);
                    if (dgvClusters.Rows[i].Cells[1].Value is bool b && b)
                        checkedClusters.Add(name);
                }
            }
        }

        private int GetSelectedRowIndex()
        {
            if (dgvClusters.SelectedRows.Count > 0)
                return dgvClusters.SelectedRows[0].Index;
            if (dgvClusters.CurrentRow != null)
                return dgvClusters.CurrentRow.Index;
            return -1;
        }

        private void SyncUnlistedGroupState()
        {
            bool enabled = chkShowUnlistedGroup.Checked;
            int unlistedIdx = -1;
            for (int i = 0; i < dgvClusters.Rows.Count; i++)
            {
                string val = dgvClusters.Rows[i].Cells[0].Value?.ToString() ?? string.Empty;
                if (string.Equals(val, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                {
                    unlistedIdx = i;
                    break;
                }
            }

            int selIdx = GetSelectedRowIndex();
            bool blockUnlisted = !enabled && selIdx >= 0 && selIdx == unlistedIdx;
            btnUp.Enabled = !blockUnlisted;
            btnDown.Enabled = !blockUnlisted;
            btnTop.Enabled = !blockUnlisted;
            btnBottom.Enabled = !blockUnlisted;
            btnRemove.Enabled = !(selIdx >= 0 && selIdx == unlistedIdx);
        }

        private void MoveSelectedToIndex(int targetIdx)
        {
            int idx = GetSelectedRowIndex();
            if (idx < 0 || idx >= dgvClusters.Rows.Count || dgvClusters.Rows.Count <= 1) return;
            if (targetIdx < 0 || targetIdx >= dgvClusters.Rows.Count || idx == targetIdx) return;

            string currentVal = dgvClusters.Rows[idx].Cells[0].Value?.ToString() ?? string.Empty;
            if (!chkShowUnlistedGroup.Checked &&
                string.Equals(currentVal, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("Hãy tích chọn mục \"Tên không có trong danh sách\" nếu muốn sắp xếp vị trí nhóm này.", "Thông báo");
                return;
            }

            isLoadingRows = true;
            object name = dgvClusters.Rows[idx].Cells[0].Value;
            bool col2 = dgvClusters.Rows[idx].Cells[1].Value is bool b && b;

            dgvClusters.Rows.RemoveAt(idx);
            dgvClusters.Rows.Insert(targetIdx, name, col2);
            dgvClusters.Rows[targetIdx].Height = 26;
            dgvClusters.ClearSelection();
            dgvClusters.Rows[targetIdx].Selected = true;
            if (dgvClusters.Columns.Count > 0)
                dgvClusters.CurrentCell = dgvClusters.Rows[targetIdx].Cells[0];
            dgvClusters.FirstDisplayedScrollingRowIndex = Math.Max(0, targetIdx - 2);
            isLoadingRows = false;

            SyncUnlistedGroupState();
        }

        private void MoveSelected(int delta)
        {
            int idx = GetSelectedRowIndex();
            if (idx < 0 || idx >= dgvClusters.Rows.Count) return;

            string currentVal = dgvClusters.Rows[idx].Cells[0].Value?.ToString() ?? string.Empty;
            if (!chkShowUnlistedGroup.Checked &&
                string.Equals(currentVal, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("Hãy tích chọn mục \"Tên không có trong danh sách\" nếu muốn sắp xếp vị trí nhóm này.", "Thông báo");
                return;
            }

            int newIdx = idx + delta;
            if (newIdx >= 0 && newIdx < dgvClusters.Rows.Count)
            {
                isLoadingRows = true;
                object name = dgvClusters.Rows[idx].Cells[0].Value;
                bool col2 = dgvClusters.Rows[idx].Cells[1].Value is bool b && b;

                dgvClusters.Rows.RemoveAt(idx);
                dgvClusters.Rows.Insert(newIdx, name, col2);
                dgvClusters.Rows[newIdx].Height = 26;
                dgvClusters.ClearSelection();
                dgvClusters.Rows[newIdx].Selected = true;
                if (dgvClusters.Columns.Count > 0)
                    dgvClusters.CurrentCell = dgvClusters.Rows[newIdx].Cells[0];
                isLoadingRows = false;

                SyncUnlistedGroupState();
            }
        }
    }
}