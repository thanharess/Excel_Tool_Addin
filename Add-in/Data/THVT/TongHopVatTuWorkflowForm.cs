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
                    MessageBox.Show(
                        "Vui lòng bôi đen cột Tên vật tư (ví dụ cột B trên sheet THCL) trước khi bấm nút!",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                int maxDataRow = TongHopVatTuService.GetMaxDataRow(
                    wsSrc, selectedCol, settings.SrcSumCol1, settings.SrcSumCol2);
                List<string> uniqueNames = TongHopVatTuService.ExtractUniqueNamesExact(targetRange);

                if (uniqueNames.Count == 0)
                {
                    MessageBox.Show(
                        "Không tìm thấy dữ liệu chữ hợp lệ trong vùng chọn.",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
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

        private readonly Excel.Application app;
        private readonly Excel.Worksheet wsSrc;
        private readonly List<string> baseUniqueNames;
        private readonly int maxSrcRow;
        private readonly TongHopSettings settings;

        private CheckBox chkSkipGroupHeader;
        private ComboBox cbSort;
        private CheckedListBox clbItems;
        private Button btnMoveUp;
        private Button btnMoveDown;
        private Label lblCount;
        private Label lblConfigSummary;
        private Label statusLabel;
        private System.Windows.Forms.Timer statusTimer;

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

            Text = "Tổng Hợp Vật Tư (B1 → B2 → B3)";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(740, 625);
            MinimumSize = new Size(680, 540);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.Font;

            int marginLeft = 22;
            int contentWidth = 696;

            var lblTitle = new Label
            {
                Text = "Lọc tên không trùng, chèn dòng & ghi SUMIF",
                Font = new Font("Segoe UI", 15.5F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(marginLeft, 12)
            };

            var lblSubTitle = new Label
            {
                Text = $"Sheet nguồn: {wsSrc.Name}  |  MaxRow: {maxSrcRow}",
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(marginLeft + 2, 44)
            };

            var grpB1 = new GroupBox
            {
                Text = "B1 — Lọc tên, sắp xếp & cài đặt",
                Location = new Point(marginLeft, 68),
                Size = new Size(contentWidth, 88),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                ForeColor = C_Text
            };

            chkSkipGroupHeader = new CheckBox
            {
                Text = "Bỏ qua dòng tiêu đề nhóm (VD: \"1, Con lăn...\", \"2, Con lăn...\")",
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
                "Theo cụm ưu tiên & sort tên",
                "Giữ thứ tự gốc",
                "Tên A - Z",
                "Tên Z - A"
            });
            cbSort.SelectedIndex = Math.Max(0, Math.Min(3, this.settings.SortMode));
            cbSort.SelectedIndexChanged += (s, e) => { this.settings.SortMode = cbSort.SelectedIndex; RefreshList(); };

            var btnManageClusters = MakeFlatButton("Quản lý ưu tiên...", 155, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnManageClusters.Location = new Point(328, 48);
            btnManageClusters.Height = 29;
            btnManageClusters.Click += BtnManageClusters_Click;

            var btnOpenSettings = MakeFlatButton("Cài đặt chèn & SUMIF...", 185, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnOpenSettings.Location = new Point(492, 48);
            btnOpenSettings.Height = 29;
            btnOpenSettings.Click += BtnOpenSettings_Click;

            grpB1.Controls.AddRange(new Control[] { chkSkipGroupHeader, lblSort, cbSort, btnManageClusters, btnOpenSettings });

            var lblList = new Label
            {
                Text = "Danh sách tên vật tư không trùng (Chỉ ghi các mục được tích, không tự thêm dữ liệu):",
                Location = new Point(marginLeft, 164),
                AutoSize = true,
                ForeColor = C_Text,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            // Kéo giãn khung chữ cả ngang lẫn dọc theo kích thước Form
            clbItems = new CheckedListBox
            {
                Location = new Point(marginLeft, 190),
                Size = new Size(555, 240),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                CheckOnClick = true,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 10.5F),
                BackColor = C_White
            };
            clbItems.ItemCheck += ClbItems_ItemCheck;

            btnMoveUp = MakeFlatButton("Lên ▲", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveUp.Location = new Point(593, 190);
            btnMoveUp.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveUp.Click += (s, e) => MoveItemUp();

            btnMoveDown = MakeFlatButton("Xuống ▼", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveDown.Location = new Point(593, 232);
            btnMoveDown.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveDown.Click += (s, e) => MoveItemDown();

            var btnCheckAll = MakeFlatButton("Chọn tất cả", 115, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCheckAll.Location = new Point(marginLeft, 439);
            btnCheckAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnCheckAll.Click += (s, e) => SetAllChecked(true);

            var btnUncheckAll = MakeFlatButton("Bỏ chọn", 115, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnUncheckAll.Location = new Point(marginLeft + 125, 439);
            btnUncheckAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnUncheckAll.Click += (s, e) => SetAllChecked(false);

            lblCount = new Label
            {
                Text = "0 mục được chọn",
                Location = new Point(marginLeft + 255, 447),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                AutoSize = true,
                ForeColor = C_Primary,
                Font = new Font("Segoe UI", 10F, FontStyle.Bold)
            };

            var btnPickStartOutside = MakeFlatButton("Chọn ô đầu...", 125, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnPickStartOutside.Location = new Point(marginLeft + contentWidth - 125, 474);
            btnPickStartOutside.Height = 30;
            btnPickStartOutside.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnPickStartOutside.Click += BtnPickStart_Click;

            lblConfigSummary = new Label
            {
                Text = "",
                Location = new Point(marginLeft, 478),
                Size = new Size(contentWidth - 135, 24),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                ForeColor = C_TextMuted,
                Font = new Font("Segoe UI", 8.75F, FontStyle.Italic)
            };

            var btnExecute = MakeFlatButton("CHẠY XỬ LÝ (CHÈN DÒNG, ĐIỀN TÊN & GHI SUMIF)", contentWidth, C_Primary, C_White, C_PrimaryHover);
            btnExecute.Location = new Point(marginLeft, 514);
            btnExecute.Height = 38;
            btnExecute.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            btnExecute.Click += BtnExecute_Click;

            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 28,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(marginLeft, 0, marginLeft, 0),
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                Text = ""
            };
            statusTimer = new System.Windows.Forms.Timer { Interval = 4500 };
            statusTimer.Tick += (s, e) => { statusTimer.Stop(); statusLabel.Text = ""; };

            Controls.AddRange(new Control[]
            {
                lblTitle, lblSubTitle,
                grpB1, lblList, clbItems, btnMoveUp, btnMoveDown,
                btnCheckAll, btnUncheckAll, lblCount,
                lblConfigSummary, btnPickStartOutside, btnExecute, statusLabel
            });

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
            string sumText = settings.WriteFooterSum ? "Có cộng SUM dưới" : "Không cộng SUM dưới";

            lblConfigSummary.Text =
                $"Đích: {settings.DestSheetName} ({settings.StartCellAddress})  |  Cột {refCol}  |  " +
                $"1 > số lượng,mm: {d1} ← {s1}  |  2 > theo mét: {d2} ← {s2}  |  {sumText}";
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
                    SetStatus("Đã lưu cài đặt chèn dòng và cột SUMIF.", false);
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

            using (var mgr = new PriorityGroupManagerForm(currentList, settings.ShowAndSortUnlistedGroup))
            {
                this.TopMost = false;
                if (mgr.ShowDialog(this) == DialogResult.OK)
                {
                    settings.PriorityClusters = mgr.ResultClusters;
                    settings.ShowAndSortUnlistedGroup = mgr.ShowAndSortUnlistedGroup;
                    TongHopVatTuService.SaveSettings(settings);
                    cbSort.SelectedIndex = 0;
                    RefreshList();
                    SetStatus("Đã lưu danh sách ưu tiên và cấu hình nhóm ngoài danh sách.", false);
                }
                this.TopMost = true;
                this.Activate();
            }
        }

        private void ClbItems_ItemCheck(object sender, ItemCheckEventArgs e)
        {
            if (!clbItems.IsHandleCreated || clbItems.IsDisposed) return;

            clbItems.BeginInvoke(new Action(() =>
            {
                if (!lblCount.IsDisposed)
                    lblCount.Text = $"{clbItems.CheckedItems.Count} mục được chọn";
            }));
        }

        private void RefreshList()
        {
            var uncheckedSet = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < clbItems.Items.Count; i++)
            {
                if (clbItems.GetItemCheckState(i) == CheckState.Unchecked)
                    uncheckedSet.Add(clbItems.Items[i].ToString());
            }

            IEnumerable<string> query = baseUniqueNames;
            if (chkSkipGroupHeader.Checked)
                query = query.Where(x => !TongHopVatTuService.IsGroupHeader(x));

            List<string> list = TongHopVatTuService.SortItems(    query,    cbSort.SelectedIndex,    settings.PriorityClusters,    settings.ShowAndSortUnlistedGroup);

            clbItems.BeginUpdate();
            clbItems.Items.Clear();
            foreach (var item in list)
            {
                clbItems.Items.Add(item, !uncheckedSet.Contains(item));
            }
            clbItems.EndUpdate();

            UpdateCount();
        }

        private void MoveItemUp()
        {
            int idx = clbItems.SelectedIndex;
            if (idx > 0)
            {
                object item = clbItems.Items[idx];
                bool isChecked = clbItems.GetItemChecked(idx);
                clbItems.Items.RemoveAt(idx);
                clbItems.Items.Insert(idx - 1, item);
                clbItems.SetItemChecked(idx - 1, isChecked);
                clbItems.SelectedIndex = idx - 1;
            }
        }

        private void MoveItemDown()
        {
            int idx = clbItems.SelectedIndex;
            if (idx >= 0 && idx < clbItems.Items.Count - 1)
            {
                object item = clbItems.Items[idx];
                bool isChecked = clbItems.GetItemChecked(idx);
                clbItems.Items.RemoveAt(idx);
                clbItems.Items.Insert(idx + 1, item);
                clbItems.SetItemChecked(idx + 1, isChecked);
                clbItems.SelectedIndex = idx + 1;
            }
        }

        private void SetAllChecked(bool check)
        {
            clbItems.BeginUpdate();
            for (int i = 0; i < clbItems.Items.Count; i++)
            {
                clbItems.SetItemChecked(i, check);
            }
            clbItems.EndUpdate();
            UpdateCount();
        }

        private void UpdateCount()
        {
            if (!lblCount.IsDisposed)
                lblCount.Text = $"{clbItems.CheckedItems.Count} mục được chọn";
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            var selectedNames = clbItems.CheckedItems.Cast<object>().Select(x => x.ToString()).ToList();
            if (selectedNames.Count == 0)
            {
                SetStatus("Vui lòng chọn ít nhất 1 tên vật tư để xử lý.", true);
                return;
            }

            settings.SkipGroupHeader = chkSkipGroupHeader.Checked;
            settings.SortMode = cbSort.SelectedIndex;
            TongHopVatTuService.SaveSettings(settings);

            try
            {
                TongHopApplyResult result = TongHopVatTuService.ApplyToDestinationSheet(
                    app, wsSrc, maxSrcRow, selectedNames, settings);

                string sumInfo = settings.WriteFooterSum
                    ? $"\n- Dòng tổng SUM: dòng {result.TotalRowIndex} ({settings.DestCol1}{result.TotalRowIndex}, {settings.DestCol2}{result.TotalRowIndex})"
                    : "";

                MessageBox.Show(
                    $"Hoàn tất!\n- Đã điền: {result.WrittenNamesCount} tên vật tư\n- Chèn thêm: {result.InsertedRowsCount} hàng\n- Ghi công thức SUMIF: {result.FormulaRowsCount} dòng{sumInfo}",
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
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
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
        private CheckBox chkWriteFormulas;
        private CheckBox chkWriteFooterSum;

        public TongHopSettingsForm(TongHopSettings settings)
        {
            this.settings = settings;

            Text = "Cài Đặt Chèn Dòng & Cột SUMIF";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(580, 455);
            Font = new Font("Segoe UI", 9.75F);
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
                Font = new Font("Segoe UI", 10F, FontStyle.Bold)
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

            // Đưa cột tham chiếu (mặc định D, không khóa cứng) xuống dưới để rộng rãi và đủ chữ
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
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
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
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };

            var lblDst1 = new Label
            {
                Text = "Cột đích:",
                Location = new Point(14, 30),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular)
            };

            txtDstCol1 = new TextBox
            {
                Location = new Point(78, 27),
                Width = 48,
                Text = settings.DestCol1,
                TextAlign = HorizontalAlignment.Center,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            var lblSrc1 = new Label
            {
                Text = "Cột nguồn lấy dữ liệu tổng hợp:",
                Location = new Point(142, 30),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular)
            };

            txtSrcCol1 = new TextBox
            {
                Location = new Point(362, 27),
                Width = 48,
                Text = settings.SrcSumCol1,
                TextAlign = HorizontalAlignment.Center,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            grpType1.Controls.AddRange(new Control[] { lblDst1, txtDstCol1, lblSrc1, txtSrcCol1 });

            var grpType2 = new GroupBox
            {
                Text = "2 > theo mét",
                Location = new Point(18, 180),
                Size = new Size(544, 68),
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };

            var lblDst2 = new Label
            {
                Text = "Cột đích:",
                Location = new Point(14, 30),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular)
            };

            txtDstCol2 = new TextBox
            {
                Location = new Point(78, 27),
                Width = 48,
                Text = settings.DestCol2,
                TextAlign = HorizontalAlignment.Center,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            var lblSrc2 = new Label
            {
                Text = "Cột nguồn lấy dữ liệu tổng hợp:",
                Location = new Point(142, 30),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Regular)
            };

            txtSrcCol2 = new TextBox
            {
                Location = new Point(362, 27),
                Width = 48,
                Text = settings.SrcSumCol2,
                TextAlign = HorizontalAlignment.Center,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            grpType2.Controls.AddRange(new Control[] { lblDst2, txtDstCol2, lblSrc2, txtSrcCol2 });

            chkWriteFormulas = new CheckBox
            {
                Text = "Ghi công thức SUMIF cho các cột đã chọn từ dòng đầu đến dòng cuối",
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

            var btnSave = new Button
            {
                Text = "Lưu cài đặt",
                Location = new Point(320, 392),
                Size = new Size(130, 36),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += BtnSave_Click;

            var btnCancel = new Button
            {
                Text = "Hủy",
                Location = new Point(460, 392),
                Size = new Size(102, 36)
            };
            btnCancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[]
            {
                lblStart, txtStartCell, lblSheet, txtDestSheet,
                lblRefCol, txtRefTargetCol, lblColD, cbColDRef,
                grpType1, grpType2, chkWriteFormulas, chkWriteFooterSum,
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

            DialogResult = DialogResult.OK;
            Close();
        }
    }

    internal sealed class PriorityGroupManagerForm : Form
    {
        private readonly ListBox lstClusters;
        private readonly TextBox txtNewCluster;
        private readonly CheckBox chkShowUnlistedGroup;
        private readonly Button btnUp;
        private readonly Button btnDown;
        private readonly Button btnRemove;

        public List<string> ResultClusters { get; private set; }
        public bool ShowAndSortUnlistedGroup { get; private set; }

        public PriorityGroupManagerForm(IEnumerable<string> initialClusters, bool showAndSortUnlistedGroup)
        {
            Text = "Quản Lý Thứ Tự Ưu Tiên Cụm Từ";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(560, 535);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = Color.FromArgb(249, 250, 251);

            var lblDesc = new Label
            {
                Text = "Danh sách tự nhập/lưu. Các mục cùng cụm gom cạnh nhau & sort theo tên:",
                Location = new Point(18, 14),
                Size = new Size(524, 24),
                ForeColor = Color.FromArgb(31, 41, 55),
                Font = new Font("Segoe UI", 9.25F, FontStyle.Bold)
            };

            chkShowUnlistedGroup = new CheckBox
            {
                Text = "Hiện & sắp xếp nhóm \"Tên không có trong danh sách\" (gộp mục ngoài danh sách)",
                Checked = showAndSortUnlistedGroup,
                Location = new Point(18, 40),
                Size = new Size(524, 24),
                ForeColor = Color.FromArgb(31, 41, 55)
            };
            chkShowUnlistedGroup.CheckedChanged += (s, e) => SyncUnlistedGroupState();

            lstClusters = new ListBox
            {
                Location = new Point(18, 70),
                Size = new Size(396, 325),
                Font = new Font("Segoe UI", 10F),
                BorderStyle = BorderStyle.FixedSingle
            };

            foreach (var c in initialClusters)
            {
                if (!string.IsNullOrWhiteSpace(c))
                    lstClusters.Items.Add(c.Trim());
            }

            btnUp = new Button { Text = "Lên ▲", Location = new Point(426, 70), Size = new Size(116, 34) };
            btnUp.Click += (s, e) => MoveSelected(-1);

            btnDown = new Button { Text = "Xuống ▼", Location = new Point(426, 112), Size = new Size(116, 34) };
            btnDown.Click += (s, e) => MoveSelected(1);

            btnRemove = new Button { Text = "Xóa cụm", Location = new Point(426, 154), Size = new Size(116, 34) };
            btnRemove.Click += (s, e) =>
            {
                int idx = lstClusters.SelectedIndex;
                if (idx >= 0)
                {
                    string selected = lstClusters.Items[idx].ToString();
                    if (string.Equals(selected, TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                    {
                        MessageBox.Show("Nhóm \"Tên không có trong danh sách\" cần giữ lại để gộp các mục ngoài danh sách.", "Thông báo");
                        return;
                    }
                    lstClusters.Items.RemoveAt(idx);
                }
            };

            txtNewCluster = new TextBox
            {
                Location = new Point(18, 408),
                Width = 280,
                Height = 30,
                Font = new Font("Segoe UI", 9.75F)
            };

            var btnAdd = new Button
            {
                Text = "+ Thêm cụm",
                Location = new Point(304, 407),
                Size = new Size(110, 32),
                Font = new Font("Segoe UI", 9.25F, FontStyle.Bold)
            };
            btnAdd.Click += (s, e) =>
            {
                string val = txtNewCluster.Text?.Trim();
                if (!string.IsNullOrEmpty(val))
                {
                    lstClusters.Items.Insert(0, val);
                    lstClusters.SelectedIndex = 0;
                    txtNewCluster.Clear();
                }
            };

            var btnSave = new Button
            {
                Text = "Áp dụng & Lưu",
                Location = new Point(290, 474),
                Size = new Size(145, 36),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += (s, e) =>
            {
                ShowAndSortUnlistedGroup = chkShowUnlistedGroup.Checked;
                ResultClusters = lstClusters.Items.Cast<object>().Select(x => x.ToString()).ToList();
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnCancel = new Button
            {
                Text = "Hủy",
                Location = new Point(445, 474),
                Size = new Size(97, 36),
                Font = new Font("Segoe UI", 9.5F)
            };
            btnCancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[]
            {
            lblDesc, chkShowUnlistedGroup, lstClusters, btnUp, btnDown, btnRemove,
            txtNewCluster, btnAdd, btnSave, btnCancel
            });

            SyncUnlistedGroupState();
        }

        private void SyncUnlistedGroupState()
        {
            bool enabled = chkShowUnlistedGroup.Checked;
            int idx = -1;
            for (int i = 0; i < lstClusters.Items.Count; i++)
            {
                if (string.Equals(lstClusters.Items[i].ToString(), TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                {
                    idx = i;
                    break;
                }
            }

            if (!enabled && lstClusters.SelectedIndex >= 0 && lstClusters.SelectedIndex == idx)
            {
                btnUp.Enabled = false;
                btnDown.Enabled = false;
                btnRemove.Enabled = false;
            }
            else
            {
                btnUp.Enabled = true;
                btnDown.Enabled = true;
                btnRemove.Enabled = true;
            }
        }

        private void MoveSelected(int delta)
        {
            int idx = lstClusters.SelectedIndex;
            if (idx < 0) return;

            if (!chkShowUnlistedGroup.Checked &&
                string.Equals(lstClusters.Items[idx].ToString(), TongHopVatTuService.UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("Hãy tích chọn mục \"Tên không có trong danh sách\" nếu muốn sắp xếp vị trí nhóm này.", "Thông báo");
                return;
            }

            int newIdx = idx + delta;
            if (newIdx >= 0 && newIdx < lstClusters.Items.Count)
            {
                object item = lstClusters.Items[idx];
                lstClusters.Items.RemoveAt(idx);
                lstClusters.Items.Insert(newIdx, item);
                lstClusters.SelectedIndex = newIdx;
            }
        }
    }
}