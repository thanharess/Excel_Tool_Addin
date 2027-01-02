using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    internal sealed class AutoBtvtFillDataForm : Form
    {
        private readonly Excel.Application app;
        private readonly Excel.Worksheet wsQuote;
        private readonly List<QuoteItem> items;
        private readonly AutoBtvtSettings settings;
        private readonly Excel.Worksheet dstWs;

        private DataGridView dgv;
        private Label lblInfo;

        public AutoBtvtFillDataForm(Excel.Application app, Excel.Worksheet wsQuote,
            List<QuoteItem> items, AutoBtvtSettings settings, Excel.Worksheet dstWs)
        {
            this.app = app;
            this.wsQuote = wsQuote;
            this.items = items ?? new List<QuoteItem>();
            this.settings = settings ?? new AutoBtvtSettings();
            this.dstWs = dstWs;

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(12.5F);

            Text = "Bước 5: Đổi tên chỉ mục & Điền thông số";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false; MinimizeBox = false;
            ClientSize = new Size(1100, 540);
            BackColor = Color.FromArgb(249, 250, 251);

            lblInfo = new Label
            {
                Text = $"Số mục: {this.items.Count} | Mọi ô sửa được",
                Location = new Point(16, 12),
                AutoSize = true,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                ForeColor = Color.FromArgb(31, 41, 55)
            };

            dgv = new DataGridView
            {
                Location = new Point(16, 42),
                Size = new Size(1068, 420),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BackgroundColor = Color.White,
                Font = FixedUi.CreateFont(11.5F),
                RowTemplate = { Height = 24 }
            };

            dgv.Columns.AddRange(new DataGridViewColumn[]
            {
                new DataGridViewTextBoxColumn { Name = "DestRow", HeaderText = "Dòng đích", Width = 75 },
                new DataGridViewTextBoxColumn { Name = "Name", HeaderText = "Tên vật tư (đổi tên chỉ mục)", ReadOnly = true, Width = 230 },
                new DataGridViewTextBoxColumn { Name = "SlSP", HeaderText = "SL SP", Width = 65 },
                new DataGridViewTextBoxColumn { Name = "DaiOng", HeaderText = "Dài ống", Width = 75 },
                new DataGridViewTextBoxColumn { Name = "DaiTruc", HeaderText = "Dài trục", Width = 75 },
                new DataGridViewTextBoxColumn { Name = "TenOng", HeaderText = "Tên ống (nguồn cho Pipe)", Width = 150 },
                new DataGridViewTextBoxColumn { Name = "SlDiaCaoSu1", HeaderText = "SL đĩa cao su (vị trí 1)", Width = 145 },
                new DataGridViewTextBoxColumn { Name = "SlDiaCaoSu2", HeaderText = "SL đĩa cao su (vị trí 2)", Width = 145 }
            });

            LoadGrid();

            var btnSettings = new Button
            {
                Text = "Cấu hình Bước 5",
                Location = new Point(16, 476),
                Size = new Size(180, 34),
                BackColor = Color.FromArgb(107, 114, 128),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(11.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnSettings.FlatAppearance.BorderSize = 0;
            btnSettings.Click += (s, e) =>
            {
                bool wasVis = this.Visible;
                try
                {
                    this.Hide();
                    using (var frm = new AutoBtvtStep5SettingsForm(app, settings))
                    {
                        frm.Owner = this;
                        if (frm.ShowDialog() == DialogResult.OK)
                            LoadGrid();
                    }
                }
                finally
                {
                    if (wasVis) this.Show();
                    this.Activate();
                    this.BringToFront();
                }
            };

            var btnReload = new Button
            {
                Text = "Nạp lại từ báo giá",
                Location = new Point(204, 476),
                Size = new Size(160, 34),
                BackColor = Color.FromArgb(243, 244, 246),
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(11.5F, FontStyle.Bold)
            };
            btnReload.Click += (s, e) => LoadGrid();

            // ===== NÚT QUAY VỀ FORM CHÍNH — kèm activate lại file báo giá =====
            var btnBack = new Button
            {
                Text = "Quay về form chính",
                Location = new Point(372, 476),
                Size = new Size(160, 34),
                BackColor = Color.FromArgb(5, 150, 105),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(11.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnBack.FlatAppearance.BorderSize = 0;
            btnBack.Click += (s, e) =>
            {
                // Activate file báo giá trước khi đóng form Bước 5
                try
                {
                    if (wsQuote != null && wsQuote.Parent is Excel.Workbook wbQuote)
                    {
                        try
                        {
                            foreach (Excel.Window w in wbQuote.Windows)
                            {
                                try { w.Visible = true; } catch { }
                                try { w.WindowState = Excel.XlWindowState.xlNormal; } catch { }
                            }
                        }
                        catch { }
                        try { wbQuote.Activate(); } catch { }
                    }
                    try { wsQuote.Activate(); } catch { }
                }
                catch { }

                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            // ===== Nút ĐÓNG — đóng cả chuỗi =====
            var btnCloseAll = new Button
            {
                Text = "Đóng (thoát)",
                Location = new Point(540, 476),
                Size = new Size(140, 34),
                BackColor = Color.FromArgb(107, 114, 128),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(11.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnCloseAll.FlatAppearance.BorderSize = 0;
            btnCloseAll.Click += (s, e) =>
            {
                this.DialogResult = DialogResult.Abort;
                this.Close();
            };

            var btnApply = new Button
            {
                Text = "GHI VÀO SHEET ĐÍCH",
                Location = new Point(860, 476),
                Size = new Size(220, 34),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnApply.FlatAppearance.BorderSize = 0;
            btnApply.Click += BtnApply_Click;

            Controls.AddRange(new Control[]
            {
                lblInfo, dgv, btnSettings, btnReload, btnBack, btnCloseAll, btnApply
            });
        }

        private void LoadGrid()
        {
            var oldDest = new Dictionary<string, int>();
            for (int i = 0; i < dgv.Rows.Count && i < items.Count; i++)
                if (int.TryParse(dgv.Rows[i].Cells["DestRow"].Value?.ToString(), out int dr) && dr > 0)
                    oldDest[items[i].Name] = dr;

            dgv.Rows.Clear();
            foreach (var it in items)
            {
                var d = AutoBtvtService.BuildStep5DataFromSource(wsQuote, it, settings);
                int destRow = it.DestStartRow;
                if (oldDest.TryGetValue(it.Name, out int dr2)) destRow = dr2;

                dgv.Rows.Add(
                    destRow > 0 ? destRow.ToString() : "",
                    it.Name,
                    d.SlSanPham,
                    d.DaiOng,
                    d.DaiTruc,
                    d.TenOng,
                    d.SlDiaCaoSu1,
                    d.SlDiaCaoSu2
                );
            }
        }

        private void BtnApply_Click(object sender, EventArgs e)
        {
            try
            {
                Excel.Worksheet ws = dstWs
                    ?? AutoBtvtService.EnsureDestinationSheet(app, app.ActiveWorkbook, settings);
                if (ws == null)
                {
                    MessageBox.Show("Không mở được sheet đích.", "Thông báo");
                    return;
                }

                var list = new List<AutoBtvtService.Step5RowData>();
                for (int i = 0; i < dgv.Rows.Count && i < items.Count; i++)
                {
                    var row = dgv.Rows[i];
                    var it = items[i];

                    int dr = 0;
                    if (int.TryParse(row.Cells["DestRow"].Value?.ToString(), out int parsed) && parsed > 0)
                        dr = parsed;
                    if (dr <= 0) dr = it.DestStartRow;

                    // Cập nhật DestStartRow ngược lại vào item
                    if (dr > 0) it.DestStartRow = dr;

                    list.Add(new AutoBtvtService.Step5RowData
                    {
                        DestRow = dr,
                        SlSanPham = ParseD(row.Cells["SlSP"].Value?.ToString()),
                        DaiOng = ParseD(row.Cells["DaiOng"].Value?.ToString()),
                        DaiTruc = ParseD(row.Cells["DaiTruc"].Value?.ToString()),
                        TenOng = row.Cells["TenOng"].Value?.ToString() ?? "",
                        SlDiaCaoSu1 = ParseD(row.Cells["SlDiaCaoSu1"].Value?.ToString()),
                        SlDiaCaoSu2 = ParseD(row.Cells["SlDiaCaoSu2"].Value?.ToString())
                    });
                }

                int filled = AutoBtvtService.FillStep5NewData(ws, items, list, settings);

                // Tìm dòng nhỏ nhất vừa ghi để scroll tới
                int firstRow = int.MaxValue;
                foreach (var d in list)
                    if (d.DestRow > 0 && d.DestRow < firstRow) firstRow = d.DestRow;
                if (firstRow == int.MaxValue)
                    foreach (var it in items)
                        if (it.DestStartRow > 0 && it.DestStartRow < firstRow) firstRow = it.DestStartRow;

                // Scroll Excel tới vị trí đã ghi (đưa file đích + sheet đích lên)
                if (firstRow != int.MaxValue)
                    ScrollToDestRow(ws, firstRow);

                MessageBox.Show(
                    $"Đã điền thông số cho {filled} mục vào '{ws.Name}'.\n" +
                    (firstRow != int.MaxValue ? $"Đã di chuyển tới dòng {firstRow}." : ""),
                    "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                // Sau khi đóng MessageBox → form Bước 5 lại hiện trên
                this.Activate();
                this.BringToFront();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi Bước 5: " + ex.Message, "Lỗi");
            }
        }

        // Scroll tới dòng đích + activate file + sheet
        private void ScrollToDestRow(Excel.Worksheet ws, int row)
        {
            try
            {
                if (ws == null || row <= 0) return;

                var wb = ws.Parent as Excel.Workbook;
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

                try { ws.Activate(); } catch { }

                try
                {
                    string addr = "'" + ws.Name.Replace("'", "''") + "'!A" + row;
                    app.Goto(addr, true);
                }
                catch { }

                try
                {
                    var r = ws.Range["A" + row];
                    try { r.Select(); } catch { }
                    AutoBtvtService.ReleaseCom(r);
                }
                catch { }
            }
            catch { }
        }

        private static double ParseD(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return 0;
            double.TryParse(s.Replace(",", "."),
                System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out double v);
            return v;
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();
            // 
            // AutoBtvtFillDataForm
            // 
            this.ClientSize = new System.Drawing.Size(284, 261);
            this.Name = "AutoBtvtFillDataForm";
            this.Load += new System.EventHandler(this.AutoBtvtFillDataForm_Load);
            this.ResumeLayout(false);

        }

        private void AutoBtvtFillDataForm_Load(object sender, EventArgs e)
        {

        }
    }
}