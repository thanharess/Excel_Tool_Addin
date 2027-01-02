using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    internal sealed class AutoBtvtSettingsForm : Form
    {
        private readonly AutoBtvtSettings s;
        private readonly Excel.Application app;

        private TextBox txtStartCell, txtEndCol, txtNameCol, txtSealCol, txtEndCapCol, txtBearingCol;
        private TextBox txtClassifyCol1, txtClassifyCol2, txtFormulaCol;
        private TextBox txtBtvtFile, txtDestFile, txtDestStart;
        private ComboBox cbDestSheet;   // đã bỏ cbDestMode
        private TextBox txtPattern1, txtPattern2, txtBearing62, txtBearing63;
        private TextBox txtIndexCol, txtShiftCols, txtBlockEndCol;
        private ListBox lstRollerSheets;
        private TextBox txtNewSheet;

        private CheckBox chkSkipHeader, chkKeepFormulas, chkFallback, chkStep5Rename;

        public AutoBtvtSettingsForm(Excel.Application app, AutoBtvtSettings settings)
        {
            this.app = app;
            this.s = settings ?? new AutoBtvtSettings();

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(12.5F);

            Text = "Cấu hình Auto BTVT (1a/1b/2/2c/3a/3b/3c/3d)";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(880, 764);
            AutoScroll = true;
            BackColor = Color.FromArgb(249, 250, 251);

            int gLeft = 16;
            int gWidth = 828;

            // ===== Bước 1 =====
            var g1 = MakeGroup("Bước 1a/1b: Đọc file báo giá", gLeft, 8, gWidth, 122);
            AddRow(g1, "Ô bắt đầu (1a):", 12, 24, 150, 22, 68, txtStartCell = MakeTextBox(s.QuoteStartCell));
            AddPickBtn(g1, 224, 21, () => PickCell(txtStartCell, "Chọn ô bắt đầu tên (VD B9)", false));
            AddRow(g1, "Cột EndCap (3c):", 370, 24, 515, 22, 68, txtEndCapCol = MakeTextBox(s.QuoteEndCapCol));
            AddPickBtn(g1, 589, 21, () => PickCell(txtEndCapCol, "Chọn cột EndCap", true));
            AddRow(g1, "Cột cuối (1b):", 12, 54, 150, 52, 68, txtEndCol = MakeTextBox(s.QuoteEndCol));
            AddPickBtn(g1, 224, 51, () => PickCell(txtEndCol, "Chọn cột cuối dữ liệu", true));
            AddRow(g1, "Cột Seal/Kiểu (3c):", 370, 54, 515, 52, 68, txtSealCol = MakeTextBox(s.QuoteSealTypeCol));
            AddPickBtn(g1, 589, 51, () => PickCell(txtSealCol, "Chọn cột Kiểu làm kín", true));
            AddRow(g1, "Cột tên vật tư:", 12, 84, 150, 82, 68, txtNameCol = MakeTextBox(s.QuoteNameCol));
            AddPickBtn(g1, 224, 81, () => PickCell(txtNameCol, "Chọn cột tên vật tư", true));
            AddRow(g1, "Cột Bearing (3c):", 370, 84, 515, 82, 68, txtBearingCol = MakeTextBox(s.QuoteBearingCol));
            AddPickBtn(g1, 589, 81, () => PickCell(txtBearingCol, "Chọn cột Vòng bi - Mã vòng", true));

            // ===== 3a/3b =====
            var g2 = MakeGroup("Bước 3a/3b: Sheet con lăn & Phân loại", gLeft, 136, gWidth, 138);
            var lblSheets = new Label { Text = "Danh sách sheet con lăn (3a):", Location = new Point(12, 22), AutoSize = true, Font = FixedUi.CreateFont(11F) };
            lstRollerSheets = new ListBox { Location = new Point(12, 42), Size = new Size(240, 84), Font = FixedUi.CreateFont(11.5F) };

            if (s.RollerSheets != null && s.RollerSheets.Count > 0)
                foreach (var sh in s.RollerSheets) lstRollerSheets.Items.Add(sh);

            txtNewSheet = new TextBox { Location = new Point(262, 96), Width = 140, Font = FixedUi.CreateFont(11.5F) };
            var btnAddSheet = MakeFlatButton("+ Thêm", 80, 26, Color.FromArgb(16, 120, 200), Color.White);
            btnAddSheet.Location = new Point(262, 42);
            btnAddSheet.Click += (a, b) =>
            {
                string v = txtNewSheet.Text.Trim();
                if (!string.IsNullOrEmpty(v) && !lstRollerSheets.Items.Contains(v))
                {
                    lstRollerSheets.Items.Add(v);
                    txtNewSheet.Clear();
                    SaveSheetList();
                }
            };

            var btnRemoveSheet = MakeFlatButton("- Xóa", 80, 26, Color.FromArgb(185, 28, 28), Color.White);
            btnRemoveSheet.Location = new Point(348, 42);
            btnRemoveSheet.Click += (a, b) =>
            {
                if (lstRollerSheets.SelectedIndex >= 0)
                {
                    lstRollerSheets.Items.RemoveAt(lstRollerSheets.SelectedIndex);
                    SaveSheetList();
                }
            };

            var btnLoadBtvtSheets = MakeFlatButton("Nạp sheet từ BTVT", 130, 26, Color.FromArgb(5, 150, 105), Color.White);
            btnLoadBtvtSheets.Location = new Point(262, 70);
            btnLoadBtvtSheets.Click += (a, b) =>
            {
                string path = txtBtvtFile.Text.Trim();
                var names = AutoBtvtService.GetSheetNames(app, path);
                if (names.Count == 0)
                {
                    MessageBox.Show("Không đọc được sheet từ file BTVT.", "Thông báo");
                    return;
                }
                lstRollerSheets.Items.Clear();
                foreach (var n in names) lstRollerSheets.Items.Add(n);
                SaveSheetList();
            };

            AddRow(g2, "Cột vị trí 1:", 500, 22, 625, 20, 55, txtClassifyCol1 = MakeTextBox(s.ClassifyCol1));
            AddPickBtn(g2, 686, 19, () => PickCell(txtClassifyCol1, "Chọn cột vị trí 1", true));
            AddRow(g2, "Cột vị trí 2:", 500, 52, 625, 50, 55, txtClassifyCol2 = MakeTextBox(s.ClassifyCol2));
            AddPickBtn(g2, 686, 49, () => PickCell(txtClassifyCol2, "Chọn cột vị trí 2", true));
            AddRow(g2, "Cột công thức vị trí 4:", 500, 82, 625, 80, 55, txtFormulaCol = MakeTextBox(s.FormulaCol));
            AddPickBtn(g2, 686, 79, () => PickCell(txtFormulaCol, "Chọn cột công thức 1*/2*", true));

            g2.Controls.AddRange(new Control[]
            {
                lblSheets, lstRollerSheets, txtNewSheet, btnAddSheet, btnRemoveSheet, btnLoadBtvtSheets
            });

            // ===== 3c =====
            var g3 = MakeGroup("Bước 3c: Patterns EndCap / Vòng bi", gLeft, 280, gWidth, 88);
            AddRow(g3, "EndCap contact:", 12, 24, 145, 22, 120, txtPattern1 = MakeTextBox(s.EndCapPattern1));
            AddRow(g3, "EndCap TKIII:", 12, 54, 145, 52, 120, txtPattern2 = MakeTextBox(s.EndCapPattern2));
            AddRow(g3, "Bearing nhóm 1 (62):", 370, 24, 510, 22, 90, txtBearing62 = MakeTextBox(s.BearingPrefix62));
            AddRow(g3, "Bearing nhóm 2 (63):", 370, 54, 510, 52, 90, txtBearing63 = MakeTextBox(s.BearingPrefix63));

            // ===== 3d =====
            var g3d = MakeGroup("Bước 3d: Dò block theo vòng bi", gLeft, 374, gWidth, 76);
            AddRow(g3d, "Cột chỉ mục:", 12, 26, 135, 24, 55, txtIndexCol = MakeTextBox(s.BtvtIndexCol));
            AddPickBtn(g3d, 194, 23, () => PickCell(txtIndexCol, "Chọn cột chỉ mục (VD A)", true));
            AddRow(g3d, "Nhảy + cột:", 290, 26, 390, 24, 45, txtShiftCols = MakeTextBox(s.BtvtShiftCols.ToString()));
            g3d.Controls.Add(new Label { Text = "(A → B = 1)", Location = new Point(440, 28), AutoSize = true, Font = FixedUi.CreateFont(10.5F), ForeColor = Color.FromArgb(107, 114, 128) });
            AddRow(g3d, "Cột cuối copy:", 550, 26, 675, 24, 55, txtBlockEndCol = MakeTextBox(s.BtvtBlockEndCol));
            AddPickBtn(g3d, 734, 23, () => PickCell(txtBlockEndCol, "Chọn cột cuối block (VD J)", true));

            // ===== 2 + 2c (đã bỏ Chế độ 2c, luôn NewFile) =====
            var g4 = MakeGroup("Bước 2/2c: File BTVT mẫu (nội bộ) & File đích", gLeft, 456, gWidth, 172);

            // Row 1 — BTVT template
            g4.Controls.Add(new Label
            {
                Text = "File BTVT mẫu (copy vào thư mục nội bộ):",
                Location = new Point(12, 26),
                AutoSize = true,
                Font = FixedUi.CreateFont(11F)
            });
            txtBtvtFile = MakeTextBox(s.BtvtFilePath);
            txtBtvtFile.TextAlign = HorizontalAlignment.Left;
            txtBtvtFile.Location = new Point(230, 23);
            txtBtvtFile.Width = 430;

            var btnPickBtvtFile = MakeFlatButton("Chọn file...", 85, 25, Color.FromArgb(16, 120, 200), Color.White);
            btnPickBtvtFile.Location = new Point(666, 22);
            btnPickBtvtFile.Click += (a, b) => PickBtvtTemplateFile();

            var btnClearBtvt = MakeFlatButton("Xóa", 40, 25, Color.FromArgb(229, 231, 235), Color.FromArgb(55, 65, 81));
            btnClearBtvt.Location = new Point(756, 22);
            btnClearBtvt.Click += (a, b) => txtBtvtFile.Text = "";

            g4.Controls.AddRange(new Control[] { txtBtvtFile, btnPickBtvtFile, btnClearBtvt });

            // Row 2 — File đích (đã bỏ Chế độ 2c)
            AddRow(g4, "File đích (file bóc vật tư):", 12, 58, 230, 55, 430,
                txtDestFile = MakeTextBox(s.DestFilePath));
            txtDestFile.TextAlign = HorizontalAlignment.Left;
            var btnPickDestFile = MakeFlatButton("Chọn...", 62, 25, Color.FromArgb(16, 120, 200), Color.White);
            btnPickDestFile.Location = new Point(666, 55);
            btnPickDestFile.Click += (a, b) => PickExcelFile(txtDestFile, "Chọn file Excel đích",
                "Excel Files (*.xls;*.xlsx;*.xlsm)|*.xls;*.xlsx;*.xlsm|All Files (*.*)|*.*");
            g4.Controls.Add(btnPickDestFile);

            // Row 3 — Sheet đích + Ô bắt đầu
            g4.Controls.Add(new Label { Text = "Tên sheet đích (2c):", Location = new Point(12, 90), AutoSize = true, Font = FixedUi.CreateFont(11F) });
            cbDestSheet = new ComboBox { Location = new Point(155, 87), Width = 170, DropDownStyle = ComboBoxStyle.DropDown, Font = FixedUi.CreateFont(12F) };
            cbDestSheet.Items.Add(s.DestSheetName);
            cbDestSheet.Text = s.DestSheetName;
            g4.Controls.Add(cbDestSheet);

            var btnLoadDestSheets = MakeFlatButton("Nạp sheet hiện tại", 125, 25, Color.FromArgb(5, 150, 105), Color.White);
            btnLoadDestSheets.Location = new Point(332, 86);
            btnLoadDestSheets.Click += (a, b) =>
            {
                string path = txtDestFile.Text.Trim();
                var names = AutoBtvtService.GetSheetNames(app, path);
                cbDestSheet.Items.Clear();
                foreach (var n in names) cbDestSheet.Items.Add(n);
                if (names.Count > 0) cbDestSheet.SelectedIndex = 0;
            };
            g4.Controls.Add(btnLoadDestSheets);

            AddRow(g4, "Ô bắt đầu ghi:", 500, 90, 615, 88, 65, txtDestStart = MakeTextBox(s.DestStartCell));
            AddPickBtn(g4, 686, 85, () => PickCell(txtDestStart, "Chọn ô bắt đầu ghi", false));

            // ===== Options =====
            chkSkipHeader = new CheckBox
            {
                Text = "Bỏ qua dòng tiêu đề nhóm",
                Checked = s.SkipGroupHeader,
                Location = new Point(gLeft, 644),
                AutoSize = true,
                Font = FixedUi.CreateFont(11.5F)
            };
            chkKeepFormulas = new CheckBox
            {
                Text = "Giữ nguyên công thức khi copy",
                Checked = s.KeepFormulas,
                Location = new Point(420, 644),
                AutoSize = true,
                Font = FixedUi.CreateFont(11.5F)
            };
            chkFallback = new CheckBox
            {
                Text = "Bước 6: Copy bảng mẫu cho mục thiếu dữ liệu",
                Checked = s.CopyFallbackMissing,
                Location = new Point(gLeft, 672),
                AutoSize = true,
                Font = FixedUi.CreateFont(11.5F)
            };
            chkStep5Rename = new CheckBox
            {
                Text = "Bước 5: Đổi tên chỉ mục theo tên vật tư",
                Checked = s.Step5RenameIndexByItemName,
                Location = new Point(420, 672),
                AutoSize = true,
                Font = FixedUi.CreateFont(11.5F)
            };

            chkFallback.CheckedChanged += (a, b) =>
            {
                s.CopyFallbackMissing = chkFallback.Checked;
                AutoBtvtService.SaveSettings(s);
            };
            chkStep5Rename.CheckedChanged += (a, b) =>
            {
                s.Step5RenameIndexByItemName = chkStep5Rename.Checked;
                AutoBtvtService.SaveSettings(s);
            };

            var btnSave = new Button
            {
                Text = "Lưu cài đặt",
                Location = new Point(600, 714),
                Size = new Size(125, 36),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = FixedUi.CreateFont(12F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += BtnSave_Click;

            var btnCancel = new Button
            {
                Text = "Hủy",
                Location = new Point(732, 714),
                Size = new Size(94, 36),
                Font = FixedUi.CreateFont(12F)
            };
            btnCancel.Click += (a, b) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[]
            {
                g1, g2, g3, g3d, g4,
                chkSkipHeader, chkKeepFormulas, chkFallback, chkStep5Rename,
                btnSave, btnCancel
            });
        }

        // ===== Chọn file BTVT mẫu → copy vào thư mục nội bộ =====
        private void PickBtvtTemplateFile()
        {
            if (txtBtvtFile == null) return;
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Chọn file BTVT mẫu (sẽ được copy vào thư mục nội bộ Add-in)";
                dlg.Filter = "Excel Files (*.xls;*.xlsx;*.xlsm)|*.xls;*.xlsx;*.xlsm|All Files (*.*)|*.*";
                dlg.CheckFileExists = true;

                string cur = txtBtvtFile.Text.Trim();
                if (!string.IsNullOrWhiteSpace(cur))
                {
                    try
                    {
                        string dir = System.IO.Path.GetDirectoryName(cur);
                        if (System.IO.Directory.Exists(dir)) dlg.InitialDirectory = dir;
                    }
                    catch { }
                }

                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                string local = AutoBtvtService.InstallBtvtTemplate(dlg.FileName);
                if (string.IsNullOrEmpty(local))
                {
                    MessageBox.Show(
                        "Không thể copy file BTVT vào thư mục nội bộ Add-in.\n" +
                        "Có thể file đang mở trong Excel hoặc không có quyền ghi.",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                txtBtvtFile.Text = local;
                s.BtvtFilePath = local;
                AutoBtvtService.SaveSettings(s);
            }
        }

        private void SaveSheetList()
        {
            s.RollerSheets = new List<string>();
            foreach (var obj in lstRollerSheets.Items)
            {
                string v = obj?.ToString()?.Trim();
                if (!string.IsNullOrEmpty(v)) s.RollerSheets.Add(v);
            }
            AutoBtvtService.SaveSettings(s);
        }

        private static GroupBox MakeGroup(string text, int x, int y, int w, int h)
        {
            return new GroupBox
            {
                Text = text,
                Location = new Point(x, y),
                Size = new Size(w, h),
                Font = FixedUi.CreateFont(11.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(31, 41, 55)
            };
        }

        private static TextBox MakeTextBox(string text)
        {
            return new TextBox { Text = text ?? "", TextAlign = HorizontalAlignment.Center, Font = FixedUi.CreateFont(12F) };
        }

        private static void AddRow(GroupBox g, string lbl, int lx, int ly, int tx, int ty, int tw, TextBox tb)
        {
            var l = new Label { Text = lbl, Location = new Point(lx, ly), AutoSize = true, Font = FixedUi.CreateFont(11F) };
            tb.Location = new Point(tx, ty);
            tb.Width = tw;
            g.Controls.Add(l);
            g.Controls.Add(tb);
        }

        private void AddPickBtn(GroupBox g, int x, int y, Action onClick)
        {
            var btn = MakeFlatButton("Chọn…", 58, 24, Color.FromArgb(16, 120, 200), Color.White);
            btn.Location = new Point(x, y);
            btn.Font = FixedUi.CreateFont(10F, FontStyle.Bold);
            btn.Click += (s, e) => onClick?.Invoke();
            g.Controls.Add(btn);
        }

        private static Button MakeFlatButton(string text, int width, int height, Color bg, Color fg)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = fg,
                Font = FixedUi.CreateFont(10.5F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void PickExcelFile(TextBox target, string title, string filter)
        {
            if (target == null) return;
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = title;
                dlg.Filter = filter;
                dlg.CheckFileExists = false;
                if (!string.IsNullOrWhiteSpace(target.Text))
                {
                    try
                    {
                        string dir = System.IO.Path.GetDirectoryName(target.Text);
                        if (System.IO.Directory.Exists(dir)) dlg.InitialDirectory = dir;
                    }
                    catch { }
                }
                if (dlg.ShowDialog(this) == DialogResult.OK) target.Text = dlg.FileName;
            }
        }

        private void PickCell(TextBox target, string prompt, bool columnOnly)
        {
            if (app == null || target == null) return;
            try
            {
                Hide();
                Thread.Sleep(150);
                app.Visible = true;
                try
                {
                    if (app.WindowState == Excel.XlWindowState.xlMinimized)
                        app.WindowState = Excel.XlWindowState.xlNormal;
                    if (app.ActiveWindow != null) app.ActiveWindow.Activate();
                }
                catch { }

                Excel.Range cell = app.InputBox(
                    prompt, "Chọn ô trên Excel",
                    string.IsNullOrWhiteSpace(target.Text) ? (columnOnly ? "A1" : "B9") : target.Text,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    if (columnOnly)
                        target.Text = AutoBtvtService.ColLetterFromIndex(cell.Column);
                    else
                        target.Text = cell.Address[false, false].Replace("$", "");
                    AutoBtvtService.ReleaseCom(cell);
                }
            }
            catch { }
            finally
            {
                Show();
                Activate();
                BringToFront();
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            s.QuoteStartCell = txtStartCell.Text.Trim().Replace("$", "");
            s.QuoteEndCol = AutoBtvtService.SanitizeCol(txtEndCol.Text, "AY");
            s.QuoteNameCol = AutoBtvtService.SanitizeCol(txtNameCol.Text, "B");
            s.QuoteSealTypeCol = AutoBtvtService.SanitizeCol(txtSealCol.Text, "AG");
            s.QuoteEndCapCol = AutoBtvtService.SanitizeCol(txtEndCapCol.Text, "AI");
            s.QuoteBearingCol = AutoBtvtService.SanitizeCol(txtBearingCol.Text, "AE");

            s.ClassifyCol1 = AutoBtvtService.SanitizeCol(txtClassifyCol1.Text, "AS");
            s.ClassifyCol2 = AutoBtvtService.SanitizeCol(txtClassifyCol2.Text, "AV");
            s.FormulaCol = AutoBtvtService.SanitizeCol(txtFormulaCol.Text, "AH");

            s.EndCapPattern1 = txtPattern1.Text.Trim();
            s.EndCapPattern2 = txtPattern2.Text.Trim();
            s.BearingPrefix62 = txtBearing62.Text.Trim();
            s.BearingPrefix63 = txtBearing63.Text.Trim();

            s.BtvtIndexCol = AutoBtvtService.SanitizeCol(txtIndexCol.Text, "A");
            if (!int.TryParse(txtShiftCols.Text.Trim(), out int shift) || shift < 0) shift = 1;
            s.BtvtShiftCols = shift;
            s.BtvtBlockEndCol = AutoBtvtService.SanitizeCol(txtBlockEndCol.Text, "I");

            SaveSheetList();

            // File BTVT mẫu: nếu đang trỏ ra ngoài thư mục nội bộ → copy vào
            string btvtPath = txtBtvtFile.Text.Trim();
            if (!string.IsNullOrWhiteSpace(btvtPath) && System.IO.File.Exists(btvtPath)
                && !AutoBtvtService.IsInsideBtvtTemplateFolder(btvtPath))
            {
                string local = AutoBtvtService.InstallBtvtTemplate(btvtPath);
                if (!string.IsNullOrEmpty(local)) btvtPath = local;
            }
            s.BtvtFilePath = btvtPath;

            s.DestFilePath = txtDestFile.Text.Trim();
            s.DestSheetName = string.IsNullOrWhiteSpace(cbDestSheet.Text) ? "THCL" : cbDestSheet.Text.Trim();
            s.DestStartCell = string.IsNullOrWhiteSpace(txtDestStart.Text) ? "A1" : txtDestStart.Text.Trim().Replace("$", "");

            s.SkipGroupHeader = chkSkipHeader.Checked;
            s.KeepFormulas = chkKeepFormulas.Checked;
            s.CopyFallbackMissing = chkFallback.Checked;
            s.Step5RenameIndexByItemName = chkStep5Rename.Checked;

            AutoBtvtService.SaveSettings(s);
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}