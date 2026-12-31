using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    internal sealed class AutoBtvtStep5SettingsForm : Form
    {
        private readonly AutoBtvtSettings s;
        private readonly Excel.Application app;

        // Nguồn
        private TextBox txtSrcSl, txtSrcDai, txtSrcDaiTruc, txtSrcTen;

        // Đĩa cao su 2 list riêng
        private TextBox txtSrcDia1, txtSrcDia2;
        private ListBox lstDia1, lstDia2;
        private TextBox txtNewDia1, txtNewDia2;

        // Đích
        private TextBox txtDestSl;
        private CheckBox chkRenameIndex;
        private TextBox txtDestIndexNameCol;
        private TextBox txtDestPipeName, txtDestPipeLen, txtDestShaftLen, txtDestRubSl;

        // Tùy chọn
        private TextBox txtDestStartRow, txtTrucAdd;
        private CheckBox chkOverwrite;

        public AutoBtvtStep5SettingsForm(Excel.Application app, AutoBtvtSettings settings)
        {
            this.app = app;
            this.s = settings ?? new AutoBtvtSettings();

            AutoScaleMode = AutoScaleMode.None;
            Font = FixedUi.CreateFont(12F);

            Text = "Cấu hình Bước 5 - Nguồn & Đích";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            ClientSize = new Size(920, 860);
            AutoScroll = true;
            BackColor = Color.FromArgb(249, 250, 251);

            int gLeft = 14;
            int gWidth = 888;

            // ===== Nguồn Bước 5 =====
            var gSrc5 = MakeGroup("Bước 5: Nguồn (cột trên báo giá)", gLeft, 8, gWidth, 96);
            AddRow(gSrc5, "SL sản phẩm:", 12, 26, 145, 24, 60, txtSrcSl = MakeTb(s.Step5SrcSlCol));
            AddPick(gSrc5, 210, 21, () => PickCol(txtSrcSl, "Chọn cột SL sản phẩm"));
            AddRow(gSrc5, "Dài ống:", 460, 26, 570, 24, 60, txtSrcDai = MakeTb(s.Step5SrcDaiOngCol));
            AddPick(gSrc5, 634, 21, () => PickCol(txtSrcDai, "Chọn cột Dài ống"));
            AddRow(gSrc5, "Tên ống:", 12, 56, 145, 54, 60, txtSrcTen = MakeTb(s.Step5SrcTenOngCol));
            AddPick(gSrc5, 210, 51, () => PickCol(txtSrcTen, "Chọn cột Tên ống (D88,3 x 3)"));
            AddRow(gSrc5, "Dài trục:", 460, 56, 570, 54, 60, txtSrcDaiTruc = MakeTb(s.Step5SrcDaiTrucCol));
            AddPick(gSrc5, 634, 51, () => PickCol(txtSrcDaiTruc, "Chọn cột Dài trục"));

            // ===== Đĩa cao su vị trí 1 =====
            var gRub1 = MakeGroup("Bước 6: Đĩa cao su vị trí 1 (IMR/RR)", gLeft, 112, gWidth, 148);
            AddRow(gRub1, "Cột nguồn SL vị trí 1:", 12, 26, 180, 24, 60,
                txtSrcDia1 = MakeTb(s.Step6SrcDiaCaoSuCol1));
            AddPick(gRub1, 246, 21, () => PickCol(txtSrcDia1, "Chọn cột SL đĩa cao su vị trí 1 (AT)"));

            gRub1.Controls.Add(new Label
            {
                Text = "Từ khóa nhận diện dòng đích (chứa chuỗi con, không phân biệt hoa/thường):",
                Location = new Point(12, 54),
                AutoSize = true,
                Font = FixedUi.CreateFont(11F)
            });

            lstDia1 = new ListBox
            {
                Location = new Point(12, 76),
                Size = new Size(360, 60),
                Font = FixedUi.CreateFont(11.5F)
            };
            if (s.Step6DiaCaoSuList1 != null)
                foreach (var kw in s.Step6DiaCaoSuList1) lstDia1.Items.Add(kw);

            txtNewDia1 = new TextBox { Location = new Point(380, 76), Width = 200, Font = FixedUi.CreateFont(11.5F) };
            var btnAddDia1 = MakeFlatButton("+ Thêm", 78, 22, Color.FromArgb(16, 120, 200), Color.White);
            btnAddDia1.Location = new Point(586, 75);
            btnAddDia1.Click += (a, b) =>
            {
                string v = txtNewDia1.Text.Trim();
                if (!string.IsNullOrEmpty(v) && !lstDia1.Items.Contains(v))
                {
                    lstDia1.Items.Add(v);
                    txtNewDia1.Clear();
                }
            };
            var btnDelDia1 = MakeFlatButton("- Xóa", 78, 22, Color.FromArgb(185, 28, 28), Color.White);
            btnDelDia1.Location = new Point(586, 99);
            btnDelDia1.Click += (a, b) =>
            {
                if (lstDia1.SelectedIndex >= 0) lstDia1.Items.RemoveAt(lstDia1.SelectedIndex);
            };

            gRub1.Controls.AddRange(new Control[] { lstDia1, txtNewDia1, btnAddDia1, btnDelDia1 });

            // ===== Đĩa cao su vị trí 2 =====
            var gRub2 = MakeGroup("Bước 6: Đĩa cao su vị trí 2 (RRR/IS)", gLeft, 268, gWidth, 148);
            AddRow(gRub2, "Cột nguồn SL vị trí 2:", 12, 26, 180, 24, 60,
                txtSrcDia2 = MakeTb(s.Step6SrcDiaCaoSuCol2));
            AddPick(gRub2, 246, 21, () => PickCol(txtSrcDia2, "Chọn cột SL đĩa cao su vị trí 2 (AW)"));

            gRub2.Controls.Add(new Label
            {
                Text = "Từ khóa nhận diện dòng đích (chứa chuỗi con, không phân biệt hoa/thường):",
                Location = new Point(12, 54),
                AutoSize = true,
                Font = FixedUi.CreateFont(11F)
            });

            lstDia2 = new ListBox
            {
                Location = new Point(12, 76),
                Size = new Size(360, 60),
                Font = FixedUi.CreateFont(11.5F)
            };
            if (s.Step6DiaCaoSuList2 != null)
                foreach (var kw in s.Step6DiaCaoSuList2) lstDia2.Items.Add(kw);

            txtNewDia2 = new TextBox { Location = new Point(380, 76), Width = 200, Font = FixedUi.CreateFont(11.5F) };
            var btnAddDia2 = MakeFlatButton("+ Thêm", 78, 22, Color.FromArgb(16, 120, 200), Color.White);
            btnAddDia2.Location = new Point(586, 75);
            btnAddDia2.Click += (a, b) =>
            {
                string v = txtNewDia2.Text.Trim();
                if (!string.IsNullOrEmpty(v) && !lstDia2.Items.Contains(v))
                {
                    lstDia2.Items.Add(v);
                    txtNewDia2.Clear();
                }
            };
            var btnDelDia2 = MakeFlatButton("- Xóa", 78, 22, Color.FromArgb(185, 28, 28), Color.White);
            btnDelDia2.Location = new Point(586, 99);
            btnDelDia2.Click += (a, b) =>
            {
                if (lstDia2.SelectedIndex >= 0) lstDia2.Items.RemoveAt(lstDia2.SelectedIndex);
            };

            gRub2.Controls.AddRange(new Control[] { lstDia2, txtNewDia2, btnAddDia2, btnDelDia2 });

            // ===== Đích SL =====
            var gDest5 = MakeGroup("Bước 5: Đích cột SL sản phẩm (ghi xuống dòng dưới chỉ mục)", gLeft, 424, gWidth, 66);
            AddRow(gDest5, "Cột SL sản phẩm:", 12, 26, 155, 24, 55, txtDestSl = MakeTb(s.Step5DestSlCol));
            AddPick(gDest5, 214, 21, () => PickCol(txtDestSl, "Chọn cột đích SL sản phẩm (VD D)"));

            // ===== Đổi tên chỉ mục =====
            var gRename = MakeGroup("Bước 5: Đổi tên chỉ mục", gLeft, 498, gWidth, 88);
            chkRenameIndex = new CheckBox
            {
                Text = "Đổi tên dòng chỉ mục (1, Con lăn...) thành tên vật tư trong báo giá",
                Checked = s.Step5RenameIndexByItemName,
                Location = new Point(12, 26),
                AutoSize = true,
                Font = FixedUi.CreateFont(11.5F)
            };
            AddRow(gRename, "Cột tên chỉ mục (A):", 12, 56, 180, 54, 55,
                txtDestIndexNameCol = MakeTb(s.Step5DestIndexNameCol));
            AddPick(gRename, 242, 51, () => PickCol(txtDestIndexNameCol, "Chọn cột đặt tên chỉ mục (VD A)"));
            gRename.Controls.Add(chkRenameIndex);

            // ===== Đích Pipe / Shaft / Rubber =====
            var gDestPipe = MakeGroup("Bước 5: Đích dòng Pipe Ø / Shaft / Rubber Disc", gLeft, 594, gWidth, 112);
            AddRow(gDestPipe, "Cột tên Pipe (dò Pipe/Shaft/Rubber):", 12, 26, 270, 24, 55,
                txtDestPipeName = MakeTb(s.Step5DestPipeNameCol));
            AddPick(gDestPipe, 332, 21, () => PickCol(txtDestPipeName, "Chọn cột tên linh kiện (VD B)"));
            AddRow(gDestPipe, "Cột chiều dài Pipe:", 460, 26, 610, 24, 55,
                txtDestPipeLen = MakeTb(s.Step5DestPipeLenCol));
            AddPick(gDestPipe, 672, 21, () => PickCol(txtDestPipeLen, "Chọn cột đích chiều dài Pipe"));
            AddRow(gDestPipe, "Cột chiều dài trục:", 12, 56, 175, 54, 55,
                txtDestShaftLen = MakeTb(s.Step5DestShaftLenCol));
            AddPick(gDestPipe, 236, 51, () => PickCol(txtDestShaftLen, "Chọn cột đích chiều dài trục"));
            AddRow(gDestPipe, "Cột SL đĩa cao su:", 460, 56, 610, 54, 55,
                txtDestRubSl = MakeTb(s.Step5DestRubberSlCol));
            AddPick(gDestPipe, 672, 51, () => PickCol(txtDestRubSl, "Chọn cột đích SL đĩa cao su"));

            // ===== Tùy chọn =====
            var gOpt = MakeGroup("Tùy chọn", gLeft, 714, gWidth, 80);
            AddRow(gOpt, "Dòng bắt đầu ghi (0 = tự động):", 12, 26, 240, 24, 60,
                txtDestStartRow = MakeTb(s.Step5DestStartRow.ToString()));
            AddRow(gOpt, "Cộng dài trục khi thiếu nguồn:", 460, 26, 660, 24, 60,
                txtTrucAdd = MakeTb(s.Step5TrucAdd.ToString()));
            chkOverwrite = new CheckBox
            {
                Text = "Ghi đè ô đã có dữ liệu",
                Checked = s.Step5Overwrite,
                Location = new Point(12, 56),
                AutoSize = true,
                Font = FixedUi.CreateFont(11.5F)
            };
            gOpt.Controls.Add(chkOverwrite);

            // Buttons
            var btnSave = new Button
            {
                Text = "Lưu cài đặt",
                Location = new Point(640, 814),
                Size = new Size(125, 34),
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
                Location = new Point(772, 814),
                Size = new Size(94, 34),
                Font = FixedUi.CreateFont(12F)
            };
            btnCancel.Click += (a, b) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[]
            {
                gSrc5, gRub1, gRub2, gDest5, gRename, gDestPipe, gOpt, btnSave, btnCancel
            });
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

        private static TextBox MakeTb(string text)
        {
            return new TextBox
            {
                Text = text ?? "",
                TextAlign = HorizontalAlignment.Center,
                Font = FixedUi.CreateFont(12F)
            };
        }

        private static void AddRow(GroupBox g, string lbl, int lx, int ly, int tx, int ty, int tw, TextBox tb)
        {
            var l = new Label { Text = lbl, Location = new Point(lx, ly), AutoSize = true, Font = FixedUi.CreateFont(11F) };
            tb.Location = new Point(tx, ty); tb.Width = tw;
            g.Controls.Add(l); g.Controls.Add(tb);
        }

        private void AddPick(GroupBox g, int x, int y, Action onClick)
        {
            var btn = new Button
            {
                Text = "Chọn…",
                Location = new Point(x, y),
                Size = new Size(60, 24),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(16, 120, 200),
                ForeColor = Color.White,
                Font = FixedUi.CreateFont(10F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.Click += (a, b) => onClick?.Invoke();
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

        private void PickCol(TextBox target, string prompt)
        {
            if (app == null || target == null) return;
            var owner = this.Owner;
            bool ownerVis = owner != null && owner.Visible;

            try
            {
                Hide();
                if (owner != null) owner.Hide();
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
                    prompt, "Chọn cột trên Excel",
                    string.IsNullOrWhiteSpace(target.Text) ? "A1" : target.Text + "1",
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    target.Text = AutoBtvtService.ColLetterFromIndex(cell.Column);
                    AutoBtvtService.ReleaseCom(cell);
                }
            }
            catch { }
            finally
            {
                Show();
                if (owner != null && ownerVis) owner.Show();
                Activate(); BringToFront();
            }
        }

        private static double ParseD(string text, double def)
        {
            if (string.IsNullOrWhiteSpace(text)) return def;
            double.TryParse(text.Trim().Replace(",", "."),
                System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out double v);
            return v;
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            s.Step5SrcSlCol = AutoBtvtService.SanitizeCol(txtSrcSl.Text, "");
            s.Step5SrcDaiOngCol = AutoBtvtService.SanitizeCol(txtSrcDai.Text, "");
            s.Step5SrcDaiTrucCol = AutoBtvtService.SanitizeCol(txtSrcDaiTruc.Text, "");
            s.Step5SrcTenOngCol = AutoBtvtService.SanitizeCol(txtSrcTen.Text, "");

            s.Step6SrcDiaCaoSuCol1 = AutoBtvtService.SanitizeCol(txtSrcDia1.Text, "");
            s.Step6SrcDiaCaoSuCol2 = AutoBtvtService.SanitizeCol(txtSrcDia2.Text, "");

            s.Step6DiaCaoSuList1 = new List<string>();
            foreach (var it in lstDia1.Items)
            {
                string v = it?.ToString()?.Trim();
                if (!string.IsNullOrEmpty(v)) s.Step6DiaCaoSuList1.Add(v);
            }
            s.Step6DiaCaoSuList2 = new List<string>();
            foreach (var it in lstDia2.Items)
            {
                string v = it?.ToString()?.Trim();
                if (!string.IsNullOrEmpty(v)) s.Step6DiaCaoSuList2.Add(v);
            }

            s.Step5DestSlCol = AutoBtvtService.SanitizeCol(txtDestSl.Text, "D");

            s.Step5RenameIndexByItemName = chkRenameIndex.Checked;
            s.Step5DestIndexNameCol = AutoBtvtService.SanitizeCol(txtDestIndexNameCol.Text, "A");

            s.Step5DestPipeNameCol = AutoBtvtService.SanitizeCol(txtDestPipeName.Text, "B");
            s.Step5DestPipeLenCol = AutoBtvtService.SanitizeCol(txtDestPipeLen.Text, "E");
            s.Step5DestShaftLenCol = AutoBtvtService.SanitizeCol(txtDestShaftLen.Text, "E");
            s.Step5DestRubberSlCol = AutoBtvtService.SanitizeCol(txtDestRubSl.Text, "E");

            if (!int.TryParse(txtDestStartRow.Text.Trim(), out int row) || row < 0) row = 0;
            s.Step5DestStartRow = row;
            s.Step5TrucAdd = ParseD(txtTrucAdd.Text, 32);
            s.Step5Overwrite = chkOverwrite.Checked;

            AutoBtvtService.SaveSettings(s);
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}