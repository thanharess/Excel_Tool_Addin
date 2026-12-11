using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.data
{
    public sealed class UniqueTextCommand : ExcelCommandBase
    {
        private readonly Excel.Application app;

        public UniqueTextCommand(Excel.Application app)
        {
            this.app = app;
        }

        public void Execute()
        {
            try
            {
                // 1. Kiểm tra vùng chọn
                Excel.Range selection = app.Selection as Excel.Range;
                if (selection == null)
                {
                    MessageBox.Show("Vui lòng bôi đen vùng dữ liệu cần lọc trước khi bấm nút!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 2. Trích xuất dữ liệu thô
                var rawItems = new List<string>();
                object rawValue = selection.Value2;
                if (rawValue != null)
                {
                    if (rawValue is object[,] values)
                    {
                        int rows = values.GetLength(0);
                        int cols = values.GetLength(1);
                        for (int r = 1; r <= rows; r++)
                        {
                            for (int c = 1; c <= cols; c++)
                            {
                                if (values[r, c] != null)
                                    rawItems.Add(values[r, c].ToString());
                            }
                        }
                    }
                    else if (rawValue is string singleStr)
                    {
                        rawItems.Add(singleStr);
                    }
                }

                if (rawItems.Count == 0)
                {
                    MessageBox.Show("Vùng chọn không có dữ liệu chữ.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // 3. Mở form
                using (var form = new UniqueTextForm(app, rawItems))
                {
                    form.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("Lọc dữ liệu duy nhất", ex);
            }
        }
    }

    internal sealed class UniqueTextForm : Form
    {
        // ── Palette ──
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);
        private static readonly Color C_White = Color.White;

        private readonly Excel.Application app;
        private readonly List<string> rawItems;

        // UI Controls
        private CheckedListBox clbItems;
        private ComboBox cbSort;
        private TextBox txtDelimiter;
        private CheckBox chkSplit;
        private RadioButton rbRow, rbCol;
        private TextBox txtDestination;
        private Label lblCount;
        private Button btnExecute;

        public UniqueTextForm(Excel.Application app, List<string> rawItems)
        {
            this.app = app;
            this.rawItems = rawItems;

            Text = "Lọc Dữ Liệu Duy Nhất";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(500, 600);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;

            // 1. Tiêu đề
            var lblTitle = new Label
            {
                Text = "Trích xuất dữ liệu không trùng lặp",
                Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(20, 15)
            };

            // 2. Tùy chọn tách chữ
            chkSplit = new CheckBox
            {
                Text = "Tách chữ bằng dấu:",
                Checked = true,
                Location = new Point(22, 55),
                AutoSize = true,
                ForeColor = C_Text
            };

            txtDelimiter = new TextBox
            {
                Text = ",; ", // Dấu phẩy, chấm phẩy, khoảng trắng
                Location = new Point(160, 53),
                Width = 100
            };

            var lblHint = new Label
            {
                Text = "(Để trống để lấy nguyên ô)",
                ForeColor = Color.Gray,
                Font = new Font("Segoe UI", 8.5F, FontStyle.Italic),
                AutoSize = true,
                Location = new Point(270, 56)
            };

            // 3. Tùy chọn Sắp xếp
            var lblSort = new Label { Text = "Sắp xếp:", Location = new Point(22, 90), AutoSize = true, ForeColor = C_Text };
            cbSort = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(100, 88),
                Width = 200
            };
            cbSort.Items.AddRange(new object[] { "Giữ nguyên thứ tự", "Sắp xếp A - Z", "Sắp xếp Z - A" });
            cbSort.SelectedIndex = 0;
            cbSort.SelectedIndexChanged += (s, e) => RefreshList();

            // 4. Danh sách CheckedListBox
            var lblList = new Label { Text = "Danh sách dữ liệu (Bỏ tích để loại bỏ):", Location = new Point(22, 125), AutoSize = true, ForeColor = C_Text };

            clbItems = new CheckedListBox
            {
                Location = new Point(22, 145),
                Size = new Size(455, 300),
                CheckOnClick = true,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 11F),
                BackColor = C_White
            };
            clbItems.ItemCheck += (s, e) => UpdateCount();

            // Nút Chọn tất cả / Bỏ chọn
            var btnCheckAll = MakeFlatButton("Chọn tất cả", 100, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCheckAll.Location = new Point(22, 455);
            btnCheckAll.Click += (s, e) => SetAllChecked(true);

            var btnUncheckAll = MakeFlatButton("Bỏ chọn tất cả", 110, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnUncheckAll.Location = new Point(130, 455);
            btnUncheckAll.Click += (s, e) => SetAllChecked(false);

            lblCount = new Label
            {
                Text = "0 mục được chọn",
                Location = new Point(260, 463),
                AutoSize = true,
                ForeColor = C_Primary,
                Font = new Font("Segoe UI", 10F, FontStyle.Bold)
            };

            // 5. Xuất dữ liệu
            var grpExport = new GroupBox
            {
                Text = "Tùy chọn xuất",
                Location = new Point(22, 485),
                Size = new Size(455, 60),
                ForeColor = C_Text
            };

            rbRow = new RadioButton { Text = "Xuất theo Hàng (Ngang)", Location = new Point(10, 25), Checked = true, AutoSize = true };
            rbCol = new RadioButton { Text = "Xuất theo Cột (Dọc)", Location = new Point(200, 25), AutoSize = true };
            grpExport.Controls.AddRange(new Control[] { rbRow, rbCol });

            // 6. Vị trí xuất & Nút chạy
            var btnPick = MakeFlatButton("Chọn ô xuất...", 120, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnPick.Location = new Point(22, 555);
            btnPick.Click += BtnPick_Click;

            txtDestination = new TextBox
            {
                Location = new Point(150, 558),
                Width = 130,
                ReadOnly = true,
                Text = "(Chưa chọn)",
                Font = new Font("Segoe UI", 10F, FontStyle.Bold)
            };

            btnExecute = MakeFlatButton("XUẤT DỮ LIỆU", 170, C_Primary, C_White, C_PrimaryHover);
            btnExecute.Location = new Point(305, 553);
            btnExecute.Click += BtnExecute_Click;

            // Thêm controls vào form
            Controls.AddRange(new Control[] {
                lblTitle, chkSplit, txtDelimiter, lblHint,
                lblSort, cbSort, lblList, clbItems,
                btnCheckAll, btnUncheckAll, lblCount,
                grpExport, btnPick, txtDestination, btnExecute
            });

            RefreshList();
        }

        private void RefreshList()
        {
            // Lưu lại trạng thái các item đang bị bỏ tích
            var uncheckedItems = new HashSet<string>();
            foreach (var item in clbItems.Items)
            {
                if (clbItems.GetItemCheckState(clbItems.Items.IndexOf(item)) == CheckState.Unchecked)
                    uncheckedItems.Add(item.ToString());
            }

            // Xử lý dữ liệu thô
            List<string> processed = new List<string>();
            if (chkSplit.Checked)
            {
                char[] delims = txtDelimiter.Text.ToCharArray();
                foreach (var raw in rawItems)
                {
                    if (delims.Length > 0)
                        processed.AddRange(raw.Split(delims, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()));
                    else
                        processed.Add(raw.Trim());
                }
            }
            else
            {
                processed.AddRange(rawItems.Select(x => x.Trim()));
            }

            // Loại bỏ trùng lặp
            processed = processed.Where(x => !string.IsNullOrWhiteSpace(x)).Distinct().ToList();

            // Sắp xếp
            if (cbSort.SelectedIndex == 1) processed.Sort();
            else if (cbSort.SelectedIndex == 2)
            {
                processed.Sort();
                processed.Reverse();
            }

            // Đưa lên UI
            clbItems.BeginUpdate();
            clbItems.Items.Clear();
            foreach (var item in processed)
            {
                bool isChecked = !uncheckedItems.Contains(item);
                clbItems.Items.Add(item, isChecked);
            }
            clbItems.EndUpdate();

            UpdateCount();
        }

        private void SetAllChecked(bool check)
        {
            for (int i = 0; i < clbItems.Items.Count; i++)
            {
                clbItems.SetItemChecked(i, check);
            }
            UpdateCount();
        }

        private void UpdateCount()
        {
            int count = clbItems.CheckedItems.Count;
            lblCount.Text = $"{count} mục được chọn";
        }

        private void BtnPick_Click(object sender, EventArgs e)
        {
            try
            {
                // Ẩn form tạm thời để chọn ô
                this.Visible = false;
                System.Threading.Thread.Sleep(100);

                Excel.Range cell = app.InputBox(
                    "Chọn ô bắt đầu xuất dữ liệu",
                    "Vị trí xuất",
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    txtDestination.Text = cell.Address.Replace("$", "");
                }
            }
            catch
            {
                // Người dùng bấm Cancel
            }
            finally
            {
                this.Visible = true;
                this.Activate();
            }
        }

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            if (clbItems.CheckedItems.Count == 0)
            {
                MessageBox.Show("Vui lòng chọn ít nhất 1 mục để xuất.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrEmpty(txtDestination.Text) || txtDestination.Text == "(Chưa chọn)")
            {
                MessageBox.Show("Vui lòng chọn vị trí ô để xuất dữ liệu.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                Excel.Range startCell = app.Range[txtDestination.Text];
                bool isRow = rbRow.Checked;
                int count = clbItems.CheckedItems.Count;
                var output = new StringBuilder();

                // Tắt cập nhật màn hình để ghi nhanh hơn
                app.ScreenUpdating = false;

                foreach (var item in clbItems.CheckedItems)
                {
                    if (output.Length > 0)
                        output.Append(isRow ? "\t" : "\r\n");

                    output.Append(item.ToString()
                        .Replace("\t", " ")
                        .Replace("\r\n", " ")
                        .Replace("\n", " "));
                }

                IDataObject oldClipboard = null;
                try { oldClipboard = Clipboard.GetDataObject(); } catch { }

                try
                {
                    // PasteSpecial là một thao tác của Excel nên vẫn hoàn tác được bằng Ctrl+Z.
                    Clipboard.SetText(output.ToString());
                    Excel.Range destination = isRow
                        ? startCell.Resize[1, count]
                        : startCell.Resize[count, 1];
                    destination.PasteSpecial(Excel.XlPasteType.xlPasteValues);
                }
                finally
                {
                    if (oldClipboard != null)
                    {
                        try { Clipboard.SetDataObject(oldClipboard); } catch { }
                    }
                }

                app.ScreenUpdating = true;

                MessageBox.Show($"Đã xuất thành công {count} mục. Có thể nhấn Ctrl+Z để hoàn tác.", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }
            catch (Exception ex)
            {
                app.ScreenUpdating = true;
                MessageBox.Show("Lỗi khi xuất dữ liệu: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static Button MakeFlatButton(string text, int width, Color bg, Color fg, Color hover)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = 32,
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
}