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
                Excel.Range selection = app.Selection as Excel.Range;
                if (selection == null)
                {
                    MessageBox.Show("Vui lòng bôi đen vùng dữ liệu cần lọc trước khi bấm nút!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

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
                                {
                                    string text = values[r, c].ToString().Trim();
                                    if (!string.IsNullOrEmpty(text))
                                        rawItems.Add(text);
                                }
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
        private static readonly Color C_DangerBg = Color.FromArgb(254, 226, 226);
        private static readonly Color C_DangerFg = Color.FromArgb(185, 28, 28);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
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
        private Label statusLabel;
        private Timer statusTimer;
        private Button btnMoveUp, btnMoveDown;

        public UniqueTextForm(Excel.Application app, List<string> rawItems)
        {
            this.app = app;
            this.rawItems = rawItems;

            Text = "Lọc Dữ Liệu Duy Nhất";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(640, 680); // Tăng chiều rộng lên 640 để không gian thoáng hơn
            MinimumSize = new Size(600, 620);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.Font; // Hỗ trợ scale màn hình

            int marginLeft = 25; // Lề trái chung
            int contentWidth = 575; // Chiều rộng vùng nội dung (640 - 25 - 40)

            // ── 1. Header ──
            var lblTitle = new Label
            {
                Text = "Trích xuất dữ liệu không trùng lặp",
                Font = new Font("Segoe UI", 16F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(marginLeft, 15)
            };

            var lblSubTitle = new Label
            {
                Text = "Tự động loại bỏ các cụm từ trùng lặp (giống Remove Duplicate).",
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(marginLeft + 2, 50)
            };

            // ── 2. Group Tùy chọn ──
            var grpOptions = new GroupBox
            {
                Text = "Tùy chọn lọc",
                Location = new Point(marginLeft, 80),
                Size = new Size(contentWidth, 100),
                ForeColor = C_Text
            };

            chkSplit = new CheckBox
            {
                Text = "Tách chữ bằng dấu:",
                Checked = true,
                Location = new Point(15, 25),
                AutoSize = true,
                ForeColor = C_Text
            };

            txtDelimiter = new TextBox
            {
                Text = ",;",
                Location = new Point(160, 24),
                Width = 120 // Kéo dài vừa phải
            };

            var lblHint = new Label
            {
                Text = "(Để trống để lấy nguyên cụm)",
                ForeColor = Color.Gray,
                Font = new Font("Segoe UI", 8.5F, FontStyle.Italic),
                AutoSize = true,
                Location = new Point(290, 26)
            };

            var lblSort = new Label { Text = "Sắp xếp tự động:", Location = new Point(15, 60), AutoSize = true, ForeColor = C_Text };
            cbSort = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(160, 58),
                Width = 200
            };
            cbSort.Items.AddRange(new object[] { "Giữ nguyên thứ tự", "Sắp xếp A - Z", "Sắp xếp Z - A" });
            cbSort.SelectedIndex = 0;
            cbSort.SelectedIndexChanged += (s, e) => RefreshList();

            grpOptions.Controls.AddRange(new Control[] { chkSplit, txtDelimiter, lblHint, lblSort, cbSort });

            // ── 3. Group Danh sách ──
            var lblList = new Label
            {
                Text = "Danh sách dữ liệu (Bỏ tích để loại bỏ, dùng mũi tên để sắp xếp):",
                Location = new Point(marginLeft, 195),
                AutoSize = true,
                ForeColor = C_Text,
                Font = new Font("Segoe UI", 9.75F, FontStyle.Bold)
            };

            // ListBox thu hẹp lại để nhường chỗ cho 2 nút bên phải
            clbItems = new CheckedListBox
            {
                Location = new Point(marginLeft, 220),
                Size = new Size(440, 260),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom,
                CheckOnClick = true,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 11F),
                BackColor = C_White
            };
            clbItems.ItemCheck += (s, e) => UpdateCount();

            // NÚT LÊN / XUỐNG (Căn phải cho thẳng hàng)
            btnMoveUp = MakeFlatButton("Lên ▲", 110, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveUp.Location = new Point(490, 220);
            btnMoveUp.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveUp.Click += (s, e) => MoveItemUp();

            btnMoveDown = MakeFlatButton("Xuống ▼", 110, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnMoveDown.Location = new Point(490, 262);
            btnMoveDown.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnMoveDown.Click += (s, e) => MoveItemDown();

            // Hàng nút check (Căn đều khoảng cách)
            var btnCheckAll = MakeFlatButton("Chọn tất cả", 110, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnCheckAll.Location = new Point(marginLeft, 490);
            btnCheckAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnCheckAll.Click += (s, e) => SetAllChecked(true);

            var btnUncheckAll = MakeFlatButton("Bỏ chọn", 110, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnUncheckAll.Location = new Point(marginLeft + 120, 490);
            btnUncheckAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnUncheckAll.Click += (s, e) => SetAllChecked(false);

            lblCount = new Label
            {
                Text = "0 mục được chọn",
                Location = new Point(marginLeft + 250, 498),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                AutoSize = true,
                ForeColor = C_Primary,
                Font = new Font("Segoe UI", 10F, FontStyle.Bold)
            };

            // ── 4. Group Xuất ──
            var grpExport = new GroupBox
            {
                Text = "Xuất dữ liệu",
                Location = new Point(marginLeft, 530),
                Size = new Size(contentWidth, 90),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                ForeColor = C_Text
            };

            rbRow = new RadioButton { Text = "Theo Hàng (Ngang)", Location = new Point(15, 25), Checked = true, AutoSize = true };
            rbCol = new RadioButton { Text = "Theo Cột (Dọc)", Location = new Point(180, 25), AutoSize = true };

            var btnPick = MakeFlatButton("Chọn ô xuất...", 110, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnPick.Location = new Point(15, 50);
            btnPick.Click += BtnPick_Click;

            txtDestination = new TextBox
            {
                Location = new Point(135, 53),
                Width = 150,
                ReadOnly = true,
                Text = "(Chưa chọn)",
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                TextAlign = HorizontalAlignment.Center
            };

            var btnExecute = MakeFlatButton("XUẤT DỮ LIỆU", 270, C_Primary, C_White, C_PrimaryHover);
            btnExecute.Location = new Point(295, 50); // Kéo dài nút xuất cho cân xứng
            btnExecute.Click += BtnExecute_Click;

            grpExport.Controls.AddRange(new Control[] { rbRow, rbCol, btnPick, txtDestination, btnExecute });

            // ── 5. Status bar ──
            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 30,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(marginLeft, 0, marginLeft, 0),
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                Text = ""
            };
            statusTimer = new Timer { Interval = 4000 };
            statusTimer.Tick += (s, e) => { statusTimer.Stop(); statusLabel.Text = ""; };

            Controls.AddRange(new Control[] {
                lblTitle, lblSubTitle,
                grpOptions, lblList, clbItems, btnMoveUp, btnMoveDown,
                btnCheckAll, btnUncheckAll, lblCount,
                grpExport, statusLabel
            });

            RefreshList();
        }

        private void MoveItemUp()
        {
            if (clbItems.SelectedIndex > 0)
            {
                int index = clbItems.SelectedIndex;
                object item = clbItems.Items[index];
                bool isChecked = clbItems.GetItemChecked(index);

                clbItems.Items.RemoveAt(index);
                clbItems.Items.Insert(index - 1, item);
                clbItems.SetItemChecked(index - 1, isChecked);
                clbItems.SelectedIndex = index - 1;
            }
        }

        private void MoveItemDown()
        {
            if (clbItems.SelectedIndex >= 0 && clbItems.SelectedIndex < clbItems.Items.Count - 1)
            {
                int index = clbItems.SelectedIndex;
                object item = clbItems.Items[index];
                bool isChecked = clbItems.GetItemChecked(index);

                clbItems.Items.RemoveAt(index);
                clbItems.Items.Insert(index + 1, item);
                clbItems.SetItemChecked(index + 1, isChecked);
                clbItems.SelectedIndex = index + 1;
            }
        }

        private void RefreshList()
        {
            var uncheckedItems = new HashSet<string>();
            for (int i = 0; i < clbItems.Items.Count; i++)
            {
                if (clbItems.GetItemCheckState(i) == CheckState.Unchecked)
                    uncheckedItems.Add(clbItems.Items[i].ToString());
            }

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

            processed = processed.Where(x => !string.IsNullOrWhiteSpace(x)).Distinct().ToList();

            if (cbSort.SelectedIndex == 1) processed.Sort();
            else if (cbSort.SelectedIndex == 2)
            {
                processed.Sort();
                processed.Reverse();
            }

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
            int count = clbItems.CheckedItems.Count;
            lblCount.Text = $"{count} mục được chọn";
        }

        private void BtnPick_Click(object sender, EventArgs e)
        {
            try
            {
                this.TopMost = false;
                this.Hide();
                System.Threading.Thread.Sleep(150);

                Excel.Range cell = app.InputBox(
                    "Chọn ô bắt đầu xuất dữ liệu",
                    "Vị trí xuất",
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, 8) as Excel.Range;

                if (cell != null)
                {
                    txtDestination.Text = cell.Address.Replace("$", "");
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

        private void BtnExecute_Click(object sender, EventArgs e)
        {
            if (clbItems.CheckedItems.Count == 0)
            {
                SetStatus("Vui lòng chọn ít nhất 1 mục để xuất.", true);
                return;
            }

            if (string.IsNullOrEmpty(txtDestination.Text) || txtDestination.Text == "(Chưa chọn)")
            {
                SetStatus("Vui lòng chọn vị trí ô để xuất dữ liệu.", true);
                return;
            }

            bool oldScreenUpdating = app.ScreenUpdating;
            try
            {
                Excel.Range startCell = app.Range[txtDestination.Text];
                bool isRow = rbRow.Checked;
                int count = clbItems.CheckedItems.Count;
                var output = new StringBuilder();
                object[,] arr = isRow ? new object[1, count] : new object[count, 1];
                int idx = 0;

                app.ScreenUpdating = false;

                foreach (var item in clbItems.CheckedItems)
                {
                    string val = item.ToString().Replace("\t", " ").Replace("\r", " ").Replace("\n", " ");

                    if (output.Length > 0)
                        output.Append(isRow ? "\t" : "\r\n");
                    output.Append(val);

                    if (isRow) arr[0, idx] = val;
                    else arr[idx, 0] = val;

                    idx++;
                }

                Excel.Range destination = isRow ? startCell.Resize[1, count] : startCell.Resize[count, 1];

                IDataObject oldClipboard = null;
                try { oldClipboard = Clipboard.GetDataObject(); } catch { }

                try
                {
                    Clipboard.SetText(output.ToString());
                    System.Windows.Forms.Application.DoEvents();
                    destination.Select();
                    destination.PasteSpecial(Excel.XlPasteType.xlPasteValues);
                }
                catch
                {
                    destination.Value2 = arr;
                }
                finally
                {
                    if (oldClipboard != null)
                    {
                        try { Clipboard.SetDataObject(oldClipboard); } catch { }
                    }
                }

                SetStatus($"Đã xuất thành công {count} mục.", false);
                this.Close();
            }
            catch (Exception ex)
            {
                SetStatus("Lỗi khi xuất: " + ex.Message, true);
            }
            finally
            {
                app.ScreenUpdating = oldScreenUpdating;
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
}