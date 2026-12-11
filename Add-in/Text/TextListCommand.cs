using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.text
{
    public sealed class TextListCommand : ExcelCommandBase
    {
        private static TextListForm openForm;
        private readonly Excel.Application excelApplication;

        public TextListCommand(Excel.Application excelApplication)
        {
            this.excelApplication = excelApplication;
        }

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

                List<string> snippets = TextListStore.Load();
                openForm = new TextListForm(excelApplication, snippets);
                openForm.FormClosed += (s, e) => { openForm = null; };
                openForm.Show();
            }
            catch (Exception exception)
            {
                ShowError("mở hộp thoại văn bản nhanh", exception);
            }
        }

        public static void CloseIfOpen()
        {
            try
            {
                if (openForm != null && !openForm.IsDisposed) openForm.Close();
            }
            catch { }
            openForm = null;
        }
    }

    internal static class TextListStore
    {
        public static string FilePath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "ExcelTool2016");
                Directory.CreateDirectory(dir);
                return Path.Combine(dir, "text-list.txt");
            }
        }

        public static List<string> Load()
        {
            var items = new List<string>();
            try
            {
                if (File.Exists(FilePath))
                {
                    foreach (string line in File.ReadAllLines(FilePath))
                    {
                        string trimmed = line.Trim();
                        if (trimmed.Length > 0) items.Add(trimmed);
                    }
                }
            }
            catch { }

            if (items.Count == 0)
            {
                items.AddRange(DefaultSnippets);
                Save(items);
            }
            return items;
        }

        public static void Save(List<string> items)
        {
            try { File.WriteAllLines(FilePath, items.ToArray()); }
            catch { }
        }

        private static readonly string[] DefaultSnippets =
        {
            "✓", "★", "→", "Có", "Không", "N/A"
        };
    }

    /// <summary>
    /// Custom ListBox bật DoubleBuffering để chống nhấp nháy khi hover.
    /// </summary>
    internal class BufferedListBox : ListBox
    {
        public BufferedListBox()
        {
            // Chỉ cần DoubleBuffered là đủ để không bị chớp giật
            // Tuyệt đối KHÔNG dùng SetStyle(UserPaint) vì sẽ gây lỗi mất chữ
            this.DoubleBuffered = true;
        }
    }

    internal sealed class TextListForm : Form
    {
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_DangerBg = Color.FromArgb(254, 226, 226);
        private static readonly Color C_DangerBgHover = Color.FromArgb(254, 202, 202);
        private static readonly Color C_DangerFg = Color.FromArgb(185, 28, 28);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
        private static readonly Color C_Border = Color.FromArgb(209, 213, 219);
        private static readonly Color C_ListSelected = Color.FromArgb(37, 99, 235);
        private static readonly Color C_ListHover = Color.FromArgb(239, 246, 255);
        private static readonly Color C_White = Color.White;
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);

        private const int MaxCellsPerFill = 100000;

        private readonly Excel.Application excelApplication;
        private readonly List<string> snippets;
        private readonly BufferedListBox listBox;
        private readonly TextBox inputBox;
        private readonly Label emptyLabel;
        private readonly Label countLabel;
        private readonly Label statusLabel;
        private readonly Timer statusTimer;
        private CheckBox topMostCheck;
        private int hoverIndex = -1;

        public TextListForm(Excel.Application excelApplication, List<string> snippets)
        {
            this.excelApplication = excelApplication;
            this.snippets = snippets ?? new List<string>();

            Text = "Chèn văn bản nhanh";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(520, 640);
            MinimumSize = new Size(460, 560);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            KeyPreview = true;
            AutoScaleMode = AutoScaleMode.Dpi; // Hỗ trợ màn hình 125%, 150%

            TopMost = true;

            var titleLabel = new Label
            {
                Text = "Chèn văn bản nhanh",
                Font = new Font("Segoe UI", 15F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(20, 14)
            };

            var subtitleLabel = new Label
            {
                Text = "Chọn cụm từ → bấm Chèn (chèn vào toàn bộ vùng đang chọn).",
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(22, 50)
            };

            var hintLabel = new Label
            {
                Text = "Không chặn Excel — chọn được nhiều ô/vùng (Ctrl+click) rồi bấm Chèn một lần.",
                Font = new Font("Segoe UI", 8.5F, FontStyle.Italic),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(22, 70)
            };

            countLabel = new Label
            {
                Text = "0 mục",
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };

            topMostCheck = new CheckBox
            {
                Text = "Luôn nổi trên Excel",
                Checked = true,
                AutoSize = true,
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_Text,
                Cursor = Cursors.Hand,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            topMostCheck.CheckedChanged += (s, e) => TopMost = topMostCheck.Checked;

            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 100,
                BackColor = C_FormBg
            };
            headerPanel.Controls.Add(titleLabel);
            headerPanel.Controls.Add(subtitleLabel);
            headerPanel.Controls.Add(hintLabel);
            headerPanel.Controls.Add(countLabel);
            headerPanel.Controls.Add(topMostCheck);

            headerPanel.Resize += (s, e) =>
            {
                countLabel.Location = new Point(
                    headerPanel.Width - countLabel.Width - 20,
                    subtitleLabel.Top);
                topMostCheck.Location = new Point(
                    headerPanel.Width - topMostCheck.Width - 20,
                    22);
            };

            countLabel.Location = new Point(
                headerPanel.Width - countLabel.Width - 20,
                subtitleLabel.Top);
            topMostCheck.Location = new Point(
                headerPanel.Width - topMostCheck.Width - 20,
                22);

            // ── Khởi tạo Custom BufferedListBox ──
            listBox = new BufferedListBox
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 11F),
                BorderStyle = BorderStyle.None,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = 36, // Tăng nhẹ chiều cao để chữ hiển thị thoáng
                IntegralHeight = false,
                BackColor = C_White,
                SelectionMode = SelectionMode.One,
                Cursor = Cursors.Hand
                // Đã bỏ ScrollAlwaysVisible
            };
            listBox.DrawItem += ListBox_DrawItem;
            listBox.DoubleClick += (s, e) => InsertToCurrentSelection();
            listBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    InsertToCurrentSelection();
                }
            };

            listBox.MouseMove += (s, e) =>
            {
                int idx = listBox.IndexFromPoint(e.Location);
                if (idx == hoverIndex) return;

                if (hoverIndex >= 0 && hoverIndex < listBox.Items.Count)
                {
                    listBox.Invalidate(listBox.GetItemRectangle(hoverIndex));
                }
                if (idx >= 0)
                {
                    listBox.Invalidate(listBox.GetItemRectangle(idx));
                }

                hoverIndex = idx;
            };

            listBox.MouseLeave += (s, e) =>
            {
                if (hoverIndex != -1)
                {
                    int oldIndex = hoverIndex;
                    hoverIndex = -1;
                    if (oldIndex >= 0 && oldIndex < listBox.Items.Count)
                    {
                        listBox.Invalidate(listBox.GetItemRectangle(oldIndex));
                    }
                }
            };

            var listContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1),
                BackColor = C_Border,
                Margin = new Padding(20, 0, 20, 0)
            };
            listContainer.Controls.Add(listBox);

            emptyLabel = new Label
            {
                Dock = DockStyle.Fill,
                Text = "Chưa có cụm từ nào.\nHãy thêm cụm từ mới bên dưới.",
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = C_TextMuted,
                Font = new Font("Segoe UI", 10F, FontStyle.Italic),
                BackColor = C_White,
                Visible = false
            };
            listContainer.Controls.Add(emptyLabel);
            emptyLabel.BringToFront();

            statusLabel = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 26,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(22, 0, 22, 0),
                Font = new Font("Segoe UI", 9F),
                ForeColor = C_TextMuted,
                Text = ""
            };

            statusTimer = new Timer { Interval = 4000 };
            statusTimer.Tick += (s, e) =>
            {
                statusTimer.Stop();
                statusLabel.Text = "";
            };

            var inputSection = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 92,
                Padding = new Padding(20, 6, 20, 0),
                BackColor = C_FormBg
            };

            var inputLabel = new Label
            {
                Text = "Thêm cụm từ mới",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(22, 6)
            };

            inputBox = new TextBox
            {
                Font = new Font("Segoe UI", 11F),
                BorderStyle = BorderStyle.FixedSingle,
                Location = new Point(22, 30),
                Height = 32,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            inputBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    AddSnippet();
                }
            };

            var addButton = MakeFlatButton("Thêm", 90, C_Primary, C_White, C_PrimaryHover);
            addButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            addButton.Click += (s, e) => AddSnippet();

            inputSection.Controls.Add(inputLabel);
            inputSection.Controls.Add(inputBox);
            inputSection.Controls.Add(addButton);

            inputSection.Resize += (s, e) =>
            {
                addButton.Location = new Point(
                    inputSection.Width - addButton.Width - 20, 30);
                inputBox.Width = addButton.Left - inputBox.Left - 8;
            };

            var buttonPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 64,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(20, 12, 20, 12),
                WrapContents = false,
                BackColor = C_FormBg
            };

            var closeBtn = MakeFlatButton(
                "Đóng", 90, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            closeBtn.Click += (s, e) => Close();

            var insertBtn = MakeFlatButton(
                "Chèn", 100, C_Primary, C_White, C_PrimaryHover);
            insertBtn.Click += (s, e) => InsertToCurrentSelection();

            var deleteBtn = MakeFlatButton(
                "Xóa", 90, C_DangerBg, C_DangerFg, C_DangerBgHover);
            deleteBtn.Click += (s, e) => DeleteSnippet();

            buttonPanel.Controls.Add(closeBtn);
            buttonPanel.Controls.Add(insertBtn);
            buttonPanel.Controls.Add(deleteBtn);

            Controls.Add(listContainer);
            Controls.Add(statusLabel);
            Controls.Add(inputSection);
            Controls.Add(buttonPanel);
            Controls.Add(headerPanel);

            Shown += (s, e) =>
            {
                if (listBox.Items.Count > 0)
                {
                    listBox.SelectedIndex = 0;
                    listBox.Focus();
                }
                else
                {
                    inputBox.Focus();
                }
            };

            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape) Close();
                else if (e.KeyCode == Keys.Delete && listBox.Focused) DeleteSnippet();
            };

            RefreshList();
        }

        private void InsertToCurrentSelection()
        {
            if (listBox.SelectedItem == null)
            {
                SetStatus("Hãy chọn một cụm từ trước khi chèn.", isError: true);
                return;
            }
            if (excelApplication == null || !excelApplication.Visible)
            {
                Close();
                return;
            }

            Excel.Range selection = excelApplication.Selection as Excel.Range;
            if (selection == null)
            {
                SetStatus("Hãy chọn một ô trong Excel.", isError: true);
                return;
            }

            Excel.Worksheet sheet = selection.Worksheet as Excel.Worksheet;
            if (sheet != null && sheet.ProtectContents)
            {
                SetStatus("Worksheet đang được bảo vệ, không ghi được.", isError: true);
                return;
            }

            int totalCells = selection.Cells.Count;
            if (totalCells > MaxCellsPerFill)
            {
                SetStatus(
                    "Vùng chọn quá lớn (" + totalCells + " ô). Hãy chọn ≤ " +
                    MaxCellsPerFill.ToString("N0") + " ô.",
                    isError: true);
                return;
            }

            string chosen = listBox.SelectedItem.ToString();
            int areas = selection.Areas.Count;
            string address = selection.Address.Replace("$", "");
            int filled = 0;

            try
            {
                foreach (Excel.Range area in selection.Areas)
                {
                    area.Value2 = chosen;
                    filled += area.Cells.Count;
                }
            }
            catch (Exception ex)
            {
                SetStatus("Không ghi được: " + ex.Message, isError: true);
                return;
            }

            string desc;
            if (filled == 1)
                desc = "ô " + address;
            else if (areas == 1)
                desc = filled + " ô (" + address + ")";
            else
                desc = areas + " vùng (" + filled + " ô)";

            SetStatus("Đã chèn \"" + chosen + "\" vào " + desc + ".", isError: false);
        }

        private void SetStatus(string text, bool isError)
        {
            statusLabel.Text = text;
            statusLabel.ForeColor = isError ? C_DangerFg : C_Primary;
            statusTimer.Stop();
            statusTimer.Start();
        }

        private static Button MakeFlatButton(
            string text, int width, Color bg, Color fg, Color hoverBg)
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
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.MouseEnter += (s, e) => btn.BackColor = hoverBg;
            btn.MouseLeave += (s, e) => btn.BackColor = bg;
            return btn;
        }

        private void ListBox_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;

            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

            bool isSelected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            bool isHover = (e.Index == hoverIndex) && !isSelected;

            Color back = isSelected ? C_ListSelected
                       : isHover ? C_ListHover
                                    : C_White;
            Color fore = isSelected ? C_White : C_Text;

            // 1. Tô màu nền
            using (var brush = new SolidBrush(back))
                e.Graphics.FillRectangle(brush, e.Bounds);

            // 2. Vẽ chữ
            string text = listBox.Items[e.Index].ToString();
            var textRect = new Rectangle(
                e.Bounds.X + 14, e.Bounds.Y,
                e.Bounds.Width - 28, e.Bounds.Height);

            // Sửa lỗi mất chữ: Dùng listBox.Font thay vì e.Font
            using (var brush = new SolidBrush(fore))
            using (var sf = new StringFormat
            {
                LineAlignment = StringAlignment.Center,
                Trimming = StringTrimming.EllipsisCharacter,
                FormatFlags = StringFormatFlags.NoWrap
            })
            {
                e.Graphics.DrawString(text, listBox.Font, brush, textRect, sf);
            }
        }

        private void RefreshList()
        {
            listBox.BeginUpdate();
            listBox.Items.Clear();
            foreach (string s in snippets) listBox.Items.Add(s);
            listBox.EndUpdate();

            hoverIndex = -1;
            bool isEmpty = snippets.Count == 0;
            emptyLabel.Visible = isEmpty;
            listBox.Visible = !isEmpty;
            countLabel.Text = snippets.Count + " mục";
        }

        private void AddSnippet()
        {
            string text = (inputBox.Text ?? string.Empty).Trim();
            if (text.Length == 0) return;

            if (snippets.Contains(text))
            {
                SetStatus("Cụm từ này đã có trong danh sách.", isError: true);
                return;
            }

            snippets.Add(text);
            TextListStore.Save(snippets);
            RefreshList();

            // Sửa lỗi khoảng trắng: Bỏ listBox.TopIndex
            if (listBox.Items.Count > 0)
            {
                listBox.SelectedIndex = listBox.Items.Count - 1;
            }

            inputBox.Clear();
            listBox.Focus();
            SetStatus("Đã thêm \"" + text + "\" vào danh sách.", isError: false);
        }

        private void DeleteSnippet()
        {
            if (listBox.SelectedItem == null) return;

            string text = listBox.SelectedItem.ToString();
            if (MessageBox.Show(
                    this,
                    "Xóa cụm từ \"" + text + "\"?",
                    Text,
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }

            snippets.Remove(text);
            TextListStore.Save(snippets);
            RefreshList();
            SetStatus("Đã xóa \"" + text + "\".", isError: false);
        }
    }
}