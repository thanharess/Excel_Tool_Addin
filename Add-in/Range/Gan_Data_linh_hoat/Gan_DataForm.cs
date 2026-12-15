using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using System.Globalization;

namespace ExcelTool2016.range
{
    internal sealed class Gan_DataForm : Form
    {
        // ── Palette ──
        private static readonly Color C_Primary = Color.FromArgb(37, 99, 235);
        private static readonly Color C_PrimaryHover = Color.FromArgb(29, 78, 216);
        private static readonly Color C_Teal = Color.FromArgb(15, 118, 110);
        private static readonly Color C_TealHover = Color.FromArgb(17, 94, 89);
        private static readonly Color C_Danger = Color.FromArgb(220, 38, 38);
        private static readonly Color C_DangerHover = Color.FromArgb(185, 28, 28);
        private static readonly Color C_HeaderBg = Color.FromArgb(30, 58, 138);
        private static readonly Color C_SecondaryBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_SecondaryBgHv = Color.FromArgb(229, 231, 235);
        private static readonly Color C_SecondaryFg = Color.FromArgb(55, 65, 81);
        private static readonly Color C_Text = Color.FromArgb(31, 41, 55);
        private static readonly Color C_TextMuted = Color.FromArgb(107, 114, 128);
        private static readonly Color C_FormBg = Color.FromArgb(249, 250, 251);
        private static readonly Color C_White = Color.White;
        private static readonly Color C_ResultBg = Color.FromArgb(239, 246, 255);
        private static readonly Color C_ModifiedBg = Color.FromArgb(220, 252, 231);
        private static readonly Color C_UnmodifiedBg = Color.FromArgb(243, 244, 246);
        private static readonly Color C_CurrentRowHighlight = Color.FromArgb(224, 242, 254); // Xanh da trời rất nhẹ, dễ dò hàng

        private readonly Excel.Application app;
        private readonly List<Gan_Data> items;
        private bool isUpdating = false;

        // UI Controls
        private DataGridView dgvData;
        private Label lblStatus;
        // Trong phần khai báo UI Controls của Gan_DataForm:
        private Button btnGoToScannedRange;
        private Button btnRescan;
        private Button btnClose;
        private string lastScannedRangeAddress; // Lưu địa chỉ vùng đã chọn/quét (vd: 'Sheet1'!$B$3:$M$28)
        public Gan_DataForm(Excel.Application app, List<Gan_Data> items)
        {
            this.app = app;
            this.items = items;

            Text = "Gán Giá Trị / Công Thức";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(1060, 620);
            Font = new Font("Segoe UI", 9.75F);
            BackColor = C_FormBg;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.Font;

            int margin = 20;
            int contentWidth = 1020;

            // ── Header ──
            var lblTitle = new Label
            {
                Text = "GÁN DỮ LIỆU NHANH",
                Font = new Font("Segoe UI", 14F, FontStyle.Bold),
                ForeColor = C_Text,
                AutoSize = true,
                Location = new Point(margin, 15)
            };

            var lblHint = new Label
            {
                Text = "Hướng dẫn: Quét giá trị bắt đầu từ STT hoặc tên (tính từ cột đầu tiên đến cột cần gán giá trị không được dán Tên bảng).\n" +
            "Dòng nào Sửa sẽ cập nhật vào 'Giá trị sẽ gán' và 'Kết quả hiển thị'.",
                Font = new Font("Segoe UI", 8.5F, FontStyle.Italic),
                ForeColor = C_TextMuted,
                AutoSize = true,
                Location = new Point(margin, 45)
            };

            // ── DataGridView ──
            dgvData = new DataGridView
            {
                Location = new Point(margin, 86),
                Size = new Size(contentWidth, 419),
                // ... giữ nguyên các thuộc tính khác
           
            Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                MultiSelect = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = C_White,
                BorderStyle = BorderStyle.FixedSingle,
                RowHeadersVisible = false,
                EditMode = DataGridViewEditMode.EditOnEnter
            };

            dgvData.EnableHeadersVisualStyles = false;
            dgvData.ColumnHeadersDefaultCellStyle.BackColor = C_HeaderBg;
            dgvData.ColumnHeadersDefaultCellStyle.ForeColor = C_White;
            dgvData.ColumnHeadersDefaultCellStyle.SelectionBackColor = C_HeaderBg;
            dgvData.ColumnHeadersDefaultCellStyle.SelectionForeColor = C_White;
            dgvData.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9.75F, FontStyle.Bold);
            dgvData.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            dgvData.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing;
            dgvData.ColumnHeadersHeight = 45;

            dgvData.CellContentClick += DgvData_CellContentClick;
            dgvData.CurrentCellDirtyStateChanged += DgvData_CurrentCellDirtyStateChanged;
            dgvData.CellValueChanged += DgvData_CellValueChanged;
            dgvData.SelectionChanged += DgvData_SelectionChanged;

            // Các cột giãn linh hoạt
            dgvData.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colName",
                HeaderText = "Tên",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 17

            });

            dgvData.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colInner",
                HeaderText = "Tên",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 14
            });

            dgvData.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colSource",
                HeaderText = "Giá trị gốc cần thay thế (Ô ngoài cùng)",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 15
            });

            // Cột cố định chiều ngang: Lấy GT
            dgvData.Columns.Add(new DataGridViewButtonColumn
            {
                Name = "colPick",
                HeaderText = "Lấy dữ liệu",
                Text = "Pick",
                UseColumnTextForButtonValue = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                Width = 68,
                Resizable = DataGridViewTriState.False
            });

            dgvData.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colAssign",
                HeaderText = "Giá trị sẽ thay thế (Giá trị, công thức - Sửa được)",
                ReadOnly = false,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 22
            });

            // Cột cố định chiều ngang (thu gọn): Gán vị trí (CT)
            dgvData.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "colUseFormula",
                HeaderText = "Gán bằng vị trí",
                ReadOnly = false,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                Width = 50,
                Resizable = DataGridViewTriState.False,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    Alignment = DataGridViewContentAlignment.MiddleCenter
                }
            });

            dgvData.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colResult",
                HeaderText = "Kết quả hiển thị",
                ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = 22
            });

            // Cột khóa chiều rộng: Nhảy đến vị trí đích trong công thức
            dgvData.Columns.Add(new DataGridViewButtonColumn
            {
                Name = "colJump",
                HeaderText = "Vị trí",
                Text = "Đi tới",
                UseColumnTextForButtonValue = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                MinimumWidth = 64,
                Width = 64,
                Resizable = DataGridViewTriState.False
            });

            foreach (var item in items)
            {
                string initialResult = FormatDisplayValue(item.SourceValue);
                int rowIdx = dgvData.Rows.Add(
                    item.Name,
                    FormatDisplayValue(item.InnerValue),
                    FormatDisplayValue(item.SourceValue),
                    "Pick",
                    item.AssignContent,
                    item.UseFormula,
                    initialResult
                );
                ApplyRowVisual(dgvData.Rows[rowIdx], false);
            }
            // ── ĐẶT ĐOẠN NÀY NGAY SAU VÒNG LẶP foreach TRÊN ──
            dgvData.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells);

            foreach (string colName in new[] { "colName", "colInner" })
            {
                var col = dgvData.Columns[colName];
                if (col != null)
                {
                    int fittedWidth = col.Width + 12;
                    col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                    col.MinimumWidth = 45;
                    col.Width = Math.Min(fittedWidth, 240);
                }
            }
            // ── Nút bấm ──
            var btnAssignSelected = MakeFlatButton("GÁN Ô ĐANG CHỌN", 195, C_Teal, C_White, C_TealHover);
            btnAssignSelected.Location = new Point(margin, 525);
            btnAssignSelected.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnAssignSelected.Click += BtnAssignSelected_Click;

            var btnAssignAll = MakeFlatButton("GÁN TẤT CẢ (CẤC Ô ĐÃ CHỌN/SỬA)", 250, C_Primary, C_White, C_PrimaryHover);
            btnAssignAll.Location = new Point(margin + 205, 525);
            btnAssignAll.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnAssignAll.Click += BtnAssignAll_Click;

            // Nút đi tới vùng dữ liệu đã chọn trước đó — áp sát bên trái nút QUÉT CHỌN LẠI
            btnGoToScannedRange = MakeFlatButton("VỀ VÙNG ĐÃ CHỌN", 145, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnGoToScannedRange.Location = new Point(624, 525); // 775 - 145 - 6 = 624, áp sát btnRescan (775)
            btnGoToScannedRange.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnGoToScannedRange.Click += BtnGoToScannedRange_Click;

            btnRescan = MakeFlatButton("QUÉT CHỌN LẠI", 155, C_SecondaryBg, C_SecondaryFg, C_SecondaryBgHv);
            btnRescan.Location = new Point(775, 525);
            btnRescan.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnRescan.Click += BtnRescan_Click;

            btnClose = MakeFlatButton("ĐÓNG", 100, C_Danger, C_White, C_DangerHover);
            btnClose.Location = new Point(940, 525);
            btnClose.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnClose.Click += (s, e) => this.Close();

            // ── Status bar ──
            lblStatus = new Label
            {
                Location = new Point(margin, 570),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left,
                AutoSize = true,
                ForeColor = C_TextMuted,
                Font = new Font("Segoe UI", 8.5F),
                Text = "Chưa có dòng nào được Sửa."
            };

            Controls.AddRange(new Control[]
                        {
                lblTitle, lblHint, dgvData, btnAssignSelected, btnAssignAll, btnGoToScannedRange, btnRescan, btnClose, lblStatus
                        });
        }

        private int lastHighlightedRowIndex = -1;

        private void DgvData_SelectionChanged(object sender, EventArgs e)
        {
            int currentRowIdx = dgvData.CurrentCell != null
                ? dgvData.CurrentCell.RowIndex
                : (dgvData.CurrentRow != null ? dgvData.CurrentRow.Index : -1);

            if (currentRowIdx == lastHighlightedRowIndex) return;

            int prevRowIdx = lastHighlightedRowIndex;
            lastHighlightedRowIndex = currentRowIdx;

            if (prevRowIdx >= 0 && prevRowIdx < dgvData.Rows.Count)
            {
                ApplyRowVisual(dgvData.Rows[prevRowIdx], items[prevRowIdx].IsModified);
            }

            if (currentRowIdx >= 0 && currentRowIdx < dgvData.Rows.Count)
            {
                ApplyRowVisual(dgvData.Rows[currentRowIdx], items[currentRowIdx].IsModified);
            }
        }

        private void ApplyRowVisual(DataGridViewRow row, bool isModified)
        {
            bool isCurrentRow = dgvData.CurrentCell != null && row.Index == dgvData.CurrentCell.RowIndex;

            // Màu nền chung cho các ô trong hàng: ưu tiên highlight hàng đang đứng để dễ dò ngang
            Color rowBg = isCurrentRow
                ? C_CurrentRowHighlight
                : (isModified ? C_ModifiedBg : C_UnmodifiedBg);

            row.DefaultCellStyle.BackColor = rowBg;

            foreach (DataGridViewCell cell in row.Cells)
            {
                // Giữ nguyên nút Pick và Đi tới để không bị đổi màu nền nút theo hàng
                if (cell.OwningColumn != null &&
                    (cell.OwningColumn.Name == "colPick" || cell.OwningColumn.Name == "colJump"))
                    continue;

                cell.Style.BackColor = rowBg;
            }

            // Giữ điểm nhấn chữ cho cột giá trị gốc / kết quả khi dòng đã được sửa
            if (row.Cells["colSource"] != null)
            {
                row.Cells["colSource"].Style.ForeColor = isModified ? Color.FromArgb(21, 128, 61) : C_Text;
                row.Cells["colSource"].Style.Font = new Font("Segoe UI", 9.75F, isModified ? FontStyle.Bold : FontStyle.Regular);
            }

            if (row.Cells["colResult"] != null)
            {
                row.Cells["colResult"].Style.ForeColor = isModified ? C_Primary : C_TextMuted;
                row.Cells["colResult"].Style.Font = new Font("Segoe UI", 9.75F, isModified ? FontStyle.Bold : FontStyle.Regular);
            }

        }
        private string EvaluateExcelResult(string content, Gan_Data item)
        {
            if (string.IsNullOrWhiteSpace(content)) return "";
            string trimmed = content.Trim();

            if (!trimmed.StartsWith("="))
            {
                return content;
            }

            if (!string.IsNullOrEmpty(item.LastPickedAddress) &&
                trimmed.Equals(item.LastPickedAddress, StringComparison.OrdinalIgnoreCase))
            {
                return Gan_Data_linh_HoatCommand.ConvertExcelError(item.LastPickedValue)?.ToString() ?? "";
            }

            if (!string.IsNullOrEmpty(item.SourceFormula) &&
                trimmed.Equals(item.SourceFormula, StringComparison.OrdinalIgnoreCase))
            {
                return Gan_Data_linh_HoatCommand.ConvertExcelError(item.SourceValue)?.ToString() ?? "";
            }

            try
            {
                Excel.Worksheet activeWs = app.ActiveSheet as Excel.Worksheet;
                object eval = activeWs != null ? activeWs.Evaluate(trimmed) : app.Evaluate(trimmed);

                if (eval is Excel.Range rng)
                {
                    try
                    {
                        eval = rng.Value2;
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(rng);
                    }
                }
                else if (eval != null && Marshal.IsComObject(eval))
                {
                    Marshal.ReleaseComObject(eval);
                    return "#VALUE!";
                }

                object converted = Gan_Data_linh_HoatCommand.ConvertExcelError(eval);
                return converted?.ToString() ?? "";
            }
            catch
            {
                return "#VALUE!";
            }
        }

        private void UpdateRowContent(int rowIndex, bool markModified, bool forceFromCheckbox = false)
        {
            if (rowIndex < 0 || rowIndex >= dgvData.Rows.Count) return;

            isUpdating = true;
            try
            {
                var item = items[rowIndex];
                bool useFormula = Convert.ToBoolean(dgvData.Rows[rowIndex].Cells["colUseFormula"].Value ?? false);
                item.UseFormula = useFormula;

                if (markModified)
                {
                    item.IsModified = true;
                }

                string origFormatted = FormatDisplayValue(item.SourceValue);
                dgvData.Rows[rowIndex].Cells["colInner"].Value = FormatDisplayValue(item.InnerValue);
                // Luôn giữ nguyên giá trị gốc ban đầu để đối chiếu
                dgvData.Rows[rowIndex].Cells["colSource"].Value = origFormatted;

                if (!item.IsModified)
                {
                    object defaultAssign = !string.IsNullOrEmpty(item.SourceFormula)
                        ? (object)item.SourceFormula
                        : (!string.IsNullOrEmpty(item.InnerFormula) ? (object)item.InnerFormula : item.SourceValue);

                    dgvData.Rows[rowIndex].Cells["colAssign"].Value = defaultAssign;
                    dgvData.Rows[rowIndex].Cells["colResult"].Value = origFormatted;
                    ApplyRowVisual(dgvData.Rows[rowIndex], false);
                    return;
                }

                if (forceFromCheckbox)
                {
                    if (useFormula)
                    {
                        string addr = !string.IsNullOrEmpty(item.LastPickedAddress)
                            ? item.LastPickedAddress
                            : (!string.IsNullOrEmpty(item.SourceFormula) ? item.SourceFormula : item.SourceAddress);
                        item.AssignContent = addr;
                    }
                    else
                    {
                        item.AssignContent = !string.IsNullOrEmpty(item.LastPickedAddress)
                            ? (object)item.LastPickedValue
                            : item.SourceValue;
                    }
                    dgvData.Rows[rowIndex].Cells["colAssign"].Value = item.AssignContent;
                }
                else
                {
                    item.AssignContent = dgvData.Rows[rowIndex].Cells["colAssign"].Value;
                }

                string contentStr = item.AssignContent?.ToString() ?? "";
                string rawResult = EvaluateExcelResult(contentStr, item);
                string resultStr = FormatEvaluatedOutput(rawResult);

                // Chỉ cập nhật cột Kết quả hiển thị, giữ nguyên giá trị gốc ban đầu ở colSource
                dgvData.Rows[rowIndex].Cells["colResult"].Value = resultStr;
                ApplyRowVisual(dgvData.Rows[rowIndex], true);
            }
            finally
            {
                isUpdating = false;
                UpdateStatusSummary();
            }
        }

        private void UpdateStatusSummary()
        {
            int modifiedCount = items.Count(x => x.IsModified);
            lblStatus.Text = modifiedCount > 0
                ? $"Đã chọn sửa {modifiedCount}/{items.Count} dòng. Dòng chưa sửa sẽ giữ nguyên và được bỏ qua."
                : "Chưa có dòng nào được sửa. Hãy bấm 'Pick' hoặc sửa tay trước khi gán.";
            lblStatus.ForeColor = modifiedCount > 0 ? C_Primary : C_TextMuted;
        }

        private void DgvData_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (dgvData.IsCurrentCellDirty && dgvData.CurrentCell is DataGridViewCheckBoxCell)
            {
                dgvData.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        private void DgvData_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (isUpdating || e.RowIndex < 0) return;

            string colName = dgvData.Columns[e.ColumnIndex].Name;
            if (colName == "colUseFormula")
            {
                items[e.RowIndex].ManualEdit = false;
                UpdateRowContent(e.RowIndex, true, forceFromCheckbox: true);
            }
            else if (colName == "colAssign")
            {
                items[e.RowIndex].ManualEdit = true;
                UpdateRowContent(e.RowIndex, true, forceFromCheckbox: false);
            }
        }

        private void DgvData_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            if (e.ColumnIndex == dgvData.Columns["colPick"].Index)
            {
                PickValueFromExcel(e.RowIndex);
            }
            else if (e.ColumnIndex == dgvData.Columns["colJump"].Index)
            {
                JumpToRowLocation(e.RowIndex);
            }
        }

        private void PickValueFromExcel(int rowIndex)
        {
            try
            {
                this.TopMost = false;
                this.Hide();
                Thread.Sleep(150);

                Excel.Range activeCell = app.ActiveCell;
                if (activeCell != null)
                {
                    object val = Gan_Data_linh_HoatCommand.ConvertExcelError(activeCell.Value2);
                    string wsName = activeCell.Worksheet.Name.Replace("'", "''");
                    string addr = "='" + wsName + "'!" + activeCell.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];

                    items[rowIndex].LastPickedValue = val;
                    items[rowIndex].LastPickedAddress = addr;
                    items[rowIndex].ManualEdit = false;

                    UpdateRowContent(rowIndex, true, forceFromCheckbox: true);

                    lblStatus.Text = $"Đã Pick ô {activeCell.Address.Replace("$", "")} cho dòng {rowIndex + 1}.";
                    lblStatus.ForeColor = C_Primary;
                }
            }
            catch { }
            finally
            {
                this.Show();
                this.TopMost = true;
                this.Activate();
            }
        }

        private void BtnAssignSelected_Click(object sender, EventArgs e)
        {
            if (dgvData.CurrentRow == null)
            {
                lblStatus.Text = "Vui lòng chọn một dòng trên bảng!";
                lblStatus.ForeColor = Color.Red;
                return;
            }

            int rowIndex = dgvData.CurrentRow.Index;
            if (!items[rowIndex].IsModified)
            {
                lblStatus.Text = "Dòng này chưa được sửa. Không được phép gán!";
                lblStatus.ForeColor = Color.Red;
                return;
            }

            var item = items[rowIndex];
            object assignContent = dgvData.Rows[rowIndex].Cells["colAssign"].Value;
            string resultStr = dgvData.Rows[rowIndex].Cells["colResult"].Value?.ToString() ?? "";

            WriteToSourceCell(item, assignContent);

            string strAssign = assignContent?.ToString() ?? "";
            item.SourceValue = resultStr;
            item.SourceFormula = strAssign.TrimStart().StartsWith("=") ? strAssign : null;
            item.IsModified = false;
            item.LastPickedAddress = null;
            item.ManualEdit = false;

            ApplyRowVisual(dgvData.Rows[rowIndex], false);

            lblStatus.Text = $"Đã gán dòng {rowIndex + 1} ({item.Name}) -> Kết quả: {resultStr}";
            lblStatus.ForeColor = C_Primary;
        }

        private void BtnAssignAll_Click(object sender, EventArgs e)
        {
            var modifiedIndices = new List<int>();
            for (int i = 0; i < items.Count; i++)
            {
                if (items[i].IsModified)
                {
                    modifiedIndices.Add(i);
                }
            }

            if (modifiedIndices.Count == 0)
            {
                lblStatus.Text = "Không có dòng nào được Sửa. Hãy sửa ít nhất 1 dòng trước khi gán!";
                lblStatus.ForeColor = Color.Red;
                return;
            }

            int assignedCount = 0;
            bool oldScreenUpdating = app.ScreenUpdating;

            try
            {
                app.ScreenUpdating = false;

                foreach (int rowIdx in modifiedIndices)
                {
                    var item = items[rowIdx];
                    object assignContent = dgvData.Rows[rowIdx].Cells["colAssign"].Value;
                    string resultStr = dgvData.Rows[rowIdx].Cells["colResult"].Value?.ToString() ?? "";

                    WriteToSourceCell(item, assignContent);

                    string strAssign = assignContent?.ToString() ?? "";
                    item.SourceValue = resultStr;
                    item.SourceFormula = strAssign.TrimStart().StartsWith("=") ? strAssign : null;
                    item.IsModified = false;
                    item.LastPickedAddress = null;
                    item.ManualEdit = false;

                    ApplyRowVisual(dgvData.Rows[rowIdx], false);
                    assignedCount++;
                }

                lblStatus.Text = $"Đã gán thành công {assignedCount} dòng đã Sửa (giữ nguyên {items.Count - assignedCount} dòng chưa sửa).";
                lblStatus.ForeColor = C_Primary;
            }
            catch (Exception ex)
            {
                lblStatus.Text = "Lỗi khi gán: " + ex.Message;
                lblStatus.ForeColor = Color.Red;
            }
            finally
            {
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        private void WriteToSourceCell(Gan_Data item, object assignContent)
        {
            if (string.IsNullOrEmpty(item.SourceAddress)) return;

            bool oldScreenUpdating = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;
                Excel.Range targetCell = app.Range[item.SourceAddress];
                string strVal = assignContent?.ToString() ?? "";

                if (strVal.TrimStart().StartsWith("="))
                {
                    targetCell.Formula = strVal;
                }
                else
                {
                    targetCell.Value2 = assignContent;
                }
            }
            finally
            {
                app.ScreenUpdating = oldScreenUpdating;
            }
        }
        private string FormatDisplayValue(object val)
        {
            object converted = Gan_Data_linh_HoatCommand.ConvertExcelError(val);
            if (converted == null) return "";

            // Dùng chuẩn Việt Nam (ví dụ: 109.155,878 hoặc 145.313,246)
            // Nếu muốn theo chuẩn Windows/Excel hiện tại của máy, đổi CultureInfo.GetCultureInfo("vi-VN") thành CultureInfo.CurrentCulture
            var culture = CultureInfo.GetCultureInfo("vi-VN");

            if (converted is double d)
            {
                if (double.IsNaN(d) || double.IsInfinity(d)) return "#NUM!";
                double rounded = Math.Round(d, 6);

                // Nếu là số nguyên (không có phần lẻ thập phân)
                if (Math.Abs(rounded % 1) < 1e-9)
                    return rounded.ToString("#,##0", culture);

                // Nếu có phần lẻ thập phân: có dấu phân cách nghìn + tối đa 6 số lẻ, bỏ số 0 thừa cuối
                return rounded.ToString("#,##0.######", culture);
            }

            if (converted is float f)
            {
                double rounded = Math.Round((double)f, 6);
                if (Math.Abs(rounded % 1) < 1e-9)
                    return rounded.ToString("#,##0", culture);

                return rounded.ToString("#,##0.######", culture);
            }

            if (converted is decimal dec)
            {
                decimal rounded = Math.Round(dec, 6);
                if (rounded % 1 == 0)
                    return rounded.ToString("#,##0", culture);

                return rounded.ToString("#,##0.######", culture);
            }

            return converted.ToString();
        }
        private string FormatEvaluatedOutput(string rawResult)
        {
            if (string.IsNullOrWhiteSpace(rawResult)) return "";

            string trimmed = rawResult.Trim();
            if (trimmed.StartsWith("#")) return trimmed; // Giữ nguyên lỗi Excel như #VALUE!, #REF!, #NUM!

            // Thử parse số theo cả CurrentCulture, vi-VN và invariant để không hụt khi chuỗi dùng '.' hoặc ','
            if (double.TryParse(trimmed, NumberStyles.Any, CultureInfo.CurrentCulture, out double dVal) ||
                double.TryParse(trimmed, NumberStyles.Any, CultureInfo.GetCultureInfo("vi-VN"), out dVal) ||
                double.TryParse(trimmed, NumberStyles.Any, CultureInfo.InvariantCulture, out dVal))
            {
                return FormatDisplayValue(dVal);
            }

            return rawResult;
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
        private void BtnRescan_Click(object sender, EventArgs e)
        {
            try
            {
                this.TopMost = false;
                this.Hide();
                Thread.Sleep(150);

                Excel.Range selection = app.Selection as Excel.Range;
                if (selection == null || selection.Columns.Count < 2)
                {
                    MessageBox.Show(
                        "Vui lòng bôi đen vùng dữ liệu (ít nhất 2 cột) trên Excel trước khi quét lại!",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                CaptureScannedRangeAddress(selection);

                var newItems = ScanSelectionToItems(selection);
                if (newItems.Count == 0)
                {
                    MessageBox.Show(
                        "Không tìm thấy dữ liệu hợp lệ trong vùng vừa chọn.",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }

                items.Clear();
                items.AddRange(newItems);
                ReloadGridData();

                lblStatus.Text = $"Đã quét lại thành công {items.Count} dòng từ vùng chọn mới.";
                lblStatus.ForeColor = C_Primary;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi quét lại dữ liệu: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                this.Show();
                this.TopMost = true;
                this.Activate();
            }
        }

        private List<Gan_Data> ScanSelectionToItems(Excel.Range selection)
        {
            var result = new List<Gan_Data>();
            object[,] values = selection.Value2 as object[,];
            if (values == null) return result;

            int rows = values.GetLength(0);
            int cols = values.GetLength(1);
            int outerCol = cols;
            int innerCol = cols >= 2 ? 2 : 1;

            for (int r = 1; r <= rows; r++)
            {
                string name = Gan_Data_linh_HoatCommand.ConvertExcelError(values[r, 1])?.ToString();
                if (string.IsNullOrWhiteSpace(name)) continue;

                Excel.Range outerCell = null;
                Excel.Range innerCell = null;

                try
                {
                    object outerVal = Gan_Data_linh_HoatCommand.ConvertExcelError(values[r, outerCol]);
                    outerCell = (Excel.Range)selection.Cells[r, outerCol];
                    string outerWs = outerCell.Worksheet.Name.Replace("'", "''");
                    string outerAddr = "='" + outerWs + "'!" + outerCell.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];
                    string outerRawFormula = outerCell.Formula?.ToString() ?? "";
                    bool outerHasFormula = outerRawFormula.StartsWith("=");

                    object innerVal = Gan_Data_linh_HoatCommand.ConvertExcelError(values[r, innerCol]);
                    innerCell = (Excel.Range)selection.Cells[r, innerCol];
                    string innerWs = innerCell.Worksheet.Name.Replace("'", "''");
                    string innerAddr = "='" + innerWs + "'!" + innerCell.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];
                    string innerRawFormula = innerCell.Formula?.ToString() ?? "";
                    bool innerHasFormula = innerRawFormula.StartsWith("=");

                    object initialAssign = outerHasFormula
                        ? (object)outerRawFormula
                        : (innerHasFormula ? (object)innerRawFormula : outerVal);

                    result.Add(new Gan_Data
                    {
                        Name = name.Trim(),
                        SourceValue = outerVal,
                        SourceFormula = outerHasFormula ? outerRawFormula : null,
                        SourceAddress = outerAddr,
                        InnerValue = innerVal,
                        InnerFormula = innerHasFormula ? innerRawFormula : null,
                        InnerAddress = innerAddr,
                        AssignContent = initialAssign,
                        UseFormula = true,
                        IsModified = false
                    });
                }
                finally
                {
                    if (innerCell != null) Marshal.ReleaseComObject(innerCell);
                    if (outerCell != null) Marshal.ReleaseComObject(outerCell);
                }
            }

            return result;
        }

        private void ReloadGridData()
        {
            isUpdating = true;
            try
            {
                dgvData.Rows.Clear();
                lastHighlightedRowIndex = -1;

                foreach (var item in items)
                {
                    string initialResult = FormatDisplayValue(item.SourceValue);
                    int rowIdx = dgvData.Rows.Add(
                        item.Name,
                        FormatDisplayValue(item.InnerValue),
                        FormatDisplayValue(item.SourceValue),
                        "Pick",
                        item.AssignContent,
                        item.UseFormula,
                        initialResult
                    );
                    ApplyRowVisual(dgvData.Rows[rowIdx], false);
                }

                dgvData.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells);
                foreach (string colName in new[] { "colName", "colInner" })
                {
                    var col = dgvData.Columns[colName];
                    if (col != null)
                    {
                        int fittedWidth = col.Width + 12;
                        col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        col.MinimumWidth = 45;
                        col.Width = Math.Min(fittedWidth, 240);
                    }
                }
            }
            finally
            {
                isUpdating = false;
                UpdateStatusSummary();
            }
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();
            // 
            // Gan_DataForm
            // 
            this.ClientSize = new System.Drawing.Size(284, 261);
            this.Name = "Gan_DataForm";
            this.Load += new System.EventHandler(this.Gan_DataForm_Load);
            this.ResumeLayout(false);

        }
        private string ExtractCellLocation(string rawText)
        {
            if (string.IsNullOrWhiteSpace(rawText)) return null;

            string s = rawText.Trim();
            if (s.StartsWith("="))
                s = s.Substring(1).Trim();

            // Chỉ nhận dạng tham chiếu ô (có dạng Sheet!A1 hoặc 'Tên sheet'!$N$209)
            int bangIdx = s.LastIndexOf('!');
            if (bangIdx <= 0 || bangIdx >= s.Length - 1) return null;

            string sheetPart = s.Substring(0, bangIdx).Trim();
            string cellPart = s.Substring(bangIdx + 1).Trim();

            if (sheetPart.StartsWith("'") && sheetPart.EndsWith("'") && sheetPart.Length >= 2)
            {
                sheetPart = sheetPart.Substring(1, sheetPart.Length - 2).Replace("''", "'");
            }

            if (string.IsNullOrWhiteSpace(sheetPart) || string.IsNullOrWhiteSpace(cellPart))
                return null;

            return $"'{sheetPart.Replace("'", "''")}'!{cellPart}";
        }
        private string ResolveScannedRangeAddress()
        {
            if (!string.IsNullOrWhiteSpace(lastScannedRangeAddress))
                return lastScannedRangeAddress;

            if (items == null || items.Count == 0) return null;

            // Fallback: lấy từ địa chỉ nguồn dòng đầu đến dòng cuối nếu chưa lưu trực tiếp
            string firstAddr = items.FirstOrDefault(x => !string.IsNullOrEmpty(x.SourceAddress))?.SourceAddress;
            string lastAddr = items.LastOrDefault(x => !string.IsNullOrEmpty(x.SourceAddress))?.SourceAddress;
            if (string.IsNullOrEmpty(firstAddr) || string.IsNullOrEmpty(lastAddr)) return null;

            string cleanFirst = firstAddr.TrimStart('=');
            string cleanLast = lastAddr.TrimStart('=');

            int bang1 = cleanFirst.LastIndexOf('!');
            int bang2 = cleanLast.LastIndexOf('!');
            if (bang1 <= 0 || bang2 <= 0) return null;

            string sheetPart = cleanFirst.Substring(0, bang1);
            string cell1 = cleanFirst.Substring(bang1 + 1);
            string cell2 = cleanLast.Substring(bang2 + 1);

            return $"{sheetPart}!{cell1}:{cell2}";
        }

        private void BtnGoToScannedRange_Click(object sender, EventArgs e)
        {
            string rangeRef = ResolveScannedRangeAddress();
            if (string.IsNullOrWhiteSpace(rangeRef))
            {
                lblStatus.Text = "Chưa có thông tin vùng dữ liệu đã chọn trước đó.";
                lblStatus.ForeColor = Color.Red;
                return;
            }

            int bangIdx = rangeRef.LastIndexOf('!');
            if (bangIdx <= 0) return;

            string sheetName = rangeRef.Substring(0, bangIdx).Trim();
            if (sheetName.StartsWith("'") && sheetName.EndsWith("'") && sheetName.Length >= 2)
            {
                sheetName = sheetName.Substring(1, sheetName.Length - 2).Replace("''", "'");
            }
            string rangeAddr = rangeRef.Substring(bangIdx + 1).Trim();

            Excel.Workbook wb = app.ActiveWorkbook;
            if (wb == null) return;

            Excel.Worksheet targetWs = null;
            Excel.Range targetRange = null;

            try
            {
                targetWs = wb.Worksheets[sheetName] as Excel.Worksheet;
                if (targetWs == null)
                {
                    lblStatus.Text = $"Không tìm thấy sheet '{sheetName}'.";
                    lblStatus.ForeColor = Color.Red;
                    return;
                }

                targetWs.Activate();
                targetRange = targetWs.Range[rangeAddr];
                targetRange.Select();

                lblStatus.Text = $"Đã đi tới vùng đã chọn: {sheetName}!{rangeAddr.Replace("$", "")}.";
                lblStatus.ForeColor = C_Primary;
            }
            catch (Exception ex)
            {
                lblStatus.Text = "Không thể đi tới vùng đã chọn: " + ex.Message;
                lblStatus.ForeColor = Color.Red;
            }
            finally
            {
                if (targetRange != null) Marshal.ReleaseComObject(targetRange);
                if (targetWs != null) Marshal.ReleaseComObject(targetWs);
            }
        }
        private void JumpToRowLocation(int rowIndex)
        {
            if (rowIndex < 0 || rowIndex >= dgvData.Rows.Count) return;

            var item = items[rowIndex];
            string assignText = dgvData.Rows[rowIndex].Cells["colAssign"].Value?.ToString();

            // Ưu tiên vị trí ở 'Giá trị sẽ thay thế' (nếu đang là công thức/địa chỉ vị trí),
            // fallback sang LastPickedAddress hoặc SourceAddress nếu là vị trí
            string candidate = ExtractCellLocation(assignText)
                ?? ExtractCellLocation(item.LastPickedAddress)
                ?? ExtractCellLocation(item.SourceAddress);

            if (string.IsNullOrEmpty(candidate))
            {
                lblStatus.Text = $"Dòng {rowIndex + 1} không phải giá trị vị trí ô để di chuyển tới.";
                lblStatus.ForeColor = Color.Red;
                return;
            }

            int bangIdx = candidate.LastIndexOf('!');
            string sheetName = candidate.Substring(0, bangIdx).Trim();
            if (sheetName.StartsWith("'") && sheetName.EndsWith("'") && sheetName.Length >= 2)
            {
                sheetName = sheetName.Substring(1, sheetName.Length - 2).Replace("''", "'");
            }
            string cellAddr = candidate.Substring(bangIdx + 1).Trim();

            Excel.Workbook wb = app.ActiveWorkbook;
            if (wb == null) return;

            Excel.Worksheet targetWs = null;
            Excel.Range targetRange = null;

            try
            {
                targetWs = wb.Worksheets[sheetName] as Excel.Worksheet;
                if (targetWs == null)
                {
                    lblStatus.Text = $"Không tìm thấy sheet '{sheetName}'.";
                    lblStatus.ForeColor = Color.Red;
                    return;
                }

                targetWs.Activate();
                targetRange = targetWs.Range[cellAddr];
                targetRange.Select();

                lblStatus.Text = $"Đã chuyển tới {sheetName}!{cellAddr.Replace("$", "")}.";
                lblStatus.ForeColor = C_Primary;
            }
            catch (Exception ex)
            {
                lblStatus.Text = "Không thể di chuyển tới vị trí: " + ex.Message;
                lblStatus.ForeColor = Color.Red;
            }
            finally
            {
                if (targetRange != null) Marshal.ReleaseComObject(targetRange);
                if (targetWs != null) Marshal.ReleaseComObject(targetWs);
            }
        }

        private void CaptureScannedRangeAddress(Excel.Range selection)
        {
            if (selection == null) return;
            string wsName = selection.Worksheet.Name.Replace("'", "''");
            string addr = selection.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];
            lastScannedRangeAddress = $"'{wsName}'!{addr}";
        }
        private void Gan_DataForm_Load(object sender, EventArgs e)
        {

        }
    }
}