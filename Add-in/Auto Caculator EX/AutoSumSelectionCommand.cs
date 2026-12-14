using System;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.ACaculater
{
    public sealed class AutoSumSelectionCommand : ExcelCommandBase
    {
        private readonly Excel.Application app;

        public AutoSumSelectionCommand(Excel.Application app)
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
                    MessageBox.Show("Vui lòng bôi đen vùng dữ liệu cần tính tổng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Chỉ xử lý các ô TRỐNG (không có dữ liệu) trong vùng chọn để tránh ghi đè
                Excel.Range blanks = null;
                try
                {
                    blanks = selection.SpecialCells(Excel.XlCellType.xlCellTypeBlanks);
                }
                catch
                {
                    // Nếu không có ô trống nào trong vùng chọn
                    return;
                }

                if (blanks == null) return;

                // Cảnh báo nếu vùng chọn quá lớn (tránh treo Excel)
                if (blanks.Cells.Count > 50000)
                {
                    if (MessageBox.Show("Vùng chọn quá lớn. Bạn có chắc muốn tiếp tục?", "Cảnh báo", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.No)
                        return;
                }

                bool oldScreen = app.ScreenUpdating;
                app.ScreenUpdating = false;
                int sumCount = 0;

                try
                {
                    foreach (Excel.Range cell in blanks.Cells)
                    {
                        // Kiểm tra lại xem ô có thực sự trống không
                        if (cell.Value2 == null)
                        {
                            if (TryAutoSum(cell)) sumCount++;
                        }
                    }
                }
                finally
                {
                    app.ScreenUpdating = oldScreen;
                }

                if (sumCount > 0)
                {
                    app.StatusBar = $"Đã tính tổng tự động cho {sumCount} ô.";
                    // Tự động xóa thanh trạng thái sau 3 giây
                    System.Threading.Tasks.Task.Delay(3000).ContinueWith(t =>
                    {
                        try { app.StatusBar = false; } catch { }
                    });
                }
            }
            catch (Exception ex)
            {
                app.ScreenUpdating = true;
                ShowError("Tính tổng tự động", ex);
            }
        }

        private bool TryAutoSum(Excel.Range cell)
        {
            // 1. Ưu tiên tính tổng theo chiều DỌC (nhìn lên trên)
            if (cell.Row > 1)
            {
                Excel.Range above = cell.Offset[-1, 0] as Excel.Range;
                if (IsNumeric(above.Value2))
                {
                    Excel.Range start = above;
                    Excel.Range current = above;

                    // Quét ngược lên trên cho đến khi gặp ô không phải là số
                    while (current.Row > 1)
                    {
                        Excel.Range prev = current.Offset[-1, 0] as Excel.Range;
                        if (IsNumeric(prev.Value2))
                        {
                            start = prev;
                            current = prev;
                        }
                        else break; // Dừng lại khi gặp ô chữ (như "Tổng tiền")
                    }

                    // Ghi công thức SUM vào ô
                    cell.Formula = "=SUM(" + start.Address + ":" + above.Address + ")";
                    return true;
                }
            }

            // 2. Nếu không có số ở trên, thử tính tổng theo chiều NGANG (nhìn sang trái)
            if (cell.Column > 1)
            {
                Excel.Range left = cell.Offset[0, -1] as Excel.Range;
                if (IsNumeric(left.Value2))
                {
                    Excel.Range start = left;
                    Excel.Range current = left;

                    while (current.Column > 1)
                    {
                        Excel.Range prev = current.Offset[0, -1] as Excel.Range;
                        if (IsNumeric(prev.Value2))
                        {
                            start = prev;
                            current = prev;
                        }
                        else break;
                    }
                    cell.Formula = "=SUM(" + start.Address + ":" + left.Address + ")";
                    return true;
                }
            }

            return false;
        }

        private bool IsNumeric(object val)
        {
            if (val == null) return false;
            return val is double || val is int || val is decimal || val is long || val is float || val is short;
        }
    }
}