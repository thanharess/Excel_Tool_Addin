using System;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.text
{
    public sealed class NumberingCommand : ExcelCommandBase
    {
        private readonly Excel.Application excelApplication;

        public NumberingCommand(Excel.Application excelApplication)
        {
            this.excelApplication = excelApplication;
        }

        public void Execute()
        {
            try
            {
                Excel.Range selectedCell = excelApplication.Selection as Excel.Range;
                if (selectedCell == null || selectedCell.Areas.Count != 1)
                {
                    MessageBox.Show("Hãy chọn ô bắt đầu trong Excel.", "Excel Tool 2016");
                    return;
                }

                Excel.Worksheet worksheet = selectedCell.Worksheet as Excel.Worksheet;
                if (worksheet == null)
                {
                    MessageBox.Show("Không tìm thấy worksheet đang hoạt động.", "Excel Tool 2016");
                    return;
                }

                if (worksheet.ProtectContents)
                {
                    MessageBox.Show("Worksheet đang được bảo vệ, không thể ghi số thứ tự.", "Excel Tool 2016");
                    return;
                }

                string input = Microsoft.VisualBasic.Interaction.InputBox(
                    "Nhập số bắt đầu:",
                    "Ghi số thứ tự",
                    "1");

                if (string.IsNullOrWhiteSpace(input))
                {
                    return;
                }

                int startNumber;
                if (!int.TryParse(input, out startNumber))
                {
                    MessageBox.Show("Số bắt đầu không hợp lệ.", "Excel Tool 2016");
                    return;
                }

                Excel.Range startCell = selectedCell.Cells[1, 1] as Excel.Range;
                object startValue = startCell.Value2;
                if (startValue == null || string.IsNullOrWhiteSpace(startValue.ToString()))
                {
                    MessageBox.Show("Ô bắt đầu đang trống. Hãy chọn ô đầu tiên của vùng dữ liệu.", "Excel Tool 2016");
                    return;
                }

                int row = startCell.Row;
                int column = startCell.Column;
                int writtenCount = 0;

                while (row <= worksheet.Rows.Count)
                {
                    Excel.Range cell = worksheet.Cells[row, column] as Excel.Range;
                    object value = cell.Value2;
                    if (value == null || string.IsNullOrWhiteSpace(value.ToString()))
                    {
                        break;
                    }

                    cell.Value2 = startNumber + writtenCount;
                    writtenCount++;
                    row++;
                }

                MessageBox.Show(
                    "Đã ghi " + writtenCount + " số thứ tự và dừng tại ô trống.",
                    "Excel Tool 2016");
            }
            catch (Exception exception)
            {
                ShowError("ghi số thứ tự", exception);
            }
        }
    }
}
