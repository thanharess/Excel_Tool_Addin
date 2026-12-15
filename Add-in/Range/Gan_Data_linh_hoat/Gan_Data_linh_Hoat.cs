using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.range
{
    public class Gan_Data
    {
        public string Name { get; set; }
        public object SourceValue { get; set; }
        public string SourceFormula { get; set; }
        public string SourceAddress { get; set; }
        public object AssignContent { get; set; }
        public object LastPickedValue { get; set; }
        public string LastPickedAddress { get; set; }
        public bool UseFormula { get; set; } = true;
        public bool IsModified { get; set; } = false;
        public bool ManualEdit { get; set; } = false;
    }

    public class Gan_Data_linh_HoatCommand : ExcelCommandBase
    {
        private readonly Excel.Application app;

        public Gan_Data_linh_HoatCommand(Excel.Application app)
        {
            this.app = app;
        }

        public void Execute()
        {
            try
            {
                Excel.Range selection = app.Selection as Excel.Range;
                if (selection == null || selection.Cells.Count < 2)
                {
                    MessageBox.Show("Vui lòng bôi đen vùng dữ liệu (ít nhất 2 cột: Tên và Giá trị) trước khi chạy!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var items = new List<Gan_Data>();
                object[,] values = selection.Value2 as object[,];

                if (values != null)
                {
                    int rows = values.GetLength(0);
                    int cols = values.GetLength(1);

                    for (int r = 1; r <= rows; r++)
                    {
                        string name = ConvertExcelError(values[r, 1])?.ToString();
                        object value = ConvertExcelError(values[r, cols]);

                        if (!string.IsNullOrWhiteSpace(name))
                        {
                            Excel.Range valCell = (Excel.Range)selection.Cells[r, cols];
                            string wsName = valCell.Worksheet.Name.Replace("'", "''");
                            string addr = "='" + wsName + "'!" + valCell.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];

                            // Lấy công thức gốc nếu ô có chứa công thức, ngược lại lấy giá trị gốc
                            string rawFormula = valCell.Formula?.ToString() ?? "";
                            bool hasFormula = rawFormula.StartsWith("=");
                            object initialAssign = hasFormula ? (object)rawFormula : value;

                            items.Add(new Gan_Data
                            {
                                Name = name.Trim(),
                                SourceValue = value,
                                SourceFormula = hasFormula ? rawFormula : null,
                                SourceAddress = addr,
                                AssignContent = initialAssign,
                                UseFormula = true,
                                IsModified = false
                            });
                        }
                    }
                }

                if (items.Count == 0)
                {
                    MessageBox.Show("Không tìm thấy dữ liệu hợp lệ trong vùng chọn.",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                var form = new Gan_DataForm(app, items);
                form.Show();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public static object ConvertExcelError(object val)
        {
            if (val is int code)
            {
                switch (code)
                {
                    case -2146826273: return "#VALUE!";
                    case -2146826281: return "#DIV/0!";
                    case -2146826246: return "#N/A";
                    case -2146826259: return "#NAME?";
                    case -2146826288: return "#NULL!";
                    case -2146826252: return "#NUM!";
                    case -2146826265: return "#REF!";
                }
            }
            return val;
        }
    }
}