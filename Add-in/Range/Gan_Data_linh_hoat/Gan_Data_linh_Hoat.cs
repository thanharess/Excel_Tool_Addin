using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelTool2016.Commands;

namespace ExcelTool2016.range
{
    public class Gan_Data
    {
        public string Name { get; set; }

        // Ô ngoài cùng (cột cuối cùng của vùng quét)
        public object SourceValue { get; set; }
        public string SourceFormula { get; set; }
        public string SourceAddress { get; set; }

        // Ô kề bên trong (cột thứ 2 tính từ ngoài vào / ô có dữ liệu gần nhất phía trong)
        public object InnerValue { get; set; }
        public string InnerFormula { get; set; }
        public string InnerAddress { get; set; }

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
                if (selection == null || selection.Columns.Count < 2)
                {
                    MessageBox.Show("Vui lòng bôi đen vùng dữ liệu (ít nhất 2 cột) trước khi chạy!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var items = new List<Gan_Data>();
                object[,] values = selection.Value2 as object[,];

                if (values != null)
                {
                    int rows = values.GetLength(0);
                    int cols = values.GetLength(1);

                    // 1. Ô ngoài cùng: cột cuối cùng bên phải của vùng chọn
                    int outerCol = cols;

                    // 2. Ô trong: ô áp sát bên phải cột Tên (cột thứ 2 của vùng chọn, ví dụ cột C - Đơn vị)
                    int innerCol = cols >= 2 ? 2 : 1;

                    for (int r = 1; r <= rows; r++)
                    {
                        string name = ConvertExcelError(values[r, 1])?.ToString();
                        if (!string.IsNullOrWhiteSpace(name))
                        {
                            Excel.Range outerCell = null;
                            Excel.Range innerCell = null;

                            try
                            {
                                // Ô ngoài cùng
                                object outerVal = ConvertExcelError(values[r, outerCol]);
                                outerCell = (Excel.Range)selection.Cells[r, outerCol];
                                string outerWs = outerCell.Worksheet.Name.Replace("'", "''");
                                string outerAddr = "='" + outerWs + "'!" + outerCell.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];
                                string outerRawFormula = outerCell.Formula?.ToString() ?? "";
                                bool outerHasFormula = outerRawFormula.StartsWith("=");

                                // Ô trong (ô áp sát bên phải cột Tên)
                                object innerVal = ConvertExcelError(values[r, innerCol]);
                                innerCell = (Excel.Range)selection.Cells[r, innerCol];
                                string innerWs = innerCell.Worksheet.Name.Replace("'", "''");
                                string innerAddr = "='" + innerWs + "'!" + innerCell.Address[true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing];
                                string innerRawFormula = innerCell.Formula?.ToString() ?? "";
                                bool innerHasFormula = innerRawFormula.StartsWith("=");

                                object initialAssign = outerHasFormula
                                    ? (object)outerRawFormula
                                    : (innerHasFormula ? (object)innerRawFormula : outerVal);

                                items.Add(new Gan_Data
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