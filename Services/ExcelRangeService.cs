using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.Services
{
    public sealed class ExcelRangeService
    {
        private readonly Excel.Application excelApplication;

        public ExcelRangeService(Excel.Application excelApplication)
        {
            if (excelApplication == null)
            {
                throw new ArgumentNullException("excelApplication");
            }

            this.excelApplication = excelApplication;
        }

        public void ToggleCaseOnSelection()
        {
            Excel.Range selectedRange = excelApplication.Selection as Excel.Range;
            if (selectedRange == null)
            {
                throw new InvalidOperationException("Hãy chọn một hoặc nhiều ô trong Excel trước.");
            }

            Excel.Worksheet sheet = selectedRange.Worksheet as Excel.Worksheet;
            EnsureWorksheetCanBeEdited(sheet);

            foreach (Excel.Range cell in selectedRange.Cells)
            {
                if (cell.Value2 == null)
                {
                    continue;
                }

                string text = cell.Value2.ToString();
                cell.Value2 = text == text.ToUpper() ? text.ToLower() : text.ToUpper();
            }
        }

        public void WriteSampleData()
        {
            Excel.Worksheet sheet = GetActiveWorksheet();
            EnsureWorksheetCanBeEdited(sheet);

            Excel.Range sampleRange = sheet.Range["A1:B5"];
            sampleRange.ClearContents();
            sampleRange.Value2 = new object[,]
            {
                { "Excel Tool 2016", "Giá trị" },
                { "Sản phẩm A", 120 },
                { "Sản phẩm B", 250 },
                { "Sản phẩm C", 180 },
                { "Tổng", "=SUM(B2:B4)" }
            };
            sampleRange.Columns.AutoFit();
            sheet.Range["A1:B1"].Font.Bold = true;
            sheet.Range["A5:B5"].Font.Bold = true;
        }

        public string GetExcelInfo()
        {
            Excel.Workbook workbook = excelApplication.ActiveWorkbook;
            Excel.Worksheet sheet = excelApplication.ActiveSheet as Excel.Worksheet;
            Excel.Range selection = excelApplication.Selection as Excel.Range;

            string workbookName = workbook == null ? "(chưa có workbook)" : workbook.Name;
            string sheetName = sheet == null ? "(không phải worksheet)" : sheet.Name;
            string selectionAddress = selection == null ? "(không có vùng chọn)" : selection.Address[false, false];

            return "Workbook: " + workbookName + Environment.NewLine +
                   "Worksheet: " + sheetName + Environment.NewLine +
                   "Vùng chọn: " + selectionAddress;
        }

        private Excel.Worksheet GetActiveWorksheet()
        {
            Excel.Worksheet sheet = excelApplication.ActiveSheet as Excel.Worksheet;
            if (sheet == null)
            {
                throw new InvalidOperationException("Không tìm thấy worksheet đang hoạt động.");
            }

            return sheet;
        }

        private static void EnsureWorksheetCanBeEdited(Excel.Worksheet sheet)
        {
            if (sheet == null)
            {
                throw new InvalidOperationException("Không tìm thấy worksheet đang hoạt động.");
            }

            if (sheet.ProtectContents)
            {
                throw new InvalidOperationException("Worksheet đang được bảo vệ, không thể sửa dữ liệu.");
            }
        }
    }
}
