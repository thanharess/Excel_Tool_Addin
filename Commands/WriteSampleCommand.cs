using System;
using ExcelTool2016.Services;
using Excel = Microsoft.Office.Interop.Excel;
using System.Windows.Forms;

namespace ExcelTool2016.Commands
{
    public sealed class WriteSampleCommand : ExcelCommandBase
    {
        private readonly ExcelRangeService excelService;

        public WriteSampleCommand(Excel.Application excelApplication)
        {
            excelService = new ExcelRangeService(excelApplication);
        }

        public void Execute()
        {
            try
            {
                excelService.WriteSampleData();
                MessageBox.Show("Đã ghi dữ liệu mẫu vào A1:B5.", "Excel Tool 2016");
            }
            catch (Exception exception)
            {
                ShowError("ghi dữ liệu mẫu", exception);
            }
        }
    }
}
