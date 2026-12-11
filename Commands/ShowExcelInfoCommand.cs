using System;
using ExcelTool2016.Services;
using Excel = Microsoft.Office.Interop.Excel;
using System.Windows.Forms;

namespace ExcelTool2016.Commands
{
    public sealed class ShowExcelInfoCommand : ExcelCommandBase
    {
        private readonly ExcelRangeService excelService;

        public ShowExcelInfoCommand(Excel.Application excelApplication)
        {
            excelService = new ExcelRangeService(excelApplication);
        }

        public void Execute()
        {
            try
            {
                MessageBox.Show(excelService.GetExcelInfo(), "Excel Tool 2016");
            }
            catch (Exception exception)
            {
                ShowError("đọc thông tin Excel", exception);
            }
        }
    }
}
