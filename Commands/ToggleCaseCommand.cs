using System;
using ExcelTool2016.Services;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.Commands
{
    public sealed class ToggleCaseCommand : ExcelCommandBase
    {
        private readonly ExcelRangeService excelService;

        public ToggleCaseCommand(Excel.Application excelApplication)
        {
            excelService = new ExcelRangeService(excelApplication);
        }

        public void Execute()
        {
            try
            {
                excelService.ToggleCaseOnSelection();
            }
            catch (Exception exception)
            {
                ShowError("đổi hoa/thường", exception);
            }
        }
    }
}
