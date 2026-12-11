using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.Commands
{
    public static class ExcelUndoManager
    {
        public static bool TryUndo(Excel.Application app)
        {
            if (app == null)
                return false;

            try
            {
                app.Undo();
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
    }
}
