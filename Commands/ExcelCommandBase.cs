using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ExcelTool2016.Commands
{
    public abstract class ExcelCommandBase
    {
        protected void ShowError(string operation, Exception exception)
        {
            string errorCode = exception is COMException
                ? Environment.NewLine + "HRESULT: 0x" + exception.HResult.ToString("X8")
                : string.Empty;

            MessageBox.Show(
                "Không thể " + operation + "." + errorCode + Environment.NewLine +
                "Chi tiết: " + exception.Message,
                "Excel Tool 2016");
        }
    }
}
