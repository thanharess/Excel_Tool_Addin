using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.Commands
{
    using ExcelTool2016.data;

    public sealed class AutoBtvtWorkflowCommand : ExcelCommandBase
    {
        private readonly Excel.Application app;

        public AutoBtvtWorkflowCommand(Excel.Application app)
        {
            this.app = app;
        }

        public void Execute()
        {
            try
            {
                AutoBtvtSettings settings = AutoBtvtService.LoadSettings();

                Excel.Worksheet wsQuote = app.ActiveSheet as Excel.Worksheet;
                if (wsQuote == null)
                {
                    MessageBox.Show("Cần mở sheet báo giá trước khi chạy.", "Thông báo",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                List<QuoteItem> items = AutoBtvtService.DetectQuoteItems(wsQuote, settings);

                if (items.Count > 0)
                {
                    foreach (var it in items)
                        AutoBtvtService.LoadQuoteRowData(wsQuote, it, settings);
                    AutoBtvtService.SaveSettings(settings);
                }

                using (var form = new AutoBtvtWorkflowForm(app, wsQuote, items, settings))
                {
                    form.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("Auto BTVT", ex);
            }
        }
    }
}