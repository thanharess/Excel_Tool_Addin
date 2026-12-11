using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.Commands
{
    public enum ApplyScope
    {
        SelectedObjects = 0,
        CurrentSheet = 1,
        AllSheets = 2
    }

    public static class TextEditHelper
    {
        // Thay thế không phân biệt hoa thường (Tương thích .NET Framework 4.7.2)
        public static string ReplaceIgnoreCase(string str, string oldValue, string newValue)
        {
            if (string.IsNullOrEmpty(oldValue) || string.IsNullOrEmpty(str)) return str;

            // Dùng Regex để thay thế không phân biệt hoa thường
            return Regex.Replace(
                str,
                Regex.Escape(oldValue),
                newValue ?? "",
                RegexOptions.IgnoreCase);
        }

        // Lấy danh sách các Range cần xử lý dựa trên phạm vi
        public static List<Excel.Range> GetTargetRanges(Excel.Application app, ApplyScope scope)
        {
            var ranges = new List<Excel.Range>();
            if (app == null) return ranges;

            if (scope == ApplyScope.SelectedObjects)
            {
                if (app.Selection is Excel.Range sel)
                {
                    foreach (Excel.Range area in sel.Areas)
                    {
                        if (area.Cells.Count > 0) ranges.Add(area);
                    }
                }
            }
            else if (scope == ApplyScope.CurrentSheet)
            {
                var sheet = app.ActiveSheet as Excel.Worksheet;
                if (sheet != null)
                {
                    var used = sheet.UsedRange;
                    if (used != null && used.Cells.Count > 0) ranges.Add(used);
                }
            }
            else if (scope == ApplyScope.AllSheets)
            {
                foreach (Excel.Worksheet sheet in app.Worksheets)
                {
                    var used = sheet.UsedRange;
                    if (used != null && used.Cells.Count > 0) ranges.Add(used);
                }
            }
            return ranges;
        }

        // Xử lý mảng 2 chiều (Cực nhanh cho Excel)
        public static int ProcessRanges(List<Excel.Range> ranges, Func<string, string> textProcessor)
        {
            int count = 0;
            foreach (var range in ranges)
            {
                object raw = range.Value2;
                if (raw == null) continue;

                // Trường hợp 1: Range chứa nhiều ô (mảng 2 chiều)
                if (raw is object[,] values)
                {
                    int rows = values.GetLength(0);
                    int cols = values.GetLength(1);
                    bool changed = false;

                    for (int r = 1; r <= rows; r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            if (values[r, c] is string strVal)
                            {
                                string newVal = textProcessor(strVal);
                                if (newVal != strVal)
                                {
                                    values[r, c] = newVal;
                                    changed = true;
                                    count++;
                                }
                            }
                        }
                    }

                    if (changed) range.Value2 = values;
                }
                // Trường hợp 2: Range chỉ có 1 ô
                else if (raw is string singleStr)
                {
                    string newVal = textProcessor(singleStr);
                    if (newVal != singleStr)
                    {
                        range.Value2 = newVal;
                        count++;
                    }
                }
            }
            return count;
        }
    }
}