using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    public sealed class TongHopSettings
    {
        public string DestSheetName { get; set; } = "Mẫu THVT";
        public string StartCellAddress { get; set; } = "B8";
        public string DestCol1 { get; set; } = "J";
        public string DestCol2 { get; set; } = "K";
        public string SrcSumCol1 { get; set; } = "F";
        public string SrcSumCol2 { get; set; } = "I";
        public string StopScanCol { get; set; } = "A";
        public string StopMarkerText { get; set; } = "Ghi chú";
        public bool WriteFormulas { get; set; } = true;
        public bool WriteFooterSum { get; set; } = true;
        public bool ColDReferencesCol1 { get; set; } = true;
        public bool SkipGroupHeader { get; set; } = true;
        public bool ShowAndSortUnlistedGroup { get; set; } = true;
        public int SortMode { get; set; } = 0;
        public string RefTargetCol { get; set; } = "D";
        public int MaxInsertRows { get; set; } = 200;
        public int MaxCopyCols { get; set; } = 15;
        public List<string> SecondRefItems { get; set; } = new List<string>();
        public List<string> SecondRefClusters { get; set; } = new List<string>();
        public List<string> PriorityClusters { get; set; } = new List<string>(TongHopVatTuService.DefaultPriorityClusters);
    }

    public sealed class TongHopApplyResult
    {
        public int WrittenNamesCount { get; set; }
        public int InsertedRowsCount { get; set; }
        public int FormulaRowsCount { get; set; }
        public int TotalRowIndex { get; set; }
    }

    public static partial class TongHopVatTuService
    {
        public const string UnlistedClusterLabel = "Tên không có trong danh sách";

        public static readonly List<string> DefaultPriorityClusters = new List<string>
        {
            "Pipe",
            "Shaft",
            "Bearing",
            "Endcap",
            "Internal Seal Ring",
            "Female Labyrinth Seal",
            "Male Labyrinth Seal",
            "Metal Cover Seal",
            "V Rubber Ring",
            "Protective Cover",
            "Ecu",
            "Circlip",
            UnlistedClusterLabel
        };

        private static string SettingsFilePath
        {
            get
            {
                string folder = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "ExcelTool2016");
                if (!Directory.Exists(folder))
                    Directory.CreateDirectory(folder);
                return Path.Combine(folder, "tong_hop_vat_tu_settings.txt");
            }
        }

        public static TongHopSettings LoadSettings()
        {
            var settings = new TongHopSettings();
            try
            {
                string path = SettingsFilePath;
                if (!File.Exists(path))
                    return settings;

                var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
                {
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1);
                    map[key] = val;
                }

                if (map.TryGetValue("DestSheetName", out string destSheet) && !string.IsNullOrWhiteSpace(destSheet))
                    settings.DestSheetName = destSheet.Trim();

                if (map.TryGetValue("StartCellAddress", out string startCell) && !string.IsNullOrWhiteSpace(startCell))
                    settings.StartCellAddress = startCell.Trim();

                if (map.TryGetValue("DestCol1", out string d1))
                    settings.DestCol1 = SanitizeColumnLetter(d1, "J");

                if (map.TryGetValue("DestCol2", out string d2))
                    settings.DestCol2 = SanitizeColumnLetter(d2, "K");

                if (map.TryGetValue("SrcSumCol1", out string s1))
                    settings.SrcSumCol1 = SanitizeColumnLetter(s1, "F");

                if (map.TryGetValue("SrcSumCol2", out string s2))
                    settings.SrcSumCol2 = SanitizeColumnLetter(s2, "I");

                if (map.TryGetValue("StopScanCol", out string ssc))
                    settings.StopScanCol = SanitizeColumnLetter(ssc, "A");

                if (map.TryGetValue("StopMarkerText", out string smt))
                    settings.StopMarkerText = string.IsNullOrWhiteSpace(smt) ? "Ghi chú" : smt.Trim();

                if (map.TryGetValue("WriteFormulas", out string wf) && bool.TryParse(wf, out bool bWf))
                    settings.WriteFormulas = bWf;

                if (map.TryGetValue("WriteFooterSum", out string wfs) && bool.TryParse(wfs, out bool bWfs))
                    settings.WriteFooterSum = bWfs;

                if (map.TryGetValue("ColDReferencesCol1", out string c1) && bool.TryParse(c1, out bool bC1))
                    settings.ColDReferencesCol1 = bC1;

                if (map.TryGetValue("SkipGroupHeader", out string sg) && bool.TryParse(sg, out bool bSg))
                    settings.SkipGroupHeader = bSg;

                if (map.TryGetValue("SortMode", out string sm) && int.TryParse(sm, out int iSm))
                    settings.SortMode = Math.Max(0, Math.Min(3, iSm));

                if (map.TryGetValue("RefTargetCol", out string rtc))
                    settings.RefTargetCol = SanitizeColumnLetter(rtc, "D");

                if (map.TryGetValue("ShowAndSortUnlistedGroup", out string su) && bool.TryParse(su, out bool bSu))
                    settings.ShowAndSortUnlistedGroup = bSu;

                if (map.TryGetValue("MaxInsertRows", out string mir) && int.TryParse(mir, out int iMir))
                    settings.MaxInsertRows = Math.Max(0, iMir);

                if (map.TryGetValue("MaxCopyCols", out string mcc) && int.TryParse(mcc, out int iMcc))
                    settings.MaxCopyCols = Math.Max(0, iMcc);

                if (map.TryGetValue("SecondRefItems", out string secRaw) && !string.IsNullOrWhiteSpace(secRaw))
                {
                    settings.SecondRefItems = secRaw
                        .Split(new[] { "||" }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(x => Uri.UnescapeDataString(x).Trim())
                        .Where(x => !string.IsNullOrWhiteSpace(x))
                        .Distinct(StringComparer.Ordinal)
                        .ToList();
                }

                if (map.TryGetValue("SecondRefClusters", out string secClusterRaw) && !string.IsNullOrWhiteSpace(secClusterRaw))
                {
                    settings.SecondRefClusters = secClusterRaw
                        .Split(new[] { "||" }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(x => Uri.UnescapeDataString(x).Trim())
                        .Where(x => !string.IsNullOrWhiteSpace(x))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }

                if (map.TryGetValue("PriorityClusters", out string clustersRaw) && !string.IsNullOrWhiteSpace(clustersRaw))
                {
                    var parsed = clustersRaw
                        .Split(new[] { "||" }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(x => Uri.UnescapeDataString(x).Trim())
                        .Where(x => !string.IsNullOrWhiteSpace(x))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToList();

                    if (parsed.Count > 0)
                        settings.PriorityClusters = parsed;
                }

                if (!settings.PriorityClusters.Any(x => string.Equals(x, UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase)))
                    settings.PriorityClusters.Add(UnlistedClusterLabel);

                return settings;
            }
            catch
            {
                return new TongHopSettings();
            }
        }

        public static void SaveSettings(TongHopSettings settings)
        {
            if (settings == null) return;
            try
            {
                var clusters = (settings.PriorityClusters ?? DefaultPriorityClusters)
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Select(x => Uri.EscapeDataString(x.Trim()));

                var secondRefEncoded = (settings.SecondRefItems ?? new List<string>())
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Distinct(StringComparer.Ordinal)
                    .Select(x => Uri.EscapeDataString(x));

                var secondClusterEncoded = (settings.SecondRefClusters ?? new List<string>())
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .Select(x => Uri.EscapeDataString(x.Trim()));

                var lines = new List<string>
                {
                    "DestSheetName=" + (settings.DestSheetName ?? "Mẫu THVT"),
                    "StartCellAddress=" + (settings.StartCellAddress ?? "B8"),
                    "DestCol1=" + SanitizeColumnLetter(settings.DestCol1, "J"),
                    "DestCol2=" + SanitizeColumnLetter(settings.DestCol2, "K"),
                    "SrcSumCol1=" + SanitizeColumnLetter(settings.SrcSumCol1, "F"),
                    "SrcSumCol2=" + SanitizeColumnLetter(settings.SrcSumCol2, "I"),
                    "WriteFormulas=" + settings.WriteFormulas,
                    "WriteFooterSum=" + settings.WriteFooterSum,
                    "ColDReferencesCol1=" + settings.ColDReferencesCol1,
                    "RefTargetCol=" + SanitizeColumnLetter(settings.RefTargetCol, "D"),
                    "SkipGroupHeader=" + settings.SkipGroupHeader,
                    "ShowAndSortUnlistedGroup=" + settings.ShowAndSortUnlistedGroup,
                    "MaxInsertRows=" + Math.Max(0, settings.MaxInsertRows),
                    "MaxCopyCols=" + Math.Max(0, settings.MaxCopyCols),
                    "SortMode=" + settings.SortMode,
                    "PriorityClusters=" + string.Join("||", clusters),
                    "SecondRefItems=" + string.Join("||", secondRefEncoded),
                    "SecondRefClusters=" + string.Join("||", secondClusterEncoded),
                    "StopScanCol=" + SanitizeColumnLetter(settings.StopScanCol, "A"),
                    "StopMarkerText=" + (string.IsNullOrWhiteSpace(settings.StopMarkerText) ? "Ghi chú" : settings.StopMarkerText.Trim()),
                };

                File.WriteAllLines(SettingsFilePath, lines, Encoding.UTF8);
            }
            catch
            {
                // Bỏ qua lỗi ghi file cấu hình
            }
        }

        public static Excel.Range NormalizeSelectedColumnRange(Excel.Application app, out Excel.Worksheet wsSrc, out int selectedCol)
        {
            wsSrc = null;
            selectedCol = 0;

            if (app == null) return null;
            Excel.Range selection = app.Selection as Excel.Range;
            if (selection == null) return null;

            wsSrc = selection.Worksheet;
            selectedCol = selection.Column;

            if (selection.Rows.Count > 100000 && selection.Columns.Count == 1)
            {
                int lastUsed = wsSrc.Cells[wsSrc.Rows.Count, selectedCol].End(Excel.XlDirection.xlUp).Row;
                if (lastUsed < 1) lastUsed = 1;
                return wsSrc.Range[wsSrc.Cells[1, selectedCol], wsSrc.Cells[lastUsed, selectedCol]];
            }

            return selection;
        }

        public static int GetMaxDataRow(Excel.Worksheet ws, int primaryCol, string sumCol1 = "F", string sumCol2 = "I")
        {
            if (ws == null) return 2;

            int rPrimary = ws.Cells[ws.Rows.Count, primaryCol].End(Excel.XlDirection.xlUp).Row;
            int rA = ws.Cells[ws.Rows.Count, "A"].End(Excel.XlDirection.xlUp).Row;
            int rS1 = ws.Cells[ws.Rows.Count, SanitizeColumnLetter(sumCol1, "F")].End(Excel.XlDirection.xlUp).Row;
            int rS2 = ws.Cells[ws.Rows.Count, SanitizeColumnLetter(sumCol2, "I")].End(Excel.XlDirection.xlUp).Row;

            int maxRow = Math.Max(rPrimary, Math.Max(rA, Math.Max(rS1, rS2)));
            return Math.Max(2, maxRow);
        }

        public static string SanitizeColumnLetter(string input, string fallback)
        {
            if (string.IsNullOrWhiteSpace(input)) return fallback;
            string clean = new string(input.Trim().Where(char.IsLetter).ToArray()).ToUpperInvariant();
            return string.IsNullOrEmpty(clean) ? fallback : clean;
        }

        public static List<string> ExtractUniqueNamesExact(Excel.Range range)
        {
            var result = new List<string>();
            if (range == null) return result;

            var seen = new HashSet<string>(StringComparer.Ordinal);
            object raw = range.Value2;

            if (raw is object[,] values)
            {
                int rows = values.GetLength(0);
                int cols = values.GetLength(1);
                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        AddIfUnique(ConvertExcelError(values[r, c])?.ToString(), seen, result);
                    }
                }
            }
            else if (raw != null)
            {
                AddIfUnique(ConvertExcelError(raw)?.ToString(), seen, result);
            }

            return result;
        }

        private static void AddIfUnique(string text, HashSet<string> seen, List<string> result)
        {
            if (!string.IsNullOrEmpty(text) && text.Trim().Length > 0)
            {
                if (seen.Add(text))
                    result.Add(text);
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

        public static bool IsGroupHeader(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string t = text.Trim();
            int commaIdx = t.IndexOf(',');
            if (commaIdx > 0 && commaIdx <= 4)
            {
                string prefix = t.Substring(0, commaIdx).Trim();
                if (int.TryParse(prefix, out _))
                    return true;
            }
            return false;
        }

        public static string ExtractClusterPrefix(string itemName)
        {
            if (string.IsNullOrWhiteSpace(itemName)) return string.Empty;
            string s = itemName.Trim();

            Match m = Regex.Match(s, @"^(.*?)(?:\s+(?:Ø|phi\b|\d+[x×*]\d*|M\d+))", RegexOptions.IgnoreCase);
            if (m.Success && !string.IsNullOrWhiteSpace(m.Groups[1].Value))
            {
                return m.Groups[1].Value.Trim();
            }

            return s;
        }

        public static int GetPriorityRank(
            string itemName,
            IList<string> priorityClusters,
            bool showAndSortUnlistedGroup,
            out bool isUnlisted)
        {
            isUnlisted = false;
            int unlistedIndex = -1;

            if (priorityClusters != null)
            {
                for (int i = 0; i < priorityClusters.Count; i++)
                {
                    if (string.Equals(priorityClusters[i]?.Trim(), UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                    {
                        unlistedIndex = i;
                        break;
                    }
                }

                string prefix = ExtractClusterPrefix(itemName);
                for (int i = 0; i < priorityClusters.Count; i++)
                {
                    string p = priorityClusters[i];
                    if (string.IsNullOrWhiteSpace(p) ||
                        string.Equals(p.Trim(), UnlistedClusterLabel, StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (itemName.StartsWith(p, StringComparison.OrdinalIgnoreCase) ||
                        prefix.Equals(p, StringComparison.OrdinalIgnoreCase) ||
                        prefix.IndexOf(p, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return i;
                    }
                }
            }

            isUnlisted = true;
            if (showAndSortUnlistedGroup && unlistedIndex >= 0)
                return unlistedIndex;

            return (priorityClusters?.Count ?? 0) + 100;
        }

        public static TongHopApplyResult ApplyToDestinationSheet(
     Excel.Application app,
     Excel.Worksheet wsSrc,
     int maxSrcRow,
     IList<string> selectedNames,
     TongHopSettings settings,
     ISet<string> useSecondColNames = null)
        {
            if (app == null) throw new ArgumentNullException(nameof(app));
            if (wsSrc == null) throw new ArgumentNullException(nameof(wsSrc));
            if (selectedNames == null || selectedNames.Count == 0)
                throw new InvalidOperationException("Chưa chọn tên vật tư nào để ghi.");

            Excel.Workbook wb = app.ActiveWorkbook;
            Excel.Worksheet wsDst = FindSheet(wb, settings.DestSheetName);
            if (wsDst == null)
                throw new InvalidOperationException($"Không tìm thấy sheet \"{settings.DestSheetName}\".");

            string dstCol1 = SanitizeColumnLetter(settings.DestCol1, "J");
            string dstCol2 = SanitizeColumnLetter(settings.DestCol2, "K");
            string srcSumCol1 = SanitizeColumnLetter(settings.SrcSumCol1, "F");
            string srcSumCol2 = SanitizeColumnLetter(settings.SrcSumCol2, "I");
            string refTargetCol = SanitizeColumnLetter(settings.RefTargetCol, "D");

            bool oldScreenUpdating = app.ScreenUpdating;
            bool oldDisplayAlerts = app.DisplayAlerts;
            Excel.XlCalculation oldCalc = app.Calculation;

            try
            {
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.Calculation = Excel.XlCalculation.xlCalculationManual;

                Excel.Range startCell = wsDst.Range[settings.StartCellAddress];
                int startRow = startCell.Row;
                int nameCol = startCell.Column;
                ReleaseCom(startCell);

                int lastCopyCol = settings.MaxCopyCols > 0
                    ? Math.Min(wsDst.Columns.Count, Math.Max(nameCol, settings.MaxCopyCols))
                    : wsDst.Columns.Count;

                // Chụp trước dữ liệu / công thức của hàng chọn đầu tiên (startRow)
                Excel.Range firstRowSourceRange = wsDst.Range[wsDst.Cells[startRow, 1], wsDst.Cells[startRow, lastCopyCol]];
                object[,] firstRowFormulas = firstRowSourceRange.Formula as object[,];
                object[,] firstRowValues = firstRowSourceRange.Value2 as object[,];

                int stopRow = FindStopRowFromStart(wsDst, startRow, settings.StopScanCol, settings.StopMarkerText);
                int slotRows = Math.Max(0, stopRow - startRow);
                int neededRows = selectedNames.Count;
                int insertedCount = 0;

                if (neededRows < slotRows)
                {
                    // Xóa các hàng dư thừa ngay trước dòng dừng để kéo điểm dừng lên sát dữ liệu mới
                    int deleteFrom = startRow + neededRows;
                    int deleteTo = stopRow - 1;
                    if (deleteTo >= deleteFrom)
                    {
                        Excel.Range delRange = wsDst.Range[$"{deleteFrom}:{deleteTo}"];
                        delRange.Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                        ReleaseCom(delRange);
                        stopRow -= (deleteTo - deleteFrom + 1);
                    }
                }
                else if (neededRows > slotRows)
                {
                    int rowsToInsert = neededRows - slotRows;
                    if (settings.MaxInsertRows > 0 && rowsToInsert > settings.MaxInsertRows)
                        rowsToInsert = settings.MaxInsertRows;

                    int templateRowIdx = (stopRow > startRow) ? (stopRow - 1) : Math.Max(1, startRow - 1);

                    for (int i = 0; i < rowsToInsert; i++)
                    {
                        int insertAt = stopRow + i;
                        Excel.Range targetInsertRow = (Excel.Range)wsDst.Rows[insertAt];
                        targetInsertRow.Insert(Excel.XlInsertShiftDirection.xlShiftDown);

                        Excel.Range srcCopyRange = wsDst.Range[wsDst.Cells[templateRowIdx, 1], wsDst.Cells[templateRowIdx, lastCopyCol]];
                        Excel.Range dstPasteRange = wsDst.Range[wsDst.Cells[insertAt, 1], wsDst.Cells[insertAt, lastCopyCol]];
                        srcCopyRange.Copy(dstPasteRange);

                        insertedCount++;

                        ReleaseCom(dstPasteRange);
                        ReleaseCom(srcCopyRange);
                        ReleaseCom(targetInsertRow);
                    }
                    app.CutCopyMode = (Excel.XlCutCopyMode)0;
                    stopRow += insertedCount;
                }

                int maxAllowedRows = Math.Max(1, stopRow - startRow);
                int writableCount = Math.Min(neededRows, maxAllowedRows);
                if (writableCount < 1) writableCount = selectedNames.Count;

                // Bước 1: Copy chuẩn như Excel từ hàng chọn đầu tiên (startRow) xuống các hàng còn lại
                // Excel sẽ tự tịnh tiến công thức theo từng dòng và giữ nguyên định dạng/chữ/số
                Excel.Range baseTemplateRange = wsDst.Range[wsDst.Cells[startRow, 1], wsDst.Cells[startRow, lastCopyCol]];
                for (int i = 1; i < writableCount; i++)
                {
                    int curRow = startRow + i;
                    Excel.Range dstRowRange = wsDst.Range[wsDst.Cells[curRow, 1], wsDst.Cells[curRow, lastCopyCol]];
                    baseTemplateRange.Copy(dstRowRange);
                    ReleaseCom(dstRowRange);
                }
                app.CutCopyMode = (Excel.XlCutCopyMode)0;
                ReleaseCom(baseTemplateRange);
                ReleaseCom(firstRowSourceRange);

                // Bước 2: Điền tên vật tư và ghi công thức tổng hợp vào đúng các cột mục tiêu
                for (int i = 0; i < writableCount; i++)
                {
                    int r = startRow + i;
                    wsDst.Cells[r, nameCol].Value2 = selectedNames[i];
                }

                int endRow = startRow + writableCount - 1;
                int formulaCount = 0;
                int totalRow = endRow + 1;

                if (settings.WriteFormulas)
                {
                    string srcSheetRef = QuoteSheetName(wsSrc.Name);
                    string nameColLetter = GetColumnLetter(nameCol);

                    for (int r = startRow; r <= endRow; r++)
                    {
                        string itemName = selectedNames[r - startRow];
                        bool useCol2ForThisItem = (useSecondColNames != null && useSecondColNames.Contains(itemName))
                            || (useSecondColNames == null && !settings.ColDReferencesCol1);

                        string criteriaRef = $"{nameColLetter}{r}";
                        string formula1 = $"=SUMIF({srcSheetRef}!$B$2:$B${maxSrcRow},{criteriaRef},{srcSheetRef}!${srcSumCol1}$2:${srcSumCol1}${maxSrcRow})";
                        string formula2 = $"=SUMIF({srcSheetRef}!$B$2:$B${maxSrcRow},{criteriaRef},{srcSheetRef}!${srcSumCol2}$2:${srcSumCol2}${maxSrcRow})";
                        string formulaRef = useCol2ForThisItem ? $"={dstCol2}{r}" : $"={dstCol1}{r}";

                        wsDst.Range[$"{refTargetCol}{r}"].Formula = formulaRef;
                        wsDst.Range[$"{dstCol1}{r}"].Formula = formula1;
                        wsDst.Range[$"{dstCol2}{r}"].Formula = formula2;
                        formulaCount++;
                    }

                    if (settings.WriteFooterSum && endRow >= startRow)
                    {
                        wsDst.Range[$"{dstCol1}{totalRow}"].Formula = $"=SUM({dstCol1}{startRow}:{dstCol1}{endRow})";
                        wsDst.Range[$"{dstCol2}{totalRow}"].Formula = $"=SUM({dstCol2}{startRow}:{dstCol2}{endRow})";
                    }
                }

                app.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
                wsDst.Calculate();
                wsDst.Activate();

                return new TongHopApplyResult
                {
                    WrittenNamesCount = writableCount,
                    InsertedRowsCount = insertedCount,
                    FormulaRowsCount = formulaCount,
                    TotalRowIndex = totalRow
                };
            }
            finally
            {
                try { app.Calculation = oldCalc; } catch { }
                try { app.DisplayAlerts = oldDisplayAlerts; } catch { }
                try { app.ScreenUpdating = oldScreenUpdating; } catch { }
                ReleaseCom(wsDst);
                ReleaseCom(wb);
            }
        }
        private static int FindStopRowFromStart(Excel.Worksheet ws, int startRow, string stopColLetter, string stopMarker)
        {
            int colIdx = ws.Columns[SanitizeColumnLetter(stopColLetter, "A")].Column;
            int lastUsed = ws.Cells[ws.Rows.Count, colIdx].End(Excel.XlDirection.xlUp).Row;
            int scanEnd = Math.Max(startRow, Math.Min(lastUsed + 50, startRow + 5000));
            string target = (stopMarker ?? string.Empty).Trim();

            if (string.IsNullOrEmpty(target))
                return Math.Max(startRow + 1, lastUsed + 1);

            object[,] arr = ws.Range[ws.Cells[startRow, colIdx], ws.Cells[scanEnd, colIdx]].Value2 as object[,];
            int total = scanEnd - startRow + 1;

            for (int i = 1; i <= total; i++)
            {
                string cellVal = (arr != null && arr[i, 1] != null) ? arr[i, 1].ToString().Trim() : string.Empty;
                if (cellVal.Equals(target, StringComparison.OrdinalIgnoreCase) ||
                    cellVal.IndexOf(target, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return startRow + i - 1;
                }
            }

            return Math.Max(startRow + 1, lastUsed + 1);
        }
        private static int FindTableFooterRowFast(Excel.Worksheet ws, int startRow)
        {
            int lastA = ws.Cells[ws.Rows.Count, "A"].End(Excel.XlDirection.xlUp).Row;
            int lastB = ws.Cells[ws.Rows.Count, "B"].End(Excel.XlDirection.xlUp).Row;
            int searchEnd = Math.Max(startRow + 1, Math.Min(Math.Max(lastA, lastB) + 20, startRow + 5000));

            if (searchEnd < startRow) return startRow + 1;

            object[,] blockA = ws.Range[ws.Cells[startRow, 1], ws.Cells[searchEnd, 1]].Value2 as object[,];
            object[,] blockB = ws.Range[ws.Cells[startRow, 2], ws.Cells[searchEnd, 2]].Value2 as object[,];

            int count = searchEnd - startRow + 1;
            for (int i = 1; i <= count; i++)
            {
                string colA = blockA != null && blockA[i, 1] != null ? blockA[i, 1].ToString().Trim() : "";
                string colB = blockB != null && blockB[i, 1] != null ? blockB[i, 1].ToString().Trim() : "";

                if (colA.StartsWith("Ghi chú", StringComparison.OrdinalIgnoreCase) ||
                    colB.StartsWith("Ghi chú", StringComparison.OrdinalIgnoreCase) ||
                    colB.IndexOf("BLĐ CÔNG TY", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    colB.IndexOf("Người lập", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return startRow + i - 1;
                }
            }

            return Math.Max(startRow + 1, Math.Max(lastA, lastB) + 1);
        }

        private static string QuoteSheetName(string name)
        {
            if (string.IsNullOrEmpty(name)) return name;
            return $"'{name.Replace("'", "''")}'";
        }

        private static string GetColumnLetter(int colNumber)
        {
            int dividend = colNumber;
            string columnName = string.Empty;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar(65 + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }
            return columnName;
        }

        private static double ParseNumberToken(string token)
        {
            if (string.IsNullOrEmpty(token)) return double.MaxValue;
            string normalized = token.Replace(',', '.');
            if (double.TryParse(normalized, System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out double val))
            {
                return val;
            }
            return double.MaxValue;
        }

        public static int CompareNatural(string a, string b)
        {
            if (ReferenceEquals(a, b)) return 0;
            if (a == null) return -1;
            if (b == null) return 1;

            var tokensA = Regex.Matches(a, @"\d+(?:[.,]\d+)?|[^\d.,]+|\S");
            var tokensB = Regex.Matches(b, @"\d+(?:[.,]\d+)?|[^\d.,]+|\S");

            int count = Math.Min(tokensA.Count, tokensB.Count);
            for (int i = 0; i < count; i++)
            {
                string ta = tokensA[i].Value;
                string tb = tokensB[i].Value;

                bool numA = Regex.IsMatch(ta, @"^\d+(?:[.,]\d+)?$");
                bool numB = Regex.IsMatch(tb, @"^\d+(?:[.,]\d+)?$");

                if (numA && numB)
                {
                    double va = ParseNumberToken(ta);
                    double vb = ParseNumberToken(tb);
                    int cmpNum = va.CompareTo(vb);
                    if (cmpNum != 0) return cmpNum;

                    int cmpLen = ta.Length.CompareTo(tb.Length);
                    if (cmpLen != 0) return cmpLen;
                }
                else
                {
                    int cmpText = string.Compare(ta, tb, StringComparison.CurrentCultureIgnoreCase);
                    if (cmpText != 0) return cmpText;
                }
            }

            return tokensA.Count.CompareTo(tokensB.Count);
        }

        public static List<string> SortItems(
            IEnumerable<string> source,
            int sortMode,
            IList<string> priorityClusters,
            bool showAndSortUnlistedGroup = true)
        {
            List<string> list = source.ToList();

            if (sortMode == 0)
            {
                return list
                    .Select(name =>
                    {
                        bool isUnlisted;
                        int rank = GetPriorityRank(name, priorityClusters, showAndSortUnlistedGroup, out isUnlisted);
                        string clusterKey = isUnlisted ? UnlistedClusterLabel : ExtractClusterPrefix(name);
                        return new
                        {
                            Name = name,
                            Rank = rank,
                            Cluster = clusterKey
                        };
                    })
                    .OrderBy(x => x.Rank)
                    .ThenBy(x => x.Cluster, StringComparer.CurrentCultureIgnoreCase)
                    .ThenBy(x => x.Name, Comparer<string>.Create(CompareNatural))
                    .Select(x => x.Name)
                    .ToList();
            }

            if (sortMode == 2)
                return list.OrderBy(x => x, Comparer<string>.Create(CompareNatural)).ToList();

            if (sortMode == 3)
                return list.OrderByDescending(x => x, Comparer<string>.Create(CompareNatural)).ToList();

            return list;
        }

        private static Excel.Worksheet FindSheet(Excel.Workbook wb, string sheetName)
        {
            if (wb == null) return null;
            foreach (Excel.Worksheet sh in wb.Sheets)
            {
                bool match = string.Equals(sh.Name.Trim(), sheetName.Trim(), StringComparison.OrdinalIgnoreCase);
                if (match) return sh;
                ReleaseCom(sh);
            }
            return null;
        }

        public static void ReleaseCom(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try { Marshal.ReleaseComObject(obj); } catch { }
            }
        }
    }
}