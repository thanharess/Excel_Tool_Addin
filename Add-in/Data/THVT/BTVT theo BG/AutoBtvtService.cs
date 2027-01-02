using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    public static partial class AutoBtvtService
    {
        // ================= SETTINGS =================
        public static AutoBtvtSettings LoadSettings()
        {
            AutoBtvtSettings settings = null;
            try
            {
                string path = GetSettingsPath();
                if (File.Exists(path))
                {
                    var ser = new XmlSerializer(typeof(AutoBtvtSettings));
                    using (var fs = File.OpenRead(path))
                        settings = (AutoBtvtSettings)ser.Deserialize(fs);
                }
            }
            catch { }

            if (settings == null) settings = new AutoBtvtSettings();

            // ===== Migration: nếu BtvtFilePath trỏ file ngoài → copy vào thư mục nội bộ =====
            try
            {
                if (!string.IsNullOrWhiteSpace(settings.BtvtFilePath) &&
                    File.Exists(settings.BtvtFilePath) &&
                    !IsInsideBtvtTemplateFolder(settings.BtvtFilePath))
                {
                    string local = InstallBtvtTemplate(settings.BtvtFilePath);
                    if (!string.IsNullOrEmpty(local))
                    {
                        settings.BtvtFilePath = local;
                        SaveSettings(settings);
                    }
                }
            }
            catch { }

            return settings;
        }

        public static void SaveSettings(AutoBtvtSettings s)
        {
            try
            {
                string path = GetSettingsPath();
                var ser = new XmlSerializer(typeof(AutoBtvtSettings));
                using (var fs = File.Create(path))
                    ser.Serialize(fs, s);
            }
            catch { }
        }

        private static string GetSettingsPath()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "ExcelTool2016");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "AutoBtvtSettings.xml");
        }

        // ================= BTVT TEMPLATE STORAGE =================
        public static string GetBtvtTemplateFolder()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "ExcelTool2016", "BTVT");
            Directory.CreateDirectory(dir);
            return dir;
        }

        public static bool IsInsideBtvtTemplateFolder(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return false;
            try
            {
                string folder = Path.GetFullPath(GetBtvtTemplateFolder()) + Path.DirectorySeparatorChar;
                string full = Path.GetFullPath(path);
                return full.StartsWith(folder, StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        /// <summary>
        /// Copy file BTVT từ srcPath vào thư mục nội bộ Add-in.
        /// Xoá các file cũ khác trong folder. Trả về đường dẫn file nội bộ.
        /// </summary>
        public static string InstallBtvtTemplate(string srcPath)
        {
            if (string.IsNullOrWhiteSpace(srcPath) || !File.Exists(srcPath)) return "";
            try
            {
                string folder = GetBtvtTemplateFolder();
                string fileName = Path.GetFileName(srcPath);
                if (string.IsNullOrWhiteSpace(fileName)) fileName = "BTVT_Template.xlsx";
                string targetPath = Path.Combine(folder, fileName);

                // Nếu trùng chính file nội bộ hiện có → không cần copy
                if (string.Equals(Path.GetFullPath(srcPath), Path.GetFullPath(targetPath),
                                  StringComparison.OrdinalIgnoreCase))
                    return targetPath;

                // Xoá các file cũ khác trong thư mục nội bộ
                foreach (string old in Directory.GetFiles(folder))
                {
                    try
                    {
                        if (!string.Equals(old, targetPath, StringComparison.OrdinalIgnoreCase))
                            File.Delete(old);
                    }
                    catch { }
                }

                File.Copy(srcPath, targetPath, true);
                return targetPath;
            }
            catch { return ""; }
        }

        // ================= COM / COL HELPERS =================
        public static void ReleaseCom(object o)
        {
            try { if (o != null) Marshal.FinalReleaseComObject(o); } catch { }
        }

        public static string SanitizeCol(string col, string def)
        {
            if (string.IsNullOrWhiteSpace(col)) return def;
            col = col.Trim().Replace("$", "").ToUpperInvariant();
            foreach (char c in col)
                if (c < 'A' || c > 'Z') return def;
            return col;
        }

        public static string ColLetterFromIndex(int colIdx)
        {
            string s = "";
            while (colIdx > 0)
            {
                int m = (colIdx - 1) % 26;
                s = (char)('A' + m) + s;
                colIdx = (colIdx - 1) / 26;
            }
            return s;
        }

        public static int ColIndexFromLetter(string col)
        {
            if (string.IsNullOrWhiteSpace(col)) return 1;
            col = col.Trim().ToUpperInvariant();
            int result = 0;
            foreach (char c in col)
            {
                if (c < 'A' || c > 'Z') return 1;
                result = result * 26 + (c - 'A' + 1);
            }
            return result;
        }

        public static string CellStr(Excel.Worksheet ws, int row, int col)
        {
            try
            {
                object v = ws.Cells[row, col].Value2;
                return (v?.ToString() ?? "").Trim();
            }
            catch { return ""; }
        }

        // ================= NORMALIZE =================
        public static string NormalizeForMatch(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            var sb = new StringBuilder(text.Length);
            foreach (char c in text.ToUpperInvariant())
            {
                if (char.IsWhiteSpace(c)) continue;
                if (c == ',' || c == '.' || c == '-' || c == '_' ||
                    c == '/' || c == '\\' || c == ';' || c == ':' ||
                    c == '(' || c == ')' || c == '*' || c == '+' ||
                    c == 'Ø' || c == 'ø' || c == 'Φ' || c == 'φ')
                    continue;
                sb.Append(c);
            }
            return sb.ToString();
        }

        // ================= BƯỚC 1: AUTO-DETECT =================
        public static bool AutoDetectQuoteColumns(Excel.Worksheet ws, AutoBtvtSettings s)
        {
            if (ws == null) return false;
            try
            {
                int maxRow = Math.Min(150, ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1);
                int maxCol = Math.Min(180, ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1);

                string[] nameKw = { "quy cách", "danh mục hàng hóa", "tên vật tư", "tên hàng", "hạng mục" };
                int headerRow = -1, nameCol = -1;

                for (int r = 1; r <= maxRow && headerRow < 0; r++)
                {
                    for (int c = 1; c <= maxCol; c++)
                    {
                        string v = CellStr(ws, r, c).ToLowerInvariant();
                        if (v.Length == 0) continue;
                        if (nameKw.Any(k => v.Contains(k)))
                        {
                            headerRow = r; nameCol = c; break;
                        }
                    }
                }
                if (headerRow < 0 || nameCol < 0) return false;

                int startRow = headerRow + 1;
                while (startRow <= maxRow && string.IsNullOrWhiteSpace(CellStr(ws, startRow, nameCol)))
                    startRow++;
                if (startRow > maxRow) return false;

                int bearingCol = -1, sealCol = -1, endCapCol = -1;
                int classify1 = -1, classify2 = -1, formulaCol = -1;
                int lastHeaderCol = nameCol;

                for (int r = 1; r < startRow; r++)
                {
                    for (int c = nameCol; c <= maxCol; c++)
                    {
                        string v = CellStr(ws, r, c);
                        if (string.IsNullOrWhiteSpace(v)) continue;
                        lastHeaderCol = Math.Max(lastHeaderCol, c);

                        string low = v.ToLowerInvariant();
                        if (bearingCol < 0 && (low.Contains("mã vòng") || low.Contains("vòng bi")))
                            bearingCol = c;
                        if (sealCol < 0 && (low.Contains("kiểu") || low.Contains("cụm làm kín")))
                            sealCol = c;
                        if (endCapCol < 0 && (low.Contains("end cap") || low.Contains("endcap")))
                            endCapCol = c;
                        if (classify1 < 0 && (low.Contains("bi con lăn") || low.Contains("bi đũa") || low.Contains("roller")))
                            classify1 = c;
                        if (classify2 < 0 && (low.Contains("bi đỡ côn") || low.Contains("côn")))
                            classify2 = c;
                    }
                }

                for (int c = nameCol; c <= maxCol; c++)
                {
                    string raw = CellStr(ws, startRow, c);
                    string up = raw.ToUpperInvariant();
                    if (raw.Length > 0) lastHeaderCol = Math.Max(lastHeaderCol, c);

                    if (bearingCol < 0 && (up.Contains("ZZ") || up.Contains("LFD") ||
                                           Regex.IsMatch(up, @"\b6[23]\d{2}\b")))
                        bearingCol = c;

                    if (sealCol < 0 && (up.Contains("CONTACT") || up.Contains("TK III") || up.Contains("TKIII")))
                        sealCol = c;

                    if (endCapCol < 0 && (up.StartsWith("ECO") || up.StartsWith("EC TK") || up.Contains("BEARING")))
                        endCapCol = c;

                    if (classify1 < 0 && (up.StartsWith("RR") || up.StartsWith("IMR") || up.StartsWith("IS OF")))
                        classify1 = c;

                    if (classify2 < 0 && up.StartsWith("RRR"))
                        classify2 = c;

                    try
                    {
                        string f = ws.Cells[startRow, c].Formula?.ToString() ?? "";
                        if (formulaCol < 0 && f.IndexOf("VLOOKUP", StringComparison.OrdinalIgnoreCase) >= 0)
                            formulaCol = c;
                        if (f.Length > 0) lastHeaderCol = Math.Max(lastHeaderCol, c);
                    }
                    catch { }
                }

                if (sealCol == bearingCol) sealCol = -1;
                if (endCapCol == bearingCol || endCapCol == sealCol) endCapCol = -1;

                if (bearingCol < 0) bearingCol = ColIndexFromLetter("AD");
                if (sealCol < 0) sealCol = ColIndexFromLetter("AE");
                if (endCapCol < 0) endCapCol = ColIndexFromLetter("AG");
                if (classify1 < 0) classify1 = ColIndexFromLetter("AS");
                if (classify2 < 0) classify2 = ColIndexFromLetter("AN");
                if (formulaCol < 0) formulaCol = ColIndexFromLetter("AH");

                s.QuoteNameCol = ColLetterFromIndex(nameCol);
                s.QuoteStartCell = s.QuoteNameCol + startRow;
                s.QuoteBearingCol = ColLetterFromIndex(bearingCol);
                s.QuoteSealTypeCol = ColLetterFromIndex(sealCol);
                s.QuoteEndCapCol = ColLetterFromIndex(endCapCol);
                s.ClassifyCol1 = ColLetterFromIndex(classify1);
                s.ClassifyCol2 = ColLetterFromIndex(classify2);
                s.FormulaCol = ColLetterFromIndex(formulaCol);

                int endCol = Math.Max(lastHeaderCol, Math.Max(bearingCol,
                             Math.Max(sealCol, Math.Max(endCapCol, Math.Max(classify1, Math.Max(classify2, formulaCol))))));
                s.QuoteEndCol = ColLetterFromIndex(endCol);
                return true;
            }
            catch { return false; }
        }

        public static bool AutoDetectQuoteTable(Excel.Worksheet ws, AutoBtvtSettings s)
        {
            return AutoDetectQuoteColumns(ws, s);
        }

        // ================= BƯỚC 1a =================
        public static bool IsFooterRow(string name)
        {
            return IsStopKeyword(name, new AutoBtvtSettings());
        }

        public static bool IsStopKeyword(string name, AutoBtvtSettings s)
        {
            if (string.IsNullOrWhiteSpace(name)) return true;
            string t = name.Trim().ToUpperInvariant();
            if (s.StopKeywords != null)
            {
                foreach (var k in s.StopKeywords)
                    if (!string.IsNullOrWhiteSpace(k) && t.Contains(k.Trim().ToUpperInvariant()))
                        return true;
            }
            return false;
        }

        public static List<QuoteItem> DetectQuoteItems(Excel.Worksheet ws, AutoBtvtSettings s)
        {
            var items = new List<QuoteItem>();
            if (ws == null) return items;

            if (string.IsNullOrWhiteSpace(s.QuoteStartCell))
                AutoDetectQuoteColumns(ws, s);

            int startRow = 1, nameCol = ColIndexFromLetter(s.QuoteNameCol);

            try
            {
                Excel.Range startCell = ws.Range[s.QuoteStartCell];
                startRow = startCell.Row;
                nameCol = startCell.Column;
                ReleaseCom(startCell);
            }
            catch { }

            if (string.IsNullOrWhiteSpace(CellStr(ws, startRow, nameCol)))
            {
                if (AutoDetectQuoteColumns(ws, s))
                {
                    try
                    {
                        Excel.Range c = ws.Range[s.QuoteStartCell];
                        startRow = c.Row;
                        nameCol = c.Column;
                        ReleaseCom(c);
                    }
                    catch { return items; }
                }
            }

            int maxRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1;
            int maxEmpty = Math.Max(1, s.MaxEmptyRows);
            int emptyStreak = 0;

            for (int r = startRow; r <= maxRow; r++)
            {
                string name = CellStr(ws, r, nameCol);

                if (string.IsNullOrEmpty(name))
                {
                    emptyStreak++;
                    if (emptyStreak >= maxEmpty) break;
                    continue;
                }

                if (IsStopKeyword(name, s)) break;
                emptyStreak = 0;

                if (s.SkipGroupHeader &&
                    Regex.IsMatch(name, @"^\d+\s*[,\.]\s*Con\s+lăn", RegexOptions.IgnoreCase))
                    continue;

                items.Add(new QuoteItem
                {
                    RowIndex = r,
                    Name = name,
                    IsSelected = false
                });
            }
            return items;
        }

        public static List<string> GetSheetNames(Excel.Application app, string filePath)
        {
            var list = new List<string>();
            Excel.Workbook wb = null;
            bool opened = false;
            try
            {
                if (!string.IsNullOrWhiteSpace(filePath) && File.Exists(filePath))
                {
                    // Nếu đã mở sẵn → dùng luôn
                    foreach (Excel.Workbook w in app.Workbooks)
                        if (string.Equals(w.FullName, filePath, StringComparison.OrdinalIgnoreCase))
                        { wb = w; break; }

                    if (wb == null)
                    {
                        // Mở ẩn để không nhấp nháy
                        bool oldScreen = app.ScreenUpdating;
                        bool oldAlerts = app.DisplayAlerts;
                        app.ScreenUpdating = false;
                        app.DisplayAlerts = false;
                        try
                        {
                            wb = app.Workbooks.Open(filePath, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
                            opened = true;

                            try
                            {
                                foreach (Excel.Window win in wb.Windows)
                                    win.Visible = false;
                            }
                            catch { }

                            // Đưa ActiveWorkbook về file gốc (nếu có)
                            try
                            {
                                if (app.ActiveWorkbook == null || app.ActiveWorkbook == wb)
                                {
                                    // Không làm gì đặc biệt — Excel sẽ tự chọn file khác
                                }
                            }
                            catch { }
                        }
                        finally
                        {
                            app.ScreenUpdating = oldScreen;
                            app.DisplayAlerts = oldAlerts;
                        }
                    }
                }
                else wb = app.ActiveWorkbook;

                if (wb != null)
                    foreach (Excel.Worksheet ws in wb.Worksheets)
                        list.Add(ws.Name);
            }
            catch { }
            finally
            {
                if (opened && wb != null) { try { wb.Close(false); } catch { } }
            }
            return list;
        }

        // ================= ĐỌC DỮ LIỆU 3b/3c =================
        public static void LoadQuoteRowData(Excel.Worksheet ws, QuoteItem item, AutoBtvtSettings s)
        {
            if (ws == null || item == null) return;
            try
            {
                item.ClassifyCol1Val = CellStr(ws, item.RowIndex, ColIndexFromLetter(s.ClassifyCol1));
                item.ClassifyCol2Val = CellStr(ws, item.RowIndex, ColIndexFromLetter(s.ClassifyCol2));
                item.EndCap = CellStr(ws, item.RowIndex, ColIndexFromLetter(s.QuoteEndCapCol));
                item.Bearing = CellStr(ws, item.RowIndex, ColIndexFromLetter(s.QuoteBearingCol));

                if (!string.Equals(s.QuoteSealTypeCol, s.QuoteBearingCol, StringComparison.OrdinalIgnoreCase))
                    item.SealType = CellStr(ws, item.RowIndex, ColIndexFromLetter(s.QuoteSealTypeCol));
                else
                    item.SealType = "";

                try
                {
                    Excel.Range fCell = ws.Cells[item.RowIndex, ColIndexFromLetter(s.FormulaCol)];
                    item.Formula = (fCell.Formula?.ToString() ?? "").Trim();
                    ReleaseCom(fCell);
                }
                catch { item.Formula = ""; }

                if (item.Formula.IndexOf("VLOOKUP", StringComparison.OrdinalIgnoreCase) < 0)
                    ScanRowForFormulaAndKeywords(ws, item, s);

                item.BearingCode = ExtractBearingCode(item.Bearing);
                item.RollerSize = ExtractRollerSize(item.Name, item.BearingCode);
            }
            catch { }
        }

        private static void ScanRowForFormulaAndKeywords(Excel.Worksheet ws, QuoteItem item, AutoBtvtSettings s)
        {
            try
            {
                int maxCol = Math.Max(60, ColIndexFromLetter(s.QuoteEndCol) + 15);
                int maxColWs = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1;
                if (maxCol > maxColWs) maxCol = maxColWs;

                for (int c = 1; c <= maxCol; c++)
                {
                    try
                    {
                        Excel.Range cell = ws.Cells[item.RowIndex, c];
                        string formula = cell.Formula?.ToString() ?? "";
                        if (formula.IndexOf("VLOOKUP", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            item.Formula = formula;
                            ReleaseCom(cell);
                            break;
                        }
                        ReleaseCom(cell);
                    }
                    catch { }
                }
            }
            catch { }
        }

        // ================= 3b: PHÂN LOẠI CON LĂN =================
        public static string ClassifyRoller(QuoteItem item)
        {
            if (item == null) return "";

            string v1 = NormalizeForMatch(item.ClassifyCol1Val ?? "");
            string v2 = NormalizeForMatch(item.ClassifyCol2Val ?? "");
            string f = item.Formula ?? "";
            string fNorm = NormalizeForMatch(f);
            string name = (item.Name ?? "").ToUpperInvariant();

            if (v1.StartsWith("IMR")) return "IM Roller";

            bool hasRROf = v1.StartsWith("RROF");
            bool hasIsOf = v1.StartsWith("ISOF");
            bool hasRR = v1.StartsWith("RR") && !hasRROf;

            if (hasRR && v2.StartsWith("RRR") && !v2.StartsWith("RRROF"))
                return "RR-RRR Roller";

            if (hasRROf && v2.StartsWith("RRROF"))
                return "RR-RRR OF Roller";

            if ((hasRROf || hasIsOf) && (v2.Contains("RRROF") || v2.Contains("ISOF")))
                return "RR-IS OF Roller";

            if (hasRROf || hasIsOf) return "RR OF Roller";
            if (hasRR) return "RR Roller";

            if (fNorm.Contains("2VLOOKUP")) return "CR Roller";
            if (fNorm.Contains("1VLOOKUP")) return "Guider Roller";

            if (name.Contains("IMR") || name.Contains("GIẢM CHẤN")) return "IM Roller";
            if (name.Contains("RR OF")) return "RR OF Roller";
            if (name.Contains("RR-RRR") || (name.Contains("RRR") && name.Contains("RR"))) return "RR-RRR Roller";
            if (name.Contains("GUIDER") || name.Contains("CHỈNH HƯỚNG")) return "Guider Roller";
            if (name.Contains("CONICAL")) return "Conical Roller";
            if (name.Contains("BC ROLLER")) return "BC Roller";
            if (name.Contains("IS ROLLER")) return "IS Roller";
            if (name.Contains("RR")) return "RR Roller";

            return "CR Roller";
        }

        // ================= 3c =================
        public static string ClassifyEndCap(QuoteItem item, AutoBtvtSettings s)
        {
            string name = (item.Name ?? "").ToUpperInvariant();
            string seal = (item.SealType ?? "").ToUpperInvariant();
            string endcap = (item.EndCap ?? "").ToUpperInvariant();

            if (name.Contains("TKIII") || name.Contains("TK III")) return "Cụm LK TKIII";
            if (seal.Contains("CONTACT")) return "Cụm LK contact";
            if (seal.Contains("TK III") || seal.Contains("TKIII") || seal.Contains("BEARING"))
                return "Cụm LK TKIII";
            if (endcap.StartsWith("ECO") || endcap.Contains("CONTACT"))
                return "Cụm LK contact";
            if (endcap.Contains("TK") || endcap.Contains("BEARING"))
                return "Cụm LK TKIII";
            return "Cụm LK contact";
        }

        public static string ClassifyBearing(string bearing, AutoBtvtSettings s)
        {
            string code = ExtractBearingCode(bearing);
            if (code.Length >= 2)
            {
                string prefix = code.Substring(0, 2);
                if (prefix == s.BearingPrefix62) return "Vòng bi 62";
                if (prefix == s.BearingPrefix63) return "Vòng bi 63";
            }
            return "";
        }

        public static string ExtractBearingCode(string bearing)
        {
            if (string.IsNullOrWhiteSpace(bearing)) return "";
            var m = Regex.Match(bearing, @"\b(6[23]\d{2})\b", RegexOptions.IgnoreCase);
            if (m.Success) return m.Groups[1].Value;
            var m2 = Regex.Match(bearing, @"(6[23]\d{2})");
            return m2.Success ? m2.Groups[1].Value : "";
        }

        public static string ExtractRollerSize(string name, string bearingCode)
        {
            if (!string.IsNullOrWhiteSpace(name))
            {
                var m = Regex.Match(name, @"d\s*(\d{2})", RegexOptions.IgnoreCase);
                if (m.Success) return "d" + m.Groups[1].Value;
            }
            if (!string.IsNullOrWhiteSpace(bearingCode) && bearingCode.Length >= 2)
            {
                string tail = bearingCode.Substring(bearingCode.Length - 2);
                switch (tail)
                {
                    case "03": return "d17";
                    case "04": return "d20";
                    case "05": return "d25";
                    case "06": return "d30";
                    case "07": return "d35";
                    case "08": return "d40";
                }
            }
            return "";
        }

        public static void ApplyClassification(QuoteItem item, AutoBtvtSettings s)
        {
            if (item == null) return;

            item.RollerSheet = ClassifyRoller(item);
            item.EndCapType = ClassifyEndCap(item, s);
            item.BearingGroup = ClassifyBearing(item.Bearing, s);
            item.BearingCode = ExtractBearingCode(item.Bearing);
            item.RollerSize = ExtractRollerSize(item.Name, item.BearingCode);

            var errs = new List<string>();
            if (string.IsNullOrEmpty(item.RollerSheet)) errs.Add("Thiếu loại con lăn");
            if (string.IsNullOrEmpty(item.EndCapType)) errs.Add("Thiếu EndCap");
            if (string.IsNullOrEmpty(item.BearingGroup)) errs.Add("Thiếu nhóm vòng bi (62/63)");
            if (string.IsNullOrEmpty(item.BearingCode)) errs.Add("Thiếu mã vòng bi");
            if (string.IsNullOrEmpty(item.RollerSize)) errs.Add("Thiếu kích thước con lăn");

            item.ErrorMessage = errs.Count > 0 ? string.Join("; ", errs) : "";
            item.IsMissingData = errs.Count > 0;
        }

        // ================= 3d =================
        public static BtvtBlock FindBtvtBlock_Step3d(Excel.Worksheet btvtWs, QuoteItem item, AutoBtvtSettings s)
        {
            if (btvtWs == null || item == null) return null;
            if (string.IsNullOrEmpty(item.EndCapType) || string.IsNullOrEmpty(item.BearingGroup))
                return null;

            int maxRow = btvtWs.UsedRange.Row + btvtWs.UsedRange.Rows.Count - 1;
            int indexCol = ColIndexFromLetter(s.BtvtIndexCol);
            int scanCol = indexCol + Math.Max(0, s.BtvtShiftCols);
            if (scanCol < 1) scanCol = indexCol + 1;

            try
            {
                int headerEndCapRow = -1;
                for (int r = 1; r <= maxRow; r++)
                {
                    string v = CellStr(btvtWs, r, 1);
                    if (v.IndexOf(item.EndCapType, StringComparison.OrdinalIgnoreCase) >= 0)
                    { headerEndCapRow = r; break; }
                }
                if (headerEndCapRow < 0) return null;

                int headerBearingRow = -1;
                for (int r = headerEndCapRow + 1; r <= maxRow; r++)
                {
                    string v = CellStr(btvtWs, r, 1);
                    if (v.StartsWith("Cụm LK", StringComparison.OrdinalIgnoreCase)) break;
                    if (v.IndexOf(item.BearingGroup, StringComparison.OrdinalIgnoreCase) >= 0)
                    { headerBearingRow = r; break; }
                }
                if (headerBearingRow < 0) return null;

                int indexRow = -1;
                for (int r = headerBearingRow + 1; r <= maxRow; r++)
                {
                    string v = CellStr(btvtWs, r, indexCol);
                    string vOther = indexCol != 1 ? CellStr(btvtWs, r, 1) : "";

                    if (v.StartsWith("Cụm LK", StringComparison.OrdinalIgnoreCase) ||
                        v.StartsWith("Vòng bi", StringComparison.OrdinalIgnoreCase))
                        break;

                    string candidate = !string.IsNullOrWhiteSpace(v) ? v : vOther;
                    if (string.IsNullOrWhiteSpace(candidate)) continue;

                    bool looksLikeIndex = Regex.IsMatch(candidate, @"^\s*1\s*[,\.]", RegexOptions.IgnoreCase) ||
                                          candidate.IndexOf("Con lăn", StringComparison.OrdinalIgnoreCase) >= 0;
                    if (!looksLikeIndex) continue;

                    bool matchCode = !string.IsNullOrEmpty(item.BearingCode) &&
                                     candidate.IndexOf(item.BearingCode, StringComparison.OrdinalIgnoreCase) >= 0;
                    bool matchSize = !string.IsNullOrEmpty(item.RollerSize) &&
                                     candidate.IndexOf(item.RollerSize, StringComparison.OrdinalIgnoreCase) >= 0;

                    if (matchCode || matchSize)
                    {
                        if (matchCode && matchSize) { indexRow = r; break; }
                        if (indexRow < 0) indexRow = r;
                    }
                }
                if (indexRow < 0) return null;

                int lastDataRow = indexRow;
                int maxEmpty = Math.Max(1, s.MaxEmptyRows);
                int emptyStreak = 0;

                for (int r = indexRow + 1; r <= maxRow; r++)
                {
                    string idxVal = CellStr(btvtWs, r, indexCol);
                    if (Regex.IsMatch(idxVal, @"^\s*\d+\s*[,\.]", RegexOptions.IgnoreCase) ||
                        idxVal.IndexOf("Con lăn", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        idxVal.StartsWith("Vòng bi", StringComparison.OrdinalIgnoreCase) ||
                        idxVal.StartsWith("Cụm LK", StringComparison.OrdinalIgnoreCase))
                        break;

                    string scanVal = CellStr(btvtWs, r, scanCol);
                    if (string.IsNullOrWhiteSpace(scanVal))
                    {
                        emptyStreak++;
                        if (emptyStreak >= maxEmpty) break;
                        continue;
                    }
                    emptyStreak = 0;
                    lastDataRow = r;
                }

                return new BtvtBlock
                {
                    SheetName = btvtWs.Name,
                    IndexRow = indexRow,
                    StartRow = indexRow,
                    EndRow = lastDataRow,
                    EndCol = ColIndexFromLetter(s.BtvtBlockEndCol)
                };
            }
            catch { return null; }
        }

        // ================= 2c: File đích luôn là file riêng (NewFile) =================
        public static Excel.Worksheet EnsureDestinationSheet(
            Excel.Application app, Excel.Workbook currentWb, AutoBtvtSettings s)
        {
            Excel.Workbook targetWb = null;
            try
            {
                if (string.IsNullOrWhiteSpace(s.DestFilePath) || !File.Exists(s.DestFilePath))
                    return null;

                foreach (Excel.Workbook wb in app.Workbooks)
                    if (string.Equals(wb.FullName, s.DestFilePath, StringComparison.OrdinalIgnoreCase))
                    { targetWb = wb; break; }
                if (targetWb == null) targetWb = app.Workbooks.Open(s.DestFilePath);

                // File đích phải là file riêng, không được trùng file báo giá đang chạy
                if (currentWb != null &&
                    string.Equals(targetWb.FullName, currentWb.FullName, StringComparison.OrdinalIgnoreCase))
                    return null;

                Excel.Worksheet dst = null;
                try { dst = (Excel.Worksheet)targetWb.Worksheets[s.DestSheetName]; }
                catch { }

                if (dst == null)
                {
                    dst = (Excel.Worksheet)targetWb.Worksheets.Add(
                        Type.Missing, targetWb.Worksheets[targetWb.Worksheets.Count]);
                    dst.Name = s.DestSheetName;
                }
                return dst;
            }
            catch { return null; }
        }

        // ================= 4 + 6 =================
        public static AutoBtvtApplyResult ApplyToDestination(
            Excel.Application app,
            Excel.Workbook quoteWb,
            Excel.Workbook btvtWb,
            Excel.Worksheet dstWs,
            List<QuoteItem> items,
            AutoBtvtSettings s)
        {
            var result = new AutoBtvtApplyResult();
            if (dstWs == null || items == null || items.Count == 0) return result;

            int dstRow = dstWs.Range[s.DestStartCell].Row;
            int dstStartCol = dstWs.Range[s.DestStartCell].Column;

            int maxDestRow = dstWs.UsedRange.Row + dstWs.UsedRange.Rows.Count - 1;
            while (dstRow <= maxDestRow && !string.IsNullOrWhiteSpace(CellStr(dstWs, dstRow, dstStartCol)))
                dstRow++;

            BtvtBlock fallbackBlock = null;

            foreach (var item in items)
            {
                if (!item.IsSelected) continue;

                if (!item.IsValid)
                {
                    if (s.CopyFallbackMissing)
                    {
                        if (fallbackBlock == null)
                            fallbackBlock = FindFallbackTemplateBlock(btvtWb, s, item.RollerSheet);

                        if (fallbackBlock != null)
                        {
                            Excel.Worksheet fbWs = (Excel.Worksheet)btvtWb.Worksheets[fallbackBlock.SheetName];
                            CopyBlock(fbWs, fallbackBlock, dstWs, dstRow, dstStartCol, s);

                            item.BtvtBlockStartRow = fallbackBlock.StartRow;
                            item.BtvtBlockEndRow = fallbackBlock.EndRow;
                            item.BtvtBlockEndCol = fallbackBlock.EndCol;
                            item.DestStartRow = dstRow;

                            dstRow += fallbackBlock.RowCount;
                            result.CopiedTemplateBlocks++;
                            result.CopiedRows += fallbackBlock.RowCount;
                            result.TemplateItems.Add($"{item.Name} -> dòng đích {item.DestStartRow}");
                        }
                        else
                        {
                            result.SkippedItems++;
                            result.Errors.Add($"{item.Name}: không tìm thấy bảng mẫu dự phòng");
                        }
                    }
                    else
                    {
                        result.SkippedItems++;
                        result.Errors.Add($"{item.Name}: bỏ qua (dữ liệu không hợp lệ: {item.ErrorMessage})");
                    }
                    continue;
                }

                Excel.Worksheet btvtWs = null;
                try { btvtWs = (Excel.Worksheet)btvtWb.Worksheets[item.RollerSheet]; }
                catch
                {
                    result.SkippedItems++;
                    result.Errors.Add($"{item.Name}: không có sheet '{item.RollerSheet}'");
                    continue;
                }

                var blk = FindBtvtBlock_Step3d(btvtWs, item, s);
                if (blk == null)
                {
                    result.SkippedItems++;
                    result.Errors.Add($"{item.Name}: không tìm thấy block 3d");
                    continue;
                }

                item.BtvtIndexRow = blk.IndexRow;
                item.BtvtBlockStartRow = blk.StartRow;
                item.BtvtBlockEndRow = blk.EndRow;
                item.BtvtBlockEndCol = blk.EndCol;
                item.DestStartRow = dstRow;

                CopyBlock(btvtWs, blk, dstWs, dstRow, dstStartCol, s);

                dstRow += blk.RowCount;
                result.CopiedBlocks++;
                result.CopiedRows += blk.RowCount;
            }

            return result;
        }

        private static void CopyBlock(
            Excel.Worksheet srcWs, BtvtBlock blk, Excel.Worksheet dstWs,
            int dstRow, int dstStartCol, AutoBtvtSettings s)
        {
            Excel.Range srcRange = null, dstCell = null;
            try
            {
                srcRange = srcWs.Range[
                    srcWs.Cells[blk.StartRow, 1],
                    srcWs.Cells[blk.EndRow, blk.EndCol]];
                dstCell = dstWs.Cells[dstRow, dstStartCol];

                if (s.KeepFormulas)
                    srcRange.Copy(dstCell);
                else
                    dstCell.Value2 = srcRange.Value2;
            }
            catch { }
            finally
            {
                ReleaseCom(srcRange);
                ReleaseCom(dstCell);
            }
        }

        private static BtvtBlock FindFallbackTemplateBlock(
            Excel.Workbook btvtWb, AutoBtvtSettings s, string preferSheet = null)
        {
            try
            {
                var names = new List<string>();
                if (!string.IsNullOrWhiteSpace(preferSheet)) names.Add(preferSheet);
                names.AddRange(new[] { "CR Roller", "CR", "Guider Roller" });

                foreach (Excel.Worksheet ws in btvtWb.Worksheets)
                    if (!names.Contains(ws.Name)) names.Add(ws.Name);

                foreach (string name in names)
                {
                    Excel.Worksheet ws = null;
                    try { ws = (Excel.Worksheet)btvtWb.Worksheets[name]; } catch { }
                    if (ws == null) continue;

                    var blk = FindFirstTemplateBlock(ws, s);
                    if (blk != null) return blk;
                }
            }
            catch { }
            return null;
        }

        private static BtvtBlock FindFirstTemplateBlock(Excel.Worksheet ws, AutoBtvtSettings s)
        {
            int maxRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1;
            int indexCol = ColIndexFromLetter(s.BtvtIndexCol);
            int scanCol = indexCol + Math.Max(1, s.BtvtShiftCols);
            int maxEmpty = Math.Max(1, s.MaxEmptyRows);

            for (int r = 1; r <= maxRow; r++)
            {
                string v = CellStr(ws, r, indexCol);
                if (!Regex.IsMatch(v, @"^\s*1\s*[,\.]", RegexOptions.IgnoreCase))
                    continue;

                int lastRow = r;
                int emptyStreak = 0;

                for (int rr = r + 1; rr <= maxRow; rr++)
                {
                    string idxVal = CellStr(ws, rr, indexCol);
                    if (Regex.IsMatch(idxVal, @"^\s*\d+\s*[,\.]", RegexOptions.IgnoreCase) ||
                        idxVal.StartsWith("Vòng bi", StringComparison.OrdinalIgnoreCase) ||
                        idxVal.StartsWith("Cụm LK", StringComparison.OrdinalIgnoreCase))
                        break;

                    if (string.IsNullOrWhiteSpace(CellStr(ws, rr, scanCol)))
                    {
                        emptyStreak++;
                        if (emptyStreak >= maxEmpty) break;
                        continue;
                    }
                    emptyStreak = 0;
                    lastRow = rr;
                }

                return new BtvtBlock
                {
                    SheetName = ws.Name,
                    IndexRow = r,
                    StartRow = r,
                    EndRow = lastRow,
                    EndCol = ColIndexFromLetter(s.BtvtBlockEndCol)
                };
            }
            return null;
        }

        // ================= HELPERS =================
        public static int GetMaxConfiguredColIndex(AutoBtvtSettings s)
        {
            if (s == null) return 0;
            int max = 0;
            foreach (var col in new[]
            {
                s.QuoteNameCol, s.QuoteSealTypeCol, s.QuoteEndCapCol,
                s.QuoteBearingCol, s.ClassifyCol1, s.ClassifyCol2, s.FormulaCol
            })
                max = Math.Max(max, ColIndexFromLetter(col));
            return max;
        }

        private static void FillQuoteParameters(
            Excel.Worksheet dstWs, int dstRow, BtvtBlock blk, QuoteItem item, AutoBtvtSettings s)
        {
        }
    }
}