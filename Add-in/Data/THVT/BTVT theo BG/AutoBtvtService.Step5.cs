using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016.data
{
    public static partial class AutoBtvtService
    {
        public class Step5RowData
        {
            public int DestRow { get; set; }
            public double SlSanPham { get; set; }
            public double DkOng { get; set; }
            public double DayOng { get; set; }
            public double DaiOng { get; set; }
            public double DaiTruc { get; set; }
            public string TenOng { get; set; } = "";
            public double DkTruc { get; set; }
            public double SlDiaCaoSu1 { get; set; }
            public double SlDiaCaoSu2 { get; set; }
        }

        public static Step5RowData BuildDefaultStep5Data(QuoteItem item)
        {
            return BuildDefaultStep5Data(item, new AutoBtvtSettings());
        }

        public static Step5RowData BuildDefaultStep5Data(QuoteItem item, AutoBtvtSettings s)
        {
            if (s == null) s = new AutoBtvtSettings();

            var d = new Step5RowData
            {
                SlSanPham = 1,
                DkOng = 88.3,
                DayOng = 3.0,
                DaiOng = 240,
                DkTruc = 20,
                SlDiaCaoSu1 = 0,
                SlDiaCaoSu2 = 0
            };

            if (item == null)
            {
                d.DaiTruc = d.DaiOng + s.Step5TrucAdd;
                return d;
            }

            var m = Regex.Match(item.Name ?? "", @"Ø\s*(\d+(?:[.,]\d+)?)\s*\*\s*(\d+(?:[.,]\d+)?)");
            if (m.Success)
            {
                double od = ParseDouble(m.Groups[1].Value);
                double dai = ParseDouble(m.Groups[2].Value);
                d.DkOng = Math.Abs(od - 89) < 1 ? 88.3 : od;
                d.DaiOng = dai;
                d.DayOng = od >= 130 ? 3.8 : 3.0;
            }

            if (!string.IsNullOrEmpty(item.RollerSize))
            {
                var ms = Regex.Match(item.RollerSize, @"\d+");
                if (ms.Success && int.TryParse(ms.Value, out int dk)) d.DkTruc = dk;
            }

            d.TenOng = $"D{FormatNum(d.DkOng)} x {FormatNum(d.DayOng)}";
            d.DaiTruc = d.DaiOng + s.Step5TrucAdd;
            return d;
        }

        public static Step5RowData BuildStep5DataFromSource(
            Excel.Worksheet wsQuote, QuoteItem item, AutoBtvtSettings s)
        {
            if (s == null) s = new AutoBtvtSettings();
            var d = BuildDefaultStep5Data(item, s);
            if (wsQuote == null || item == null) return d;

            try
            {
                d.SlSanPham = GetDouble(wsQuote, item.RowIndex, s.Step5SrcSlCol, d.SlSanPham);
                d.DaiOng = GetDouble(wsQuote, item.RowIndex, s.Step5SrcDaiOngCol, d.DaiOng);

                string ten = GetString(wsQuote, item.RowIndex, s.Step5SrcTenOngCol);
                if (!string.IsNullOrWhiteSpace(ten))
                {
                    d.TenOng = ten;
                    ParseFromPipeName(ten, ref d);
                }
                else
                {
                    d.TenOng = $"D{FormatNum(d.DkOng)} x {FormatNum(d.DayOng)}";
                }

                double dt = GetDouble(wsQuote, item.RowIndex, s.Step5SrcDaiTrucCol, 0);
                d.DaiTruc = dt > 0 ? dt : d.DaiOng + s.Step5TrucAdd;

                // Đĩa cao su: đọc CẢ 2 cột nguồn độc lập
                d.SlDiaCaoSu1 = GetDouble(wsQuote, item.RowIndex, s.Step6SrcDiaCaoSuCol1, 0);
                d.SlDiaCaoSu2 = GetDouble(wsQuote, item.RowIndex, s.Step6SrcDiaCaoSuCol2, 0);
            }
            catch { }
            return d;
        }

        private static void ParseFromPipeName(string tenOng, ref Step5RowData d)
        {
            try
            {
                var m = Regex.Match(tenOng ?? "", @"D?\s*(\d+(?:[.,]\d+)?)\s*[xX\*]\s*(\d+(?:[.,]\d+)?)");
                if (m.Success)
                {
                    double dk = ParseDouble(m.Groups[1].Value);
                    double day = ParseDouble(m.Groups[2].Value);
                    if (dk > 0) d.DkOng = dk;
                    if (day > 0) d.DayOng = day;
                }
            }
            catch { }
        }

        private static double GetDouble(Excel.Worksheet ws, int row, string col, double def)
        {
            if (string.IsNullOrWhiteSpace(col)) return def;
            try
            {
                double v = ParseDouble(CellStr(ws, row, ColIndexFromLetter(col)));
                return v > 0 ? v : def;
            }
            catch { return def; }
        }

        private static string GetString(Excel.Worksheet ws, int row, string col)
        {
            if (string.IsNullOrWhiteSpace(col)) return "";
            try { return CellStr(ws, row, ColIndexFromLetter(col)); }
            catch { return ""; }
        }

        // ===== So khớp từ khóa không phân biệt dấu cách =====
        private static int MatchScore(string text, List<string> keywords)
        {
            if (string.IsNullOrEmpty(text) || keywords == null) return 0;
            string normText = NormalizeForMatch(text);
            if (normText.Length == 0) return 0;

            int best = 0;
            foreach (var k in keywords)
            {
                if (string.IsNullOrWhiteSpace(k)) continue;
                string normKw = NormalizeForMatch(k);
                if (normKw.Length == 0) continue;

                if (normText.Contains(normKw) && normKw.Length > best)
                    best = normKw.Length;
            }
            return best;
        }

        // ===== Ghi dữ liệu Bước 5 =====
        public static int FillStep5NewData(
            Excel.Worksheet dstWs,
            List<QuoteItem> items,
            List<Step5RowData> dataList,
            AutoBtvtSettings s)
        {
            if (dstWs == null || items == null) return 0;
            if (s == null) s = new AutoBtvtSettings();

            int filled = 0;

            int colSl = ColIndexFromLetter(s.Step5DestSlCol);
            int colIndexNm = ColIndexFromLetter(s.Step5DestIndexNameCol);

            int colPipeName = ColIndexFromLetter(s.Step5DestPipeNameCol);
            int colPipeLen = ColIndexFromLetter(s.Step5DestPipeLenCol);
            int colShaftLen = ColIndexFromLetter(s.Step5DestShaftLenCol);
            int colRubSl = ColIndexFromLetter(s.Step5DestRubberSlCol);

            for (int idx = 0; idx < items.Count; idx++)
            {
                var item = items[idx];
                int rHead = (dataList != null && idx < dataList.Count && dataList[idx].DestRow > 0)
                    ? dataList[idx].DestRow
                    : (item.DestStartRow > 0 ? item.DestStartRow : s.Step5DestStartRow);
                if (rHead <= 0) continue;

                Step5RowData d = (dataList != null && idx < dataList.Count) ? dataList[idx] : null;
                if (d == null) d = BuildDefaultStep5Data(item, s);

                // 1) Đổi tên chỉ mục
                if (s.Step5RenameIndexByItemName)
                {
                    string oldIdx = CellStr(dstWs, rHead, colIndexNm);
                    string itemName = (item.Name ?? "").Trim();
                    string newIdx = (oldIdx.StartsWith("1,", StringComparison.Ordinal) ||
                                     oldIdx.StartsWith("1.", StringComparison.Ordinal))
                        ? "1, " + itemName
                        : itemName;
                    SetCell(dstWs, rHead, colIndexNm, newIdx, true);
                }

                // 2) Ghi cho mọi dòng con
                int rEnd = rHead + Math.Max(1, item.BtvtBlockRowCount) - 1;
                string pipeSuffix = BuildPipeSuffix(d);
                double daiTruc = d.DaiTruc > 0 ? d.DaiTruc : d.DaiOng + s.Step5TrucAdd;

                for (int r = rHead + 1; r <= rEnd; r++)
                {
                    // SL sản phẩm ghi vào mọi dòng con (dưới chỉ mục)
                    SetCell(dstWs, r, colSl, d.SlSanPham, s.Step5Overwrite);

                    string nameVal = CellStr(dstWs, r, colPipeName);
                    string normName = NormalizeForMatch(nameVal);

                    if (normName.Contains("PIPE"))
                    {
                        SetCell(dstWs, r, colPipeName, "Pipe Ø" + pipeSuffix, true);
                        SetCell(dstWs, r, colPipeLen, d.DaiOng, s.Step5Overwrite);
                        continue;
                    }
                    if (normName.Contains("SHAFT"))
                    {
                        SetCell(dstWs, r, colShaftLen, daiTruc, s.Step5Overwrite);
                        continue;
                    }

                    // Đĩa cao su: so khớp 2 list riêng (đã bỏ dấu cách), ưu tiên chuỗi dài hơn
                    int s1 = MatchScore(nameVal, s.Step6DiaCaoSuList1);
                    int s2 = MatchScore(nameVal, s.Step6DiaCaoSuList2);

                    if (s1 > 0 && s1 >= s2)
                    {
                        SetCell(dstWs, r, colRubSl, d.SlDiaCaoSu1, s.Step5Overwrite);
                        continue;
                    }
                    if (s2 > 0)
                    {
                        SetCell(dstWs, r, colRubSl, d.SlDiaCaoSu2, s.Step5Overwrite);
                        continue;
                    }
                }

                filled++;
            }
            return filled;
        }

        private static string BuildPipeSuffix(Step5RowData d)
        {
            string ten = (d.TenOng ?? "").Trim();
            if (string.IsNullOrEmpty(ten))
                ten = $"D{FormatNum(d.DkOng)} x {FormatNum(d.DayOng)}";

            if (ten.StartsWith("D", StringComparison.OrdinalIgnoreCase))
                ten = ten.Substring(1);
            ten = ten.Replace(" ", "");
            ten = ten.Replace("X", "x");
            return ten;
        }

        private static string FormatNum(double v)
        {
            if (Math.Abs(v - Math.Round(v)) < 1e-6) return ((int)Math.Round(v)).ToString();
            return v.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture).Replace('.', ',');
        }

        private static void SetCell(Excel.Worksheet ws, int r, int c, object val, bool overwrite)
        {
            try
            {
                if (c < 1) return;
                if (!overwrite)
                {
                    object old = ws.Cells[r, c].Value2;
                    if (old != null && !string.IsNullOrWhiteSpace(old.ToString())) return;
                }
                ws.Cells[r, c].Value2 = val;
            }
            catch { }
        }

        private static double ParseDouble(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return 0;
            double.TryParse(s.Replace(",", "."), System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out double v);
            return v;
        }
    }
}