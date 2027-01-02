using System;
using System.Collections.Generic;

namespace ExcelTool2016.data
{
    [Serializable]
    public class AutoBtvtSettings
    {
        // 1a/1b
        public string QuoteStartCell { get; set; } = "B9";
        public string QuoteEndCol { get; set; } = "AY";
        public string QuoteNameCol { get; set; } = "B";
        public string QuoteSealTypeCol { get; set; } = "AG";
        public string QuoteEndCapCol { get; set; } = "AI";
        public string QuoteBearingCol { get; set; } = "AE";

        public int MaxEmptyRows { get; set; } = 2;
        public List<string> StopKeywords { get; set; } = new List<string>
        {
            "TỔNG", "THUẾ", "BẢNG CHỮ", "GHI CHÚ", "CỘNG",
            "THÀNH TIỀN", "ĐƠN GIÁ", "KÍNH GỬI"
        };

        public List<string> RollerSheets { get; set; } = new List<string>();

        public string ClassifyCol1 { get; set; } = "AS";
        public string ClassifyCol2 { get; set; } = "AN";
        public string FormulaCol { get; set; } = "AH";

        public string EndCapPattern1 { get; set; } = "contact";
        public string EndCapPattern2 { get; set; } = "TK";
        public string BearingPrefix62 { get; set; } = "62";
        public string BearingPrefix63 { get; set; } = "63";

        public string BtvtIndexCol { get; set; } = "A";
        public int BtvtShiftCols { get; set; } = 1;
        public string BtvtBlockEndCol { get; set; } = "I";

        // ===== 2 / 2c =====
        // BtvtFilePath: luôn trỏ file trong thư mục nội bộ Add-in
        public string BtvtFilePath { get; set; } = "";
        // DestFilePath: bắt buộc là file riêng, khác file báo giá
        public string DestFilePath { get; set; } = "";
        public string DestSheetName { get; set; } = "THCL";
        public string DestStartCell { get; set; } = "A1";

        public bool SkipGroupHeader { get; set; } = false;
        public bool KeepFormulas { get; set; } = true;
        public bool CopyFallbackMissing { get; set; } = true;
        public bool AutoSave { get; set; } = true;

        // ===== BƯỚC 5: Nguồn =====
        public string Step5SrcSlCol { get; set; } = "";
        public string Step5SrcDaiOngCol { get; set; } = "";
        public string Step5SrcDaiTrucCol { get; set; } = "";
        public string Step5SrcTenOngCol { get; set; } = "";

        // ===== BƯỚC 6: 2 nguồn đĩa cao su =====
        public string Step6SrcDiaCaoSuCol1 { get; set; } = "";
        public string Step6SrcDiaCaoSuCol2 { get; set; } = "";

        // ===== 2 LIST TỪ KHÓA NHẬN DIỆN DÒNG ĐÍCH =====
        public List<string> Step6DiaCaoSuList1 { get; set; } = new List<string>
        {
            "Đĩa cao su IMR", "Đĩa cao su RR", "ĐĩacaosuIMR", "ĐĩacaosuRR",
            "Rubber Disc IMR", "Rubber Disc RR",
            "DCS IMR", "DCS RR"
        };
        public List<string> Step6DiaCaoSuList2 { get; set; } = new List<string>
        {
            "Đĩa cao su RRR", "Đĩa cao su IS", "ĐĩacaosuRRR", "ĐĩacaosuIS",
            "Rubber Disc RRR", "Rubber Disc IS",
            "DCS RRR", "DCS IS"
        };

        // ===== BƯỚC 5: Đích cột SL sản phẩm =====
        public string Step5DestSlCol { get; set; } = "D";

        // ===== Đổi tên chỉ mục =====
        public bool Step5RenameIndexByItemName { get; set; } = true;
        public string Step5DestIndexNameCol { get; set; } = "A";

        // ===== BƯỚC 5: Đích dòng Pipe / Shaft / Rubber =====
        public string Step5DestPipeNameCol { get; set; } = "B";
        public string Step5DestPipeLenCol { get; set; } = "E";
        public string Step5DestShaftLenCol { get; set; } = "E";
        public string Step5DestRubberSlCol { get; set; } = "E";

        // ===== Tùy chọn =====
        public int Step5DestStartRow { get; set; } = 0;
        public double Step5TrucAdd { get; set; } = 32;
        public bool Step5Overwrite { get; set; } = true;
    }

    public class QuoteItem
    {
        public int RowIndex { get; set; }
        public string Name { get; set; }
        public string SealType { get; set; }
        public string EndCap { get; set; }
        public string Bearing { get; set; }
        public string Formula { get; set; }
        public string ClassifyCol1Val { get; set; }
        public string ClassifyCol2Val { get; set; }
        public string RollerSheet { get; set; }
        public string EndCapType { get; set; }
        public string BearingGroup { get; set; }
        public string BearingCode { get; set; }
        public string RollerSize { get; set; }

        public int BtvtIndexRow { get; set; } = -1;
        public int BtvtBlockStartRow { get; set; } = -1;
        public int BtvtBlockEndRow { get; set; } = -1;
        public int BtvtBlockEndCol { get; set; } = 9;
        public int DestStartRow { get; set; } = -1;

        public int BtvtBlockRowCount => (BtvtBlockStartRow > 0 && BtvtBlockEndRow >= BtvtBlockStartRow)
            ? (BtvtBlockEndRow - BtvtBlockStartRow + 1) : 0;

        public bool IsSelected { get; set; } = true;
        public string ErrorMessage { get; set; }
        public bool IsValid => string.IsNullOrEmpty(ErrorMessage);
        public bool IsMissingData { get; set; }
    }

    public class BtvtBlock
    {
        public string SheetName { get; set; }
        public int IndexRow { get; set; }
        public int StartRow { get; set; }
        public int EndRow { get; set; }
        public int EndCol { get; set; } = 9;
        public int RowCount => (EndRow >= StartRow && StartRow > 0) ? (EndRow - StartRow + 1) : 0;
    }

    public class AutoBtvtApplyResult
    {
        public int CopiedBlocks { get; set; }
        public int CopiedRows { get; set; }
        public int CopiedTemplateBlocks { get; set; }
        public int SkippedItems { get; set; }
        public List<string> Errors { get; set; } = new List<string>();
        public List<string> TemplateItems { get; set; } = new List<string>();
    }
}