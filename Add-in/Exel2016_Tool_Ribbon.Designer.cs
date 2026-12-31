namespace ExcelTool2016
{
    partial class ExcelTool2016_Tool_ribbon : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        private System.ComponentModel.IContainer components = null;

        public ExcelTool2016_Tool_ribbon()
     : base(ExcelTool2016.text.Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        private void InitializeComponent()
        {
            this.tab1 = this.Factory.CreateRibbonTab();
            this.groupText = this.Factory.CreateRibbonGroup();
            this.btnToggleCase = this.Factory.CreateRibbonButton();
            this.btnNumbering = this.Factory.CreateRibbonButton();
            this.btnTextList = this.Factory.CreateRibbonButton();
            this.btnFindReplace = this.Factory.CreateRibbonButton();
            this.btnPrefixSuffix = this.Factory.CreateRibbonButton();
            this.E_Data = this.Factory.CreateRibbonGroup();
            this.btnUniqueText = this.Factory.CreateRibbonButton();
            this.btnthvtcl = this.Factory.CreateRibbonButton();
            this.btnbtvtcl = this.Factory.CreateRibbonButton();
            this.E_Change = this.Factory.CreateRibbonGroup();
            this.btnNumberToText = this.Factory.CreateRibbonButton();
            this.ACaculater = this.Factory.CreateRibbonGroup();
            this.btnSumAuto = this.Factory.CreateRibbonButton();
            this.E_Range = this.Factory.CreateRibbonGroup();
            this.btngandatalinhhoat = this.Factory.CreateRibbonButton();
            this.E_Skill = this.Factory.CreateRibbonGroup();
            this.E_Auto = this.Factory.CreateRibbonGroup();
            this.tab1.SuspendLayout();
            this.groupText.SuspendLayout();
            this.E_Data.SuspendLayout();
            this.E_Change.SuspendLayout();
            this.ACaculater.SuspendLayout();
            this.E_Range.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tab1.Groups.Add(this.groupText);
            this.tab1.Groups.Add(this.E_Data);
            this.tab1.Groups.Add(this.E_Change);
            this.tab1.Groups.Add(this.ACaculater);
            this.tab1.Groups.Add(this.E_Range);
            this.tab1.Groups.Add(this.E_Skill);
            this.tab1.Groups.Add(this.E_Auto);
            this.tab1.Label = "Excel Tool 2016";
            this.tab1.Name = "tab1";
            // 
            // groupText
            // 
            this.groupText.Items.Add(this.btnToggleCase);
            this.groupText.Items.Add(this.btnNumbering);
            this.groupText.Items.Add(this.btnTextList);
            this.groupText.Items.Add(this.btnFindReplace);
            this.groupText.Items.Add(this.btnPrefixSuffix);
            this.groupText.Label = "Text";
            this.groupText.Name = "groupText";
            // 
            // btnToggleCase
            // 
            this.btnToggleCase.Label = "Đổi hoa ↔ thường";
            this.btnToggleCase.Name = "btnToggleCase";
            this.btnToggleCase.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnToggleCase_Click);
            // 
            // btnNumbering
            // 
            this.btnNumbering.Label = "Ghi số thứ tự";
            this.btnNumbering.Name = "btnNumbering";
            this.btnNumbering.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnNumbering_Click);
            // 
            // btnTextList
            // 
            this.btnTextList.Label = "Text List";
            this.btnTextList.Name = "btnTextList";
            this.btnTextList.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTextList_Click);
            // 
            // btnFindReplace
            // 
            this.btnFindReplace.Label = "Thay chữ";
            this.btnFindReplace.Name = "btnFindReplace";
            this.btnFindReplace.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnFindReplace_Click);
            // 
            // btnPrefixSuffix
            // 
            this.btnPrefixSuffix.Label = "Thêm chữ";
            this.btnPrefixSuffix.Name = "btnPrefixSuffix";
            this.btnPrefixSuffix.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPrefixSuffix_Click);
            // 
            // E_Data
            // 
            this.E_Data.Items.Add(this.btnUniqueText);
            this.E_Data.Items.Add(this.btnthvtcl);
            this.E_Data.Items.Add(this.btnbtvtcl);
            this.E_Data.Label = "Data";
            this.E_Data.Name = "E_Data";
            // 
            // btnUniqueText
            // 
            this.btnUniqueText.Label = "Loc Data";
            this.btnUniqueText.Name = "btnUniqueText";
            this.btnUniqueText.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnUniqueText_Click);
            // 
            // btnthvtcl
            // 
            this.btnthvtcl.Label = "Auto THVT CL";
            this.btnthvtcl.Name = "btnthvtcl";
            this.btnthvtcl.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnthvtcl_Click);
            // 
            // btnbtvtcl
            // 
            this.btnbtvtcl.Label = "BTVT CL";
            this.btnbtvtcl.Name = "btnbtvtcl";
            this.btnbtvtcl.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnbtvtcl_Click);
            // 
            // E_Change
            // 
            this.E_Change.Items.Add(this.btnNumberToText);
            this.E_Change.Label = "Change";
            this.E_Change.Name = "E_Change";
            // 
            // btnNumberToText
            // 
            this.btnNumberToText.Label = "Ghi chữ VNĐ";
            this.btnNumberToText.Name = "btnNumberToText";
            this.btnNumberToText.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnNumberToText_Click);
            // 
            // ACaculater
            // 
            this.ACaculater.Items.Add(this.btnSumAuto);
            this.ACaculater.Label = "Hàm Code mẫu";
            this.ACaculater.Name = "ACaculater";
            // 
            // btnSumAuto
            // 
            this.btnSumAuto.Label = "SUM";
            this.btnSumAuto.Name = "btnSumAuto";
            this.btnSumAuto.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSumAuto_Click);
            // 
            // E_Range
            // 
            this.E_Range.Items.Add(this.btngandatalinhhoat);
            this.E_Range.Label = "Range";
            this.E_Range.Name = "E_Range";
            // 
            // btngandatalinhhoat
            // 
            this.btngandatalinhhoat.Label = "Gán đơn giá";
            this.btngandatalinhhoat.Name = "btngandatalinhhoat";
            this.btngandatalinhhoat.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btngandatalinhhoat_Click);
            // 
            // E_Skill
            // 
            this.E_Skill.Label = "Skill";
            this.E_Skill.Name = "E_Skill";
            // 
            // E_Auto
            // 
            this.E_Auto.Label = "Auto";
            this.E_Auto.Name = "E_Auto";
            // 
            // ExcelTool2016_Tool_ribbon
            // 
            this.Name = "ExcelTool2016_Tool_ribbon";
            this.RibbonType = "Microsoft.Excel.Workbook";
            this.Tabs.Add(this.tab1);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.ExcelTool2016_Tool_ribbon_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.groupText.ResumeLayout(false);
            this.groupText.PerformLayout();
            this.E_Data.ResumeLayout(false);
            this.E_Data.PerformLayout();
            this.E_Change.ResumeLayout(false);
            this.E_Change.PerformLayout();
            this.ACaculater.ResumeLayout(false);
            this.ACaculater.PerformLayout();
            this.E_Range.ResumeLayout(false);
            this.E_Range.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupText;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup E_Range;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup E_Skill;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup E_Auto;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup ACaculater;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnToggleCase;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnNumbering;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTextList;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFindReplace;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPrefixSuffix;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup E_Data;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnUniqueText;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup E_Change;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnNumberToText;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSumAuto;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btngandatalinhhoat;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnthvtcl;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnbtvtcl;
    }
}

// ⚠️ PHẦN QUAN TRỌNG BỊ THIẾU Ở FILE CỦA BẠN ĐÃ ĐƯỢC BỔ SUNG Ở ĐÂY
namespace ExcelTool2016.text
{
    partial class ThisRibbonCollection
    {
        internal ExcelTool2016.ExcelTool2016_Tool_ribbon ExcelTool2016_Tool_ribbon
        {
            get { return this.GetRibbon<ExcelTool2016.ExcelTool2016_Tool_ribbon>(); }
        }
    }
}