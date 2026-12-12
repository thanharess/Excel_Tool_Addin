using ExcelTool2016.text;

namespace ExcelTool2016
{
    partial class ExcelTool2016_Tool_ribbon : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public ExcelTool2016_Tool_ribbon()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary> 
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.tab1 = this.Factory.CreateRibbonTab();
            this.groupText = this.Factory.CreateRibbonGroup();
            this.Text = this.Factory.CreateRibbonButton();
            this.btnNumbering = this.Factory.CreateRibbonButton();
            this.btnTextList = this.Factory.CreateRibbonButton();
            this.btnFindReplace = this.Factory.CreateRibbonButton();
            this.btnPrefixSuffix = this.Factory.CreateRibbonButton();
            this.E_Data = this.Factory.CreateRibbonGroup();
            this.btnUniqueText = this.Factory.CreateRibbonButton();
            this.button1 = this.Factory.CreateRibbonButton();
            this.groupRange = this.Factory.CreateRibbonGroup();
            this.btnRangeSample = this.Factory.CreateRibbonButton();
            this.groupSkill = this.Factory.CreateRibbonGroup();
            this.btnSkillSample = this.Factory.CreateRibbonButton();
            this.groupAuto = this.Factory.CreateRibbonGroup();
            this.btnAutoSample = this.Factory.CreateRibbonButton();
            this.groupSample = this.Factory.CreateRibbonGroup();
            this.btnSampleTemplate = this.Factory.CreateRibbonButton();
            this.E_Data = this.Factory.CreateRibbonGroup();
            this.button1 = this.Factory.CreateRibbonButton();
            this.tab1.SuspendLayout();
            this.groupText.SuspendLayout();
            this.E_Data.SuspendLayout();
            this.groupRange.SuspendLayout();
            this.groupSkill.SuspendLayout();
            this.groupAuto.SuspendLayout();
            this.groupSample.SuspendLayout();
            this.E_Data.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tab1.Groups.Add(this.groupText);
            this.tab1.Groups.Add(this.E_Data);
            this.tab1.Groups.Add(this.groupRange);
            this.tab1.Groups.Add(this.groupSkill);
            this.tab1.Groups.Add(this.groupAuto);
            this.tab1.Groups.Add(this.groupSample);
            this.tab1.Label = "Excel Tool 2016";
            this.tab1.Name = "tab1";
            // 
            // groupText
            // 
            this.groupText.Items.Add(this.Text);
            this.groupText.Items.Add(this.btnNumbering);
            this.groupText.Items.Add(this.btnTextList);
            this.groupText.Items.Add(this.btnFindReplace);
            this.groupText.Items.Add(this.btnPrefixSuffix);
            this.groupText.Label = "Text";
            this.groupText.Name = "groupText";
            // 
            // Text
            // 
            this.Text.Label = "Đổi hoa ↔ thường";
            this.Text.Name = "Text";
            this.Text.ShowImage = true;
            this.Text.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnToggleCase_Click);
            // 
            // btnNumbering
            // 
            this.btnNumbering.Label = "Ghi số thứ tự";
            this.btnNumbering.Name = "btnNumbering";
            this.btnNumbering.ShowImage = true;
            this.btnNumbering.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnNumbering_Click);
            // 
            // btnTextList
            // 
            this.btnTextList.Label = "Text List";
            this.btnTextList.Name = "btnTextList";
            this.btnTextList.ShowImage = true;
            this.btnTextList.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnTextList_Click);
            // 
            // btnFindReplace
            // 
            this.btnFindReplace.Label = "Thay chữ";
            this.btnFindReplace.Name = "btnFindReplace";
            this.btnFindReplace.ShowImage = true;
            this.btnFindReplace.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnFindReplace_Click);
            // 
            // btnPrefixSuffix
            // 
            this.btnPrefixSuffix.Label = "Thêm chữ";
            this.btnPrefixSuffix.Name = "btnPrefixSuffix";
            this.btnPrefixSuffix.ShowImage = true;
            this.btnPrefixSuffix.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPrefixSuffix_Click);
            // 
            // E_Data
            // 
            this.E_Data.Items.Add(this.btnUniqueText);
            this.E_Data.Label = "Data";
            this.E_Data.Name = "E_Data";
            // 
            // btnUniqueText
            // 
            this.btnUniqueText.Label = "Loc Data";
            this.btnUniqueText.Name = "btnUniqueText";
            this.btnUniqueText.ShowImage = true;
            this.btnUniqueText.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnUniqueText_Click);
            this.E_Data.Items.Add(this.button1);
            // 
            // button1
            // 
            this.button1.Label = "Thêm chữ";
            this.button1.Name = "button1";
            this.button1.ShowImage = true;
            this.button1.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPrefixSuffix_Click);
            // 
            // groupRange
            // 
            this.groupRange.Items.Add(this.btnRangeSample);
            this.groupRange.Label = "Range";
            this.groupRange.Name = "groupRange";
            // 
            // btnRangeSample
            // 
            this.btnRangeSample.Label = "Range mẫu";
            this.btnRangeSample.Name = "btnRangeSample";
            this.btnRangeSample.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnRangeSample_Click);
            // 
            // groupSkill
            // 
            this.groupSkill.Items.Add(this.btnSkillSample);
            this.groupSkill.Label = "Skill";
            this.groupSkill.Name = "groupSkill";
            // 
            // btnSkillSample
            // 
            this.btnSkillSample.Label = "Skill mẫu";
            this.btnSkillSample.Name = "btnSkillSample";
            this.btnSkillSample.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSkillSample_Click);
            // 
            // groupAuto
            // 
            this.groupAuto.Items.Add(this.btnAutoSample);
            this.groupAuto.Label = "Auto";
            this.groupAuto.Name = "groupAuto";
            // 
            // btnAutoSample
            // 
            this.btnAutoSample.Label = "Auto mẫu";
            this.btnAutoSample.Name = "btnAutoSample";
            this.btnAutoSample.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAutoSample_Click);
            // 
            // groupSample
            // 
            this.groupSample.Items.Add(this.btnSampleTemplate);
            this.groupSample.Label = "Mẫu";
            this.groupSample.Name = "groupSample";
            // 
            // btnSampleTemplate
            // 
            this.btnSampleTemplate.Label = "Button mẫu";
            this.btnSampleTemplate.Name = "btnSampleTemplate";
            this.btnSampleTemplate.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnSampleTemplate_Click);
            // 
            // E_Data
            // 
            this.E_Data.Items.Add(this.button1);
            this.E_Data.Label = "Data";
            this.E_Data.Name = "E_Data";
            // 
            // button1
            // 
            this.button1.Label = "Thêm chữ";
            this.button1.Name = "button1";
            this.button1.ShowImage = true;
            this.button1.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPrefixSuffix_Click);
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
            this.groupRange.ResumeLayout(false);
            this.groupRange.PerformLayout();
            this.groupSkill.ResumeLayout(false);
            this.groupSkill.PerformLayout();
            this.groupAuto.ResumeLayout(false);
            this.groupAuto.PerformLayout();
            this.groupSample.ResumeLayout(false);
            this.groupSample.PerformLayout();
            this.E_Data.ResumeLayout(false);
            this.E_Data.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupText;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupRange;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupSkill;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupAuto;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupSample;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton Text;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnNumbering;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnTextList;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnRangeSample;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSkillSample;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnAutoSample;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnSampleTemplate;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFindReplace;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPrefixSuffix;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup E_Data;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnUniqueText;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button1;
    }

}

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
