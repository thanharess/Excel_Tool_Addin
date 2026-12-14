using ExcelTool2016;
using ExcelTool2016.ACaculater;
using ExcelTool2016.auto;
using ExcelTool2016.Change;
using ExcelTool2016.Commands;
using ExcelTool2016.data;
using ExcelTool2016.range;
using ExcelTool2016.sample;
using ExcelTool2016.skill;
using ExcelTool2016.text;
using Microsoft.Office.Tools.Ribbon;
using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelTool2016
{
    public partial class ExcelTool2016_Tool_ribbon
    {
        private ToggleCaseCommand toggleCaseCommand;
        private NumberingCommand numberingCommand;
        private TextListCommand textListCommand;
        private PrefixSuffixCommand prefixSuffixCommand;
        private FindReplaceCommand findReplaceCommand;
        private RangeSampleCommand rangeSampleCommand;
        private SkillSampleCommand skillSampleCommand;
        private AutoSampleCommand autoSampleCommand;
        private SampleButtonCommand sampleButtonCommand;
        private UniqueTextCommand uniqueTextCommand;
        private NumberToTextCommand numberToTextCommand; // Khai báo
        private AutoSumSelectionCommand autoSumSelectionCommand;
        private void ExcelTool2016_Tool_ribbon_Load(object sender, RibbonUIEventArgs e)
        {
            InitializeCommands();
        }

        private void btnToggleCase_Click(object sender, RibbonControlEventArgs e)
        {
            toggleCaseCommand.Execute();
        }

        private void btnNumbering_Click(object sender, RibbonControlEventArgs e)
        {
            numberingCommand.Execute();
        }

        private void btnTextList_Click(object sender, RibbonControlEventArgs e)
        {
            textListCommand.Execute();
        }

        private void btnPrefixSuffix_Click(object sender, RibbonControlEventArgs e)
        {
            prefixSuffixCommand.Execute();
        }
        private void btnNumberToText_Click(object sender, RibbonControlEventArgs e)
        {
            numberToTextCommand.Execute();
        }
        private void btnFindReplace_Click(object sender, RibbonControlEventArgs e)
        {
            findReplaceCommand.Execute();
        }

        private void btnUniqueText_Click(object sender, RibbonControlEventArgs e)
        {
            uniqueTextCommand.Execute();
        }

        private void btnRangeSample_Click(object sender, RibbonControlEventArgs e)
        {
            rangeSampleCommand.Execute();
        }

        private void btnSkillSample_Click(object sender, RibbonControlEventArgs e)
        {
            skillSampleCommand.Execute();
        }

        private void btnAutoSample_Click(object sender, RibbonControlEventArgs e)
        {
            autoSampleCommand.Execute();
        }

        private void btnSampleTemplate_Click(object sender, RibbonControlEventArgs e)
        {
            sampleButtonCommand.Execute();
        }
                private void btnSumAuto_Click(object sender, RibbonControlEventArgs e)
        {
            autoSumSelectionCommand.Execute();
        }

















        private void InitializeCommands()
        {
            if (toggleCaseCommand != null)
            {
                return;
            }

            Excel.Application excelApplication = Globals.ThisAddIn.Application;
            toggleCaseCommand = new ToggleCaseCommand(excelApplication);
            numberingCommand = new NumberingCommand(excelApplication);
            textListCommand = new TextListCommand(excelApplication);
            rangeSampleCommand = new RangeSampleCommand();
            skillSampleCommand = new SkillSampleCommand();
            autoSampleCommand = new AutoSampleCommand();
            sampleButtonCommand = new SampleButtonCommand();
            prefixSuffixCommand = new PrefixSuffixCommand(excelApplication);
            findReplaceCommand = new FindReplaceCommand(excelApplication);
            uniqueTextCommand = new UniqueTextCommand(excelApplication);
            numberToTextCommand = new NumberToTextCommand(excelApplication);
            autoSumSelectionCommand = new AutoSumSelectionCommand(excelApplication);
        }

       
    }
}