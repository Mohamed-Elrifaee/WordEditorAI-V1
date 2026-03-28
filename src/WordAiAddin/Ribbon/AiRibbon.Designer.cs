namespace WordAiAddin.Ribbon
{
    partial class AiRibbon : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        private System.ComponentModel.IContainer components = null;

        public AiRibbon()
            : base(Globals.Factory.GetRibbonFactory())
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

        private void InitializeComponent()
        {
            this.aiWritingAssistantTab = this.Factory.CreateRibbonTab();
            this.rewriteModesGroup = this.Factory.CreateRibbonGroup();
            this.improveWritingButton = this.Factory.CreateRibbonButton();
            this.academicRewriteButton = this.Factory.CreateRibbonButton();
            this.shortenButton = this.Factory.CreateRibbonButton();
            this.expandButton = this.Factory.CreateRibbonButton();
            this.grammarFixButton = this.Factory.CreateRibbonButton();
            this.customPromptButton = this.Factory.CreateRibbonButton();
            this.workspaceGroup = this.Factory.CreateRibbonGroup();
            this.reviewResultButton = this.Factory.CreateRibbonButton();
            this.settingsButton = this.Factory.CreateRibbonButton();
            this.equationGroup = this.Factory.CreateRibbonGroup();
            this.insertAiEquationButton = this.Factory.CreateRibbonButton();
            this.convertSelectedTextToEquationButton = this.Factory.CreateRibbonButton();
            this.aiWritingAssistantTab.SuspendLayout();
            this.rewriteModesGroup.SuspendLayout();
            this.workspaceGroup.SuspendLayout();
            this.equationGroup.SuspendLayout();
            this.SuspendLayout();
            // 
            // aiWritingAssistantTab
            // 
            this.aiWritingAssistantTab.Groups.Add(this.rewriteModesGroup);
            this.aiWritingAssistantTab.Groups.Add(this.workspaceGroup);
            this.aiWritingAssistantTab.Groups.Add(this.equationGroup);
            this.aiWritingAssistantTab.Label = "AI Writing Assistant";
            this.aiWritingAssistantTab.Name = "aiWritingAssistantTab";
            this.aiWritingAssistantTab.Position = this.Factory.RibbonPosition.AfterOfficeId("TabHome");
            // 
            // rewriteModesGroup
            // 
            this.rewriteModesGroup.Items.Add(this.improveWritingButton);
            this.rewriteModesGroup.Items.Add(this.academicRewriteButton);
            this.rewriteModesGroup.Items.Add(this.shortenButton);
            this.rewriteModesGroup.Items.Add(this.expandButton);
            this.rewriteModesGroup.Items.Add(this.grammarFixButton);
            this.rewriteModesGroup.Items.Add(this.customPromptButton);
            this.rewriteModesGroup.Label = "Rewrite Modes";
            this.rewriteModesGroup.Name = "rewriteModesGroup";
            // 
            // improveWritingButton
            // 
            this.improveWritingButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.improveWritingButton.Label = "Improve Writing";
            this.improveWritingButton.Name = "improveWritingButton";
            this.improveWritingButton.ShowImage = true;
            this.improveWritingButton.SuperTip = "Improve clarity, grammar, structure, and readability while preserving meaning.";
            this.improveWritingButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ImproveWritingButton_Click);
            // 
            // academicRewriteButton
            // 
            this.academicRewriteButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.academicRewriteButton.Label = "Academic Rewrite";
            this.academicRewriteButton.Name = "academicRewriteButton";
            this.academicRewriteButton.ShowImage = true;
            this.academicRewriteButton.SuperTip = "Rewrite the selection in polished academic prose without inventing citations or facts.";
            this.academicRewriteButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.AcademicRewriteButton_Click);
            // 
            // shortenButton
            // 
            this.shortenButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.shortenButton.Label = "Shorten";
            this.shortenButton.Name = "shortenButton";
            this.shortenButton.ShowImage = true;
            this.shortenButton.SuperTip = "Reduce verbosity while retaining the key meaning of the selected text.";
            this.shortenButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ShortenButton_Click);
            // 
            // expandButton
            // 
            this.expandButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.expandButton.Label = "Expand";
            this.expandButton.Name = "expandButton";
            this.expandButton.ShowImage = true;
            this.expandButton.SuperTip = "Expand the selection with clearer explanation and smoother transitions without hallucinating facts.";
            this.expandButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ExpandButton_Click);
            // 
            // grammarFixButton
            // 
            this.grammarFixButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.grammarFixButton.Label = "Grammar Fix";
            this.grammarFixButton.Name = "grammarFixButton";
            this.grammarFixButton.ShowImage = true;
            this.grammarFixButton.SuperTip = "Correct grammar, punctuation, spelling, and sentence flow with a minimal rewrite.";
            this.grammarFixButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.GrammarFixButton_Click);
            // 
            // customPromptButton
            // 
            this.customPromptButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.customPromptButton.Label = "Custom Prompt";
            this.customPromptButton.Name = "customPromptButton";
            this.customPromptButton.ShowImage = true;
            this.customPromptButton.SuperTip = "Enter a custom instruction and run it through the common review pipeline.";
            this.customPromptButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.CustomPromptButton_Click);
            // 
            // workspaceGroup
            // 
            this.workspaceGroup.Items.Add(this.reviewResultButton);
            this.workspaceGroup.Items.Add(this.settingsButton);
            this.workspaceGroup.Label = "Workspace";
            this.workspaceGroup.Name = "workspaceGroup";
            // 
            // reviewResultButton
            // 
            this.reviewResultButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.reviewResultButton.Label = "Review Result";
            this.reviewResultButton.Name = "reviewResultButton";
            this.reviewResultButton.ShowImage = true;
            this.reviewResultButton.SuperTip = "Open or refocus the review pane showing the last generated result for this Word window.";
            this.reviewResultButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ReviewResultButton_Click);
            // 
            // settingsButton
            // 
            this.settingsButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.settingsButton.Label = "Settings";
            this.settingsButton.Name = "settingsButton";
            this.settingsButton.ShowImage = true;
            this.settingsButton.SuperTip = "Open the local OpenRouter and add-in configuration pane.";
            this.settingsButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.SettingsButton_Click);
            // 
            // equationGroup
            // 
            this.equationGroup.Items.Add(this.insertAiEquationButton);
            this.equationGroup.Items.Add(this.convertSelectedTextToEquationButton);
            this.equationGroup.Label = "Equations";
            this.equationGroup.Name = "equationGroup";
            // 
            // insertAiEquationButton
            // 
            this.insertAiEquationButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.insertAiEquationButton.Label = "Insert AI Equation";
            this.insertAiEquationButton.Name = "insertAiEquationButton";
            this.insertAiEquationButton.ShowImage = true;
            this.insertAiEquationButton.SuperTip = "Convert the current selection into a one-line LaTeX equation through the AI model, then insert it as a formatted Word equation.";
            this.insertAiEquationButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.InsertAiEquationButton_Click);
            // 
            // convertSelectedTextToEquationButton
            // 
            this.convertSelectedTextToEquationButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.convertSelectedTextToEquationButton.Label = "Convert Selected Text to Equation";
            this.convertSelectedTextToEquationButton.Name = "convertSelectedTextToEquationButton";
            this.convertSelectedTextToEquationButton.ShowImage = true;
            this.convertSelectedTextToEquationButton.SuperTip = "Convert the current selection into a real Microsoft Word equation object when it looks like mathematical content.";
            this.convertSelectedTextToEquationButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ConvertSelectedTextToEquationButton_Click);
            // 
            // AiRibbon
            // 
            this.Name = "AiRibbon";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.aiWritingAssistantTab);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.AiRibbon_Load);
            this.aiWritingAssistantTab.ResumeLayout(false);
            this.aiWritingAssistantTab.PerformLayout();
            this.rewriteModesGroup.ResumeLayout(false);
            this.rewriteModesGroup.PerformLayout();
            this.workspaceGroup.ResumeLayout(false);
            this.workspaceGroup.PerformLayout();
            this.equationGroup.ResumeLayout(false);
            this.equationGroup.PerformLayout();
            this.ResumeLayout(false);
        }

        internal Microsoft.Office.Tools.Ribbon.RibbonTab aiWritingAssistantTab;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup rewriteModesGroup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton improveWritingButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton academicRewriteButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton shortenButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton expandButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton grammarFixButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton customPromptButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup workspaceGroup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton reviewResultButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton settingsButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup equationGroup;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton insertAiEquationButton;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton convertSelectedTextToEquationButton;
    }
}

namespace WordAiAddin
{
    partial class ThisRibbonCollection
    {
        internal Ribbon.AiRibbon AiRibbon
        {
            get { return this.GetRibbon<Ribbon.AiRibbon>(); }
        }
    }
}

