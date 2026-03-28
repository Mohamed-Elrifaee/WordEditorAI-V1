using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Office.Tools.Ribbon;
using WordAiAddin.Services;
using WordAiAddin.Utilities;

namespace WordAiAddin.Ribbon;

public partial class AiRibbon
{
    private void AiRibbon_Load(object sender, RibbonUIEventArgs e)
    {
        ApplyRibbonImages();
        RuntimeDiagnostics.Write("AiRibbon_Load invoked.");
        Globals.ThisAddIn.LoggingService?.LogInfo("AI ribbon loaded.");
    }

    private void ImproveWritingButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Improve Writing",
            service => service.ShowImproveWriting());
    }

    private void AcademicRewriteButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Academic Rewrite",
            service => service.ShowAcademicRewrite());
    }

    private void ShortenButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Shorten",
            service => service.ShowShorten());
    }

    private void ExpandButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Expand",
            service => service.ShowExpand());
    }

    private void GrammarFixButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Grammar Fix",
            service => service.ShowGrammarFix());
    }

    private void CustomPromptButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Custom Prompt",
            service => service.ShowCustomPrompt());
    }

    private void ReviewResultButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Review Result",
            service => service.ShowReviewPane());
    }

    private void SettingsButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Settings",
            service => service.ShowSettingsPane());
    }

    private void InsertAiEquationButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Insert AI Equation",
            service => service.ShowInsertAiEquation());
    }

    private void ConvertSelectedTextToEquationButton_Click(object sender, RibbonControlEventArgs e)
    {
        ExecuteCommand(
            "Convert Selected Text to Equation",
            service => service.ShowConvertSelectedTextToEquation());
    }

    private void ApplyRibbonImages()
    {
        SetRibbonImage(improveWritingButton, "Enhance Writing.png");
        SetRibbonImage(academicRewriteButton, "Academic.png");
        SetRibbonImage(shortenButton, "Shorten.png");
        SetRibbonImage(expandButton, "Expand.png");
        SetRibbonImage(grammarFixButton, "Grammer.png");
        SetRibbonImage(customPromptButton, "Custome.png");
        SetRibbonImage(reviewResultButton, "Review.png");
        SetRibbonImage(settingsButton, "Settings.png");
        SetRibbonImage(insertAiEquationButton, "AIequation.png");
        SetRibbonImage(convertSelectedTextToEquationButton, "SelectedTextToEquation.png");
    }

    private void SetRibbonImage(RibbonButton button, string fileName)
    {
        string resourceName = "WordAiAddin.ButtonsShapes." + fileName;
        using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName);
        if (stream == null)
        {
            RuntimeDiagnostics.Write("Ribbon image resource not found: " + resourceName);
            Globals.ThisAddIn.LoggingService?.LogInfo("Ribbon image resource not found: " + resourceName);
            return;
        }

        using Image sourceImage = Image.FromStream(stream);
        button.Image = new Bitmap(sourceImage);
    }

    private static void ExecuteCommand(string commandName, Action<RibbonCommandService> command)
    {
        var commandService = Globals.ThisAddIn.RibbonCommandService;
        if (commandService == null)
        {
            RuntimeDiagnostics.Write("Ribbon command attempted before initialization: " + commandName);
            Globals.ThisAddIn.LoggingService?.LogError("Ribbon command attempted before initialization: " + commandName);
            MessageBox.Show(
                "The add-in is still initializing. Close this dialog and try the command again.",
                "AI Writing Assistant",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            return;
        }

        command(commandService);
    }
}


