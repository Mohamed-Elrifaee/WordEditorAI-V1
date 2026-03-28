using Microsoft.Office.Interop.Word;
using WordAiAddin.Utilities;

namespace WordAiAddin.Services;

public sealed class SelectionService
{
    public string GetSelectedTextOrEmpty(Selection selection)
    {
        return WordInteropHelpers.NormalizeWordText(selection.Range?.Text);
    }

    public string GetCurrentParagraphTextOrEmpty(Selection selection)
    {
        if (selection.Range == null || selection.Range.Paragraphs.Count == 0)
        {
            return string.Empty;
        }

        Range paragraphRange = selection.Range.Paragraphs[1].Range;
        return WordInteropHelpers.NormalizeWordText(paragraphRange.Text);
    }

    public bool HasSelectionText(Selection selection)
    {
        return WordInteropHelpers.HasMeaningfulText(selection.Range?.Text);
    }
}
