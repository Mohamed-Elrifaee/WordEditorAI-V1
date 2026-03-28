namespace WordAiAddin.Models;

public sealed class EquationDetectionResult
{
    public string SourceText { get; set; } = string.Empty;

    public bool IsEquationLike { get; set; }

    public bool IsPossiblyEquationLike { get; set; }

    public int Score { get; set; }

    public string Reason { get; set; } = string.Empty;
}
