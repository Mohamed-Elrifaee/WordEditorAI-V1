namespace WordAiAddin.Models;

public sealed class OperationResult
{
    public bool Success { get; set; }

    public string Message { get; set; } = string.Empty;
}

public sealed class OperationResult<T>
{
    public bool Success { get; set; }

    public string Message { get; set; } = string.Empty;

    public T? Data { get; set; }
}
