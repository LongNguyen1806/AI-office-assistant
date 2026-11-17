namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// Restricted globals exposed to AI-generated Office COM scripts running on the STA UI thread.
/// </summary>
public sealed class OfficeScriptGlobals
{
    public required dynamic app { get; init; }
    public required dynamic doc { get; init; }
    public required dynamic selection { get; init; }
    public required dynamic targetRange { get; init; }
    public required Action<object> Highlight { get; init; }
    public Action<object?> Print { get; init; } = _ => { };
    public ExcelScriptToolkit? xl { get; init; }
}
