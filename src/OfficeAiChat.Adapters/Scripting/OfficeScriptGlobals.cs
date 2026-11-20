using OfficeAiChat.Core.Scripting;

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

    /// <summary>Linked folder/file of the chat (not visible to scripts; used by ReadLinkedFile/ListLinkedFiles).</summary>
    public string? LinkedFolder { private get; init; }

    /// <summary>Full text of a file in the chat's linked folder (read-only, max 20 MB).</summary>
    public string ReadLinkedFile(string fileName) => LinkedFileAccess.ReadText(LinkedFolder, fileName);

    /// <summary>Files in the chat's linked folder (relative paths).</summary>
    public string[] ListLinkedFiles() => LinkedFileAccess.List(LinkedFolder);

    /// <summary>Host-only time/recursion guard reached by code injected by <see cref="ScriptGuardRewriter"/>.</summary>
    public ScriptExecutionGuard __ai_guard { get; } = new();
}
