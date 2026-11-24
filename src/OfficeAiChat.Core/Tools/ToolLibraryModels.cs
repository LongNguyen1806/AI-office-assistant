using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Tools;

public static class ToolLifecycleStatus
{
    public const string Candidate = "CANDIDATE";
    public const string Verified = "VERIFIED";
    public const string Pinned = "PINNED";
    public const string Disabled = "DISABLED";
}

public static class ToolExecutionKind
{
    public const string ReadQuery = "read_query";
    public const string WriteScript = "write_script";

    /// <summary>Python run in the sandbox (office_run_python): reads files, computes, writes results to OUTPUT_DIR.</summary>
    public const string PythonScript = "python_script";

    public static string Normalize(string? raw)
    {
        var v = (raw ?? string.Empty).Trim().ToLowerInvariant();
        return v switch
        {
            "read_query" or "read" or "query" => ReadQuery,
            "python_script" or "python" or "py" => PythonScript,
            _ => WriteScript
        };
    }
}

public sealed class ToolParameterSpec
{
    public string Name { get; set; } = string.Empty;
    public string Type { get; set; } = "string";
    public string Description { get; set; } = string.Empty;
    public bool Required { get; set; }
    public object? DefaultValue { get; set; }
}

public sealed class SavedToolMetadata
{
    public string ToolId { get; set; } = string.Empty;
    public OfficeAppType AppType { get; set; }
    public string Name { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public List<string> Tags { get; set; } = [];
    public string Kind { get; set; } = ToolExecutionKind.WriteScript;
    public List<ToolParameterSpec> ParametersSchema { get; set; } = [];
    public Dictionary<string, object?> SampleArgs { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public string ReuseRationale { get; set; } = string.Empty;
    public int Version { get; set; } = 1;
    public string Status { get; set; } = ToolLifecycleStatus.Candidate;
    public int UseCount { get; set; }
    public int SuccessCount { get; set; }
    public int FailCount { get; set; }
    public string Sha256 { get; set; } = string.Empty;
    /// <summary>Tool this one was adapted from (a variant for another situation), if any.</summary>
    public string? BasedOnToolId { get; set; }

    /// <summary>Tools used together with this one, e.g. the Python extractor and the script that imports its output.</summary>
    public List<string> RelatedToolIds { get; set; } = [];
    public string? SourceExecutionId { get; set; }
    public string SavedBy { get; set; } = "AI";
    public DateTimeOffset CreatedAtUtc { get; set; }
    public DateTimeOffset UpdatedAtUtc { get; set; }
    public DateTimeOffset? LastUsedAtUtc { get; set; }
}

public sealed class SavedToolSummary
{
    public string ToolId { get; set; } = string.Empty;
    public OfficeAppType AppType { get; set; }
    public string Name { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public List<string> Tags { get; set; } = [];
    public string Kind { get; set; } = ToolExecutionKind.WriteScript;
    public List<ToolParameterSpec> ParametersSchema { get; set; } = [];
    public Dictionary<string, object?> SampleArgs { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public string ReuseRationale { get; set; } = string.Empty;
    public string? BasedOnToolId { get; set; }
    public List<string> RelatedToolIds { get; set; } = [];
    public int Version { get; set; }
    public string Status { get; set; } = ToolLifecycleStatus.Candidate;
    public int UseCount { get; set; }
    public int SuccessCount { get; set; }
    public int FailCount { get; set; }
    public string Sha256 { get; set; } = string.Empty;
    public string SavedBy { get; set; } = "AI";
    public DateTimeOffset UpdatedAtUtc { get; set; }
    public DateTimeOffset? LastUsedAtUtc { get; set; }
    public bool IntegrityValid { get; set; }
}

public sealed class SaveToolRequest
{
    public string? ToolId { get; set; }
    public string? BasedOnToolId { get; set; }
    public List<string> RelatedToolIds { get; set; } = [];
    public string Name { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public List<string> Tags { get; set; } = [];
    public string Kind { get; set; } = ToolExecutionKind.WriteScript;
    public List<ToolParameterSpec> ParametersSchema { get; set; } = [];
    public Dictionary<string, object?> SampleArgs { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public string ReuseRationale { get; set; } = string.Empty;
    public string Code { get; set; } = string.Empty;
    public string? SourceExecutionId { get; set; }
    public bool SavedByUser { get; set; }
    public bool PinImmediately { get; set; }
    public bool StartDisabled { get; set; }
}

public sealed class SavedToolLoadResult
{
    public bool Ok { get; set; }
    public string? ErrorCode { get; set; }
    public string? ErrorMessage { get; set; }
    public SavedToolMetadata? Metadata { get; set; }
    public string Code { get; set; } = string.Empty;
}

public sealed class ExportedToolEntry
{
    public SavedToolMetadata Metadata { get; set; } = new();
    public string Code { get; set; } = string.Empty;
}

public sealed class ExportedToolPackage
{
    public int FormatVersion { get; set; } = 1;
    public OfficeAppType AppType { get; set; }
    public DateTimeOffset ExportedAtUtc { get; set; }
    public List<ExportedToolEntry> Tools { get; set; } = [];
}

/// <param name="Versions">Archived version numbers, newest first (the current version is <c>Metadata.Version</c>).</param>
public sealed record SavedToolDetails(SavedToolMetadata Metadata, string Code, bool IntegrityValid, IReadOnlyList<int> Versions);
