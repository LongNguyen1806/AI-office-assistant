using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;

namespace OfficeAiChat.AddIn;

internal sealed record UiPinnedSelectionDto(
    string PinId,
    string AppType,
    string Text,
    string LocationLabel,
    int WordCount,
    string? FormatSummary,
    IReadOnlyList<ChatImageAttachmentSummary>? Images = null);

internal sealed record UiInitMessage(
    string Type,
    string AppType,
    AppSettings Settings,
    string? LinkedFolderPath,
    string[] LinkedFiles,
    IReadOnlyList<ChatMessage> Messages,
    UiPinnedSelectionDto? CurrentPin = null,
    bool HasSessionNotes = false);

internal sealed record UiPinUpdatedMessage(string Type, UiPinnedSelectionDto? Pin);

internal sealed record UiFolderUpdatedMessage(string Type, string? LinkedFolderPath, string[] LinkedFiles);

internal sealed record UiStreamChunkMessage(string Type, string Delta);

/// <summary>Progress notice for the running reply (e.g. server busy while agy retries); empty Status clears it.</summary>
internal sealed record UiStreamStatusMessage(string Type, string Status);

internal sealed record UiStreamCompleteMessage(
    string Type,
    string FullText,
    string ExplanationText,
    bool AutoApplied,
    string? AppliedAction);

internal sealed record UiStreamErrorMessage(string Type, string Error);

internal sealed record UiAlertMessage(string Type, string Message);

/// <summary>agy setup state for the first-run card: ready, agyMissing, loginRequired (checking while a recheck runs).</summary>
internal sealed record UiSetupStatusMessage(string Type, string State, string? Detail, string InstallDocsUrl, bool Checking);

/// <summary>
/// The agy account as last checked: state "ready" | "loginRequired" | "agyMissing" | "offline" | "unknown", the
/// signed-in e-mail (shown in Settings), the action in progress ("login" / "logout" / "switch") if any, what the
/// user should do or what went wrong (Hint), and a Google sign-in link agy reported (LoginUrl).
/// </summary>
internal sealed record UiAccountStatusMessage(string Type, string State, string? Account, bool Checking, string? Busy, string? Hint, string? LoginUrl);

/// <summary>One usage limit: model group, window ("weekly" / "5h"), percent left, reset time (ISO, null = not started).</summary>
internal sealed record UiQuotaLimitDto(string Group, string Window, int? PercentRemaining, string? ResetsAt);

/// <summary>The account's usage limits and AI credits from agy (`/quota`, `/credits`); Loading while a fetch runs.</summary>
internal sealed record UiQuotaStatusMessage(
    string Type,
    IReadOnlyList<UiQuotaLimitDto> Limits,
    string? Credits,
    string? UpgradeUrl,
    string? FetchedAt,
    bool Loading,
    string? Error);

/// <summary>Asks the user whether content that reaches outside the document may be written (see ActiveContentPolicy).</summary>
internal sealed record UiContentApprovalMessage(
    string Type,
    string Id,
    string Reason,
    string Content,
    string? Destination,
    string Where,
    bool CanWriteAsText,
    string Kind = "external");

internal sealed record UiContentApprovalClosedMessage(string Type, string Id);

internal sealed record UiSessionsListMessage(
    string Type,
    IReadOnlyList<SessionSummary> Sessions,
    string? ActiveSessionId,
    long TotalBytes);

internal sealed record UiSessionLoadedMessage(
    string Type,
    string? LinkedFolderPath,
    string[] LinkedFiles,
    IReadOnlyList<ChatMessage> Messages,
    bool HasSessionNotes = false);

internal sealed record UiModelsUpdatedMessage(string Type, IReadOnlyList<AgyModelOption> Models, string? DefaultModel = null);

internal sealed record UiToolsListMessage(
    string Type,
    string AppType,
    IReadOnlyList<SavedToolSummary> Tools,
    string LibraryDirectory);

internal sealed record UiToolCodeMessage(
    string Type,
    string ToolId,
    bool Found,
    string Code,
    bool IntegrityValid);

internal sealed record UiToolsActionResultMessage(
    string Type,
    bool Ok,
    string Message);

internal sealed record UiLogEntryMessage(
    string Type,
    ExecutionLogEntry Entry);

internal sealed record UiCopyResultMessage(
    string Type,
    bool Ok,
    string Message);

internal sealed record UiSkillsListMessage(
    string Type,
    string AppType,
    IReadOnlyList<SkillSummary> Skills,
    string LibraryDirectory,
    int EnabledCount,
    int EnabledBytes);

internal sealed record UiSkillContentMessage(
    string Type,
    string SkillId,
    bool Found,
    string DisplayName,
    string Summary,
    string Scope,
    bool IsBuiltIn,
    string Content);

internal sealed record UiSkillsActionResultMessage(
    string Type,
    bool Ok,
    string Message);

internal sealed record UiSessionNotesMessage(
    string Type,
    string SessionId,
    string Content,
    bool HasNotes);
