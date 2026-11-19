using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Config;

namespace OfficeAiChat.AddIn;

internal sealed record UiInitMessage(
    string Type,
    string AppType,
    AppSettings Settings,
    string? LinkedFolderPath,
    string[] LinkedFiles,
    IReadOnlyList<ChatMessage> Messages,
    PinnedSelection? CurrentPin = null);

internal sealed record UiPinUpdatedMessage(string Type, PinnedSelection? Pin);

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

internal sealed record UiSessionsListMessage(
    string Type,
    IReadOnlyList<SessionSummary> Sessions,
    string? ActiveSessionId,
    long TotalBytes);

internal sealed record UiSessionLoadedMessage(
    string Type,
    string? LinkedFolderPath,
    string[] LinkedFiles,
    IReadOnlyList<ChatMessage> Messages);

internal sealed record UiModelsUpdatedMessage(string Type, IReadOnlyList<AgyModelOption> Models);
