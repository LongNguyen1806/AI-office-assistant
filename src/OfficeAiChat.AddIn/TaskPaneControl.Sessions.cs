using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using OfficeAiChat.Adapters;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.AddIn.Com;
using OfficeAiChat.AddIn.Services;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Agy;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Config;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using OfficeAiChat.Core.Skills;
using OfficeAiChat.Core.Tools;
using OfficeAiChat.UI;

namespace OfficeAiChat.AddIn;

public sealed partial class TaskPaneControl
{
    private async Task HandleSwitchSessionAsync(JsonElement root)
    {
        if (_controller is null || !root.TryGetProperty("sessionId", out var sidProp))
        {
            return;
        }

        var sid = sidProp.GetString();
        if (string.IsNullOrEmpty(sid))
        {
            return;
        }

        CancelActivePrompt();
        await _controller.UnpinAsync();
        if (_controller.SwitchToSession(sid))
        {
            SendSessionLoaded();
        }
    }

    private async Task HandleDeleteSessionAsync(JsonElement root)
    {
        if (!root.TryGetProperty("sessionId", out var delProp))
        {
            return;
        }

        var delId = delProp.GetString();
        if (string.IsNullOrEmpty(delId))
        {
            return;
        }

        var isDeletingActive = _controller?.ActiveSession.Id == delId;
        if (isDeletingActive)
        {
            CancelActivePrompt();
            if (_controller is not null)
            {
                await _controller.UnpinAsync();
            }
        }

        _sessionManager.DeleteSession(delId);
        if (isDeletingActive && _controller is not null)
        {
            _controller.StartNewSession();
            SendSessionLoaded();
        }

        SendSessionsList();
    }

    private void HandlePickFolder()
    {
        if (_controller is null)
        {
            return;
        }

        using var dlg = new FolderBrowserDialog
        {
            Description = "Chọn thư mục chứa tài liệu tham khảo cho AI",
            UseDescriptionForTitle = true
        };

        if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(dlg.SelectedPath))
        {
            // Adds to the folders/files already linked (never replaces them).
            _controller.AddLinkedPaths([dlg.SelectedPath]);
            SendFolderState();
        }
    }

    private void SendFolderState()
    {
        if (_controller is null)
        {
            return;
        }

        var linked = _controller.ActiveSession.LinkedFolderPath;
        SendToUi(new UiFolderUpdatedMessage("folderUpdated", linked, FolderScanner.ScanSupportedFiles(linked)));
    }

    private void HandlePickFile()
    {
        if (_controller is null)
        {
            return;
        }

        using var dlg = new OpenFileDialog
        {
            Title = "Chọn file liên kết cho AI (chọn được nhiều file)",
            Filter = "Tất cả file (*.*)|*.*",
            Multiselect = true,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) == DialogResult.OK && dlg.FileNames.Length > 0)
        {
            // Adds to the folders/files already linked (never replaces them).
            _controller.AddLinkedPaths(dlg.FileNames);
            SendFolderState();
        }
    }

    private void SendSessionLoaded()
    {
        if (_controller is null)
        {
            return;
        }

        var folder = _controller.ActiveSession.LinkedFolderPath;
        SendToUi(new UiSessionLoadedMessage(
            "sessionLoaded",
            folder,
            FolderScanner.ScanSupportedFiles(folder),
            _controller.ActiveSession.Messages.TakeLast(_settings.MaxUiMessages).ToList(),
            HasSessionNotes: _controller.HasActiveSessionNotes()));
    }

    private void SendSessionsList()
    {
        SendToUi(new UiSessionsListMessage(
            "sessionsList",
            _sessionManager.ListSessions(),
            _controller?.ActiveSession.Id,
            _sessionManager.GetTotalStorageBytes()));
    }

    private void SendSessionNotes()
    {
        if (_controller is null)
        {
            return;
        }

        var content = _controller.GetActiveSessionNotes();
        SendToUi(new UiSessionNotesMessage(
            "sessionNotesUpdated",
            _controller.ActiveSession.Id,
            content,
            !string.IsNullOrWhiteSpace(content)));
    }

    private void HandleSaveSessionNotes(JsonElement root)
    {
        if (_controller is null)
        {
            return;
        }

        var content = root.TryGetProperty("content", out var cProp) ? cProp.GetString() ?? string.Empty : string.Empty;
        var saved = _controller.SaveActiveSessionNotes(content, "full");
        SendToUi(new UiSessionNotesMessage(
            "sessionNotesUpdated",
            _controller.ActiveSession.Id,
            saved,
            !string.IsNullOrWhiteSpace(saved)));
    }

    private void HandleClearSessionNotes()
    {
        if (_controller is null)
        {
            return;
        }

        _controller.SaveActiveSessionNotes(string.Empty, "full");
        SendToUi(new UiSessionNotesMessage(
            "sessionNotesUpdated",
            _controller.ActiveSession.Id,
            string.Empty,
            false));
    }
}
