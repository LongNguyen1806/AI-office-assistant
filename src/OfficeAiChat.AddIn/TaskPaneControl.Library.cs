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
    private void SendToolsList()
    {
        var tools = SharedToolLibrary.ListTools(_hostAppType, includeDisabled: true);
        SendToUi(new UiToolsListMessage(
            "toolsList",
            _hostAppName,
            tools,
            SharedToolLibrary.GetAppDirectory(_hostAppType)));
    }

    private void HandleGetToolCode(JsonElement root)
    {
        var toolId = root.TryGetProperty("toolId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(toolId))
        {
            return;
        }

        var result = SharedToolLibrary.TryReadToolCode(_hostAppType, toolId.Trim());
        SendToUi(new UiToolCodeMessage(
            "toolCode",
            toolId.Trim(),
            result.Found,
            result.Code,
            result.IntegrityValid));
    }

    private void HandleToggleToolEnabled(JsonElement root)
    {
        var toolId = root.TryGetProperty("toolId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(toolId) ||
            !root.TryGetProperty("enabled", out var enProp) ||
            enProp.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
        {
            return;
        }

        var updated = SharedToolLibrary.SetEnabled(_hostAppType, toolId.Trim(), enProp.GetBoolean());
        SendToolsList();
        if (updated is not null)
        {
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                true,
                updated.Status == ToolLifecycleStatus.Disabled
                    ? $"Đã tắt công cụ '{updated.Name}'."
                    : $"Đã bật lại công cụ '{updated.Name}'."));
        }
    }

    private void HandleDeleteTool(JsonElement root)
    {
        var toolId = root.TryGetProperty("toolId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(toolId))
        {
            return;
        }

        var trimmedId = toolId.Trim();
        bool deleted = SharedToolLibrary.DeleteTool(_hostAppType, trimmedId);
        SendToolsList();
        SendToUi(new UiToolsActionResultMessage(
            "toolsActionResult",
            deleted,
            deleted
                ? $"Đã xóa công cụ '{trimmedId}'."
                : $"Không tìm thấy công cụ '{trimmedId}'."));
    }

    private void HandleExportTools()
    {
        var pkg = SharedToolLibrary.ExportPackage(_hostAppType, verifiedAndPinnedOnly: false);
        if (pkg.Tools.Count == 0)
        {
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                false,
                $"Chưa có công cụ {_hostAppName} hợp lệ nào để xuất."));
            return;
        }

        using var dlg = new SaveFileDialog
        {
            Title = $"Xuất kho công cụ {_hostAppName}",
            Filter = "Gói công cụ Office AI (*.json)|*.json",
            FileName = $"office-ai-tools-{OfficeToolLibraryStore.AppFolder(_hostAppType)}-{DateTime.Now:yyyyMMdd}.json",
            AddExtension = true,
            DefaultExt = "json"
        };

        if (dlg.ShowDialog(this) != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.FileName))
        {
            return;
        }

        try
        {
            var json = JsonSerializer.Serialize(pkg, ToolPackageJsonOptions);
            File.WriteAllText(dlg.FileName, json, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                true,
                $"Đã xuất {pkg.Tools.Count} công cụ {_hostAppName} ra file '{Path.GetFileName(dlg.FileName)}'."));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("ExportTools error", ex);
            SendToUi(new UiToolsActionResultMessage("toolsActionResult", false, $"Lỗi khi xuất file: {ex.Message}"));
        }
    }

    private void HandleImportTools()
    {
        using var dlg = new OpenFileDialog
        {
            Title = $"Nhập gói công cụ {_hostAppName}",
            Filter = "Gói công cụ Office AI (*.json)|*.json",
            Multiselect = false,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.FileName))
        {
            return;
        }

        try
        {
            const long maxPackageBytes = 5 * 1024 * 1024;
            var info = new FileInfo(dlg.FileName);
            if (info.Length > maxPackageBytes)
            {
                SendToUi(new UiToolsActionResultMessage(
                    "toolsActionResult",
                    false,
                    "File gói công cụ vượt quá giới hạn 5 MB."));
                return;
            }

            var rawJson = File.ReadAllText(dlg.FileName, Encoding.UTF8);
            var pkg = JsonSerializer.Deserialize<ExportedToolPackage>(rawJson, ToolPackageJsonOptions);
            if (pkg is null || pkg.Tools is not { Count: > 0 })
            {
                SendToUi(new UiToolsActionResultMessage(
                    "toolsActionResult",
                    false,
                    "File .json không chứa công cụ hợp lệ nào."));
                return;
            }

            if (pkg.AppType != _hostAppType)
            {
                SendToUi(new UiToolsActionResultMessage(
                    "toolsActionResult",
                    false,
                    $"File này dành cho {pkg.AppType}, không thể nhập vào kho {_hostAppName}."));
                return;
            }

            var report = SharedToolLibrary.ImportPackageDetailed(pkg, overwriteExisting: false);
            SendToolsList();
            SendToUi(new UiToolsActionResultMessage(
                "toolsActionResult",
                report.Imported > 0,
                $"Đã nhập {report.Imported} công cụ (bỏ qua {report.SkippedExisting} đã có, từ chối {report.RejectedInvalid} không đạt an toàn/SHA-256)."));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("ImportTools error", ex);
            SendToUi(new UiToolsActionResultMessage("toolsActionResult", false, $"Không đọc được file gói công cụ: {ex.Message}"));
        }
    }

    private void HandleRestoreSeedTools()
    {
        int restored = BundledOfficeToolSeeds.RestoreMissing(SharedToolLibrary, _hostAppType);
        SendToolsList();
        SendToUi(new UiToolsActionResultMessage(
            "toolsActionResult",
            true,
            restored > 0
                ? $"Đã khôi phục {restored} công cụ mẫu cho {_hostAppName}."
                : $"Tất cả công cụ mẫu của {_hostAppName} đã có sẵn trong kho."));
    }

    private void HandleCopyText(JsonElement root)
    {
        var text = root.TryGetProperty("text", out var tProp) ? tProp.GetString() : null;
        if (string.IsNullOrEmpty(text))
        {
            SendToUi(new UiCopyResultMessage("copyResult", false, "Không có nội dung log để sao chép."));
            return;
        }

        try
        {
            Clipboard.SetText(text);
            SendToUi(new UiCopyResultMessage("copyResult", true, "Đã sao chép nhật ký vào Clipboard."));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("CopyText error", ex);
            SendToUi(new UiCopyResultMessage("copyResult", false, $"Không sao chép được: {ex.Message}"));
        }
    }

    private void SendSkillsList()
    {
        var skills = SharedSkillLibrary.ListSkills(_hostAppType);
        var enabled = skills.Where(s => s.Enabled).ToList();
        SendToUi(new UiSkillsListMessage(
            "skillsList",
            _hostAppName,
            skills,
            SharedSkillLibrary.RootDirectory,
            enabled.Count,
            enabled.Sum(s => s.ContentBytes)));
    }

    private void HandleGetSkillContent(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return;
        }

        var res = SharedSkillLibrary.ReadSkillContent(skillId.Trim());
        SendToUi(new UiSkillContentMessage(
            "skillContent",
            res.SkillId,
            res.Found,
            res.DisplayName,
            res.Summary,
            res.Scope,
            res.IsBuiltIn,
            res.Content));
    }

    private void HandleToggleSkillEnabled(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(skillId) ||
            !root.TryGetProperty("enabled", out var enProp) ||
            enProp.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
        {
            return;
        }

        var res = SharedSkillLibrary.SetSkillEnabled(skillId.Trim(), enProp.GetBoolean());
        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
    }

    private void HandleSaveCustomSkill(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        var scope = root.TryGetProperty("scope", out var scProp) ? scProp.GetString() : SkillScope.FromAppType(_hostAppType);
        var displayName = root.TryGetProperty("displayName", out var dnProp) ? dnProp.GetString() : string.Empty;
        var summary = root.TryGetProperty("summary", out var smProp) ? smProp.GetString() : string.Empty;
        var content = root.TryGetProperty("content", out var ctProp) ? ctProp.GetString() : string.Empty;
        var enableNow = !root.TryGetProperty("enabled", out var enProp) || enProp.ValueKind != JsonValueKind.False;

        var res = SharedSkillLibrary.SaveCustomSkill(new SaveCustomSkillRequest
        {
            SkillId = string.IsNullOrWhiteSpace(skillId) ? null : skillId.Trim(),
            Scope = string.IsNullOrWhiteSpace(scope) ? SkillScope.FromAppType(_hostAppType) : scope.Trim(),
            DisplayName = displayName ?? string.Empty,
            Summary = summary ?? string.Empty,
            Content = content ?? string.Empty,
            EnableImmediately = enableNow
        });

        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
    }

    private void HandleDeleteCustomSkill(JsonElement root)
    {
        var skillId = root.TryGetProperty("skillId", out var idProp) ? idProp.GetString() : null;
        if (string.IsNullOrWhiteSpace(skillId))
        {
            return;
        }

        var res = SharedSkillLibrary.DeleteCustomSkill(skillId.Trim());
        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
    }

    private void HandleImportSkillFile()
    {
        using var dlg = new OpenFileDialog
        {
            Title = $"Nhập Skill Markdown cho {_hostAppName}",
            Filter = "Markdown Skill (*.md)|*.md|Tất cả file (*.*)|*.*",
            Multiselect = false,
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.FileName))
        {
            return;
        }

        try
        {
            const long maxImportBytes = 512 * 1024;
            var fi = new FileInfo(dlg.FileName);
            if (!fi.Exists || fi.Length > maxImportBytes)
            {
                SendToUi(new UiSkillsActionResultMessage("skillsActionResult", false, "File skill vượt quá kích thước cho phép (512 KB)."));
                return;
            }

            var raw = File.ReadAllText(dlg.FileName, new UTF8Encoding(false));
            var (fmName, fmDesc) = OfficeSkillLibraryStore.TryParseFrontmatter(raw);
            var fallbackFileName = Path.GetFileNameWithoutExtension(dlg.FileName);
            if (string.Equals(fallbackFileName, "SKILL", StringComparison.OrdinalIgnoreCase))
            {
                fallbackFileName = Path.GetFileName(Path.GetDirectoryName(dlg.FileName)) ?? "skill-nhap";
            }

            var res = SharedSkillLibrary.SaveCustomSkill(new SaveCustomSkillRequest
            {
                Scope = SkillScope.FromAppType(_hostAppType),
                DisplayName = fmName ?? fallbackFileName,
                Summary = fmDesc ?? $"Đã nhập từ {Path.GetFileName(dlg.FileName)}.",
                Content = raw,
                EnableImmediately = true
            });

            SendSkillsList();
            SendToUi(new UiSkillsActionResultMessage("skillsActionResult", res.Ok, res.Message));
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("ImportSkillFile error", ex);
            SendToUi(new UiSkillsActionResultMessage("skillsActionResult", false, $"Không đọc được file skill: {ex.Message}"));
        }
    }

    private void HandleResetDefaultSkills()
    {
        var count = SharedSkillLibrary.ResetDefaultsForApp(_hostAppType);
        SendSkillsList();
        SendToUi(new UiSkillsActionResultMessage(
            "skillsActionResult",
            true,
            count > 0
                ? $"Đã khôi phục {count} công tắc skill mặc định cho {_hostAppName}."
                : $"Toàn bộ skill của {_hostAppName} đã đang ở trạng thái mặc định."));
    }
}
