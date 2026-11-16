using System.Text.Json;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Agy;

/// <summary>
/// Parses NDJSON lines emitted by `agy --output-format stream-json`.
/// Supports agy 1.5.11 ("event": init / step_update / result) and legacy shapes.
/// </summary>
public static class StreamJsonParser
{
    public static AgyStreamEvent? ParseLine(string? line)
    {
        if (string.IsNullOrWhiteSpace(line))
        {
            return null;
        }

        var trimmed = line.Trim();
        if (!trimmed.StartsWith('{'))
        {
            return new AgyStreamEvent(trimmed, null, null, false);
        }

        try
        {
            using var doc = JsonDocument.Parse(trimmed);
            var root = doc.RootElement;

            var eventName = TryGetString(root, "event") ?? TryGetString(root, "type");
            var convId = TryGetString(root, "conversation_id")
                ?? TryGetString(root, "session_id")
                ?? TryGetString(root, "conversationId");

            if (string.Equals(eventName, "init", StringComparison.OrdinalIgnoreCase))
            {
                return convId is not null ? new AgyStreamEvent(null, convId, null, false) : null;
            }

            if (string.Equals(eventName, "step_update", StringComparison.OrdinalIgnoreCase)
                && root.TryGetProperty("step_update", out var step)
                && step.ValueKind == JsonValueKind.Object)
            {
                return ParseStepUpdate(step, convId);
            }

            if (string.Equals(eventName, "result", StringComparison.OrdinalIgnoreCase)
                && root.TryGetProperty("result", out var resultObj)
                && resultObj.ValueKind == JsonValueKind.Object)
            {
                return ParseResultEnvelope(resultObj, convId);
            }

            // Fallback for legacy / generic stream-json shapes
            var error = TryGetError(root);
            if (!string.IsNullOrEmpty(error))
            {
                return new AgyStreamEvent(null, convId, error, true);
            }

            var isDone = string.Equals(eventName, "result", StringComparison.OrdinalIgnoreCase)
                || string.Equals(eventName, "done", StringComparison.OrdinalIgnoreCase)
                || TryGetBool(root, "is_complete");

            var text = ExtractFallbackText(root, eventName);
            if (text is null && convId is null && !isDone)
            {
                return null;
            }

            return new AgyStreamEvent(text, convId, null, isDone);
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static AgyStreamEvent? ParseStepUpdate(JsonElement step, string? fallbackConvId)
    {
        var convId = TryGetString(step, "conversation_id") ?? fallbackConvId;
        var stepType = TryGetString(step, "step_type");

        if (!string.Equals(stepType, "agent_response", StringComparison.OrdinalIgnoreCase))
        {
            return convId is not null ? new AgyStreamEvent(null, convId, null, false) : null;
        }

        var delta = TryGetString(step, "text_delta");
        if (string.IsNullOrEmpty(delta) && convId is null)
        {
            return null;
        }

        return new AgyStreamEvent(delta, convId, null, false);
    }

    private static AgyStreamEvent ParseResultEnvelope(JsonElement resultObj, string? fallbackConvId)
    {
        var convId = TryGetString(resultObj, "conversation_id") ?? fallbackConvId;
        var status = TryGetString(resultObj, "status");
        var error = TryGetError(resultObj);

        if (string.Equals(status, "ERROR", StringComparison.OrdinalIgnoreCase) || !string.IsNullOrEmpty(error))
        {
            return new AgyStreamEvent(null, convId, error ?? "agy CLI trả về lỗi.", true);
        }

        // Only emit result.response as fallback if no deltas were streamed; caller deduplicates or uses fallback.
        var fullResponse = TryGetString(resultObj, "response");
        return new AgyStreamEvent(fullResponse, convId, null, true);
    }

    private static string? ExtractFallbackText(JsonElement root, string? type)
    {
        if (TryGetString(root, "text_delta") is { } td)
        {
            return td;
        }

        if (TryGetString(root, "delta") is { } delta)
        {
            return delta;
        }

        if (root.TryGetProperty("delta", out var deltaObj) && deltaObj.ValueKind == JsonValueKind.Object)
        {
            if (TryGetString(deltaObj, "text") is { } deltaText)
            {
                return deltaText;
            }
        }

        if (TryGetString(root, "text") is { } directText)
        {
            return directText;
        }

        if (TryGetString(root, "content") is { } contentText)
        {
            return contentText;
        }

        if (string.Equals(type, "result", StringComparison.OrdinalIgnoreCase))
        {
            return TryGetString(root, "result");
        }

        return null;
    }

    private static string? TryGetError(JsonElement root)
    {
        if (TryGetString(root, "error") is { } errStr)
        {
            return errStr;
        }

        if (root.TryGetProperty("error", out var errObj) && errObj.ValueKind == JsonValueKind.Object)
        {
            return TryGetString(errObj, "message") ?? errObj.GetRawText();
        }

        var type = TryGetString(root, "event") ?? TryGetString(root, "type");
        if (string.Equals(type, "error", StringComparison.OrdinalIgnoreCase))
        {
            return TryGetString(root, "message") ?? "Unknown agy CLI error.";
        }

        return null;
    }

    private static string? TryGetString(JsonElement el, string prop)
    {
        if (el.TryGetProperty(prop, out var val) && val.ValueKind == JsonValueKind.String)
        {
            return val.GetString();
        }

        return null;
    }

    private static bool TryGetBool(JsonElement el, string prop)
    {
        return el.TryGetProperty(prop, out var val) && val.ValueKind == JsonValueKind.True;
    }
}
