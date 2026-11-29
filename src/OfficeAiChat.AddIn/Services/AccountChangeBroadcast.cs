using System.IO;

namespace OfficeAiChat.AddIn.Services;

/// <summary>
/// Tells every chat pane — in this Office app and in the other ones (Word, Excel and PowerPoint are separate
/// processes) — that the agy account changed (sign-out, sign-in, account switch). agy's sign-in is shared by all of
/// them through the Windows credential store, but each pane runs its own agy process that keeps the old account in
/// memory and its own last check result: on the signal they restart agy and check again.
/// <para>
/// The signal is a small file under %LOCALAPPDATA%\OfficeAiChat rewritten on each change, watched with a
/// FileSystemWatcher (one per process). Its content names the sender so a pane can ignore its own change.
/// </para>
/// </summary>
internal static class AccountChangeBroadcast
{
    private const string FileName = "account-changed.signal";
    private static readonly object Gate = new();
    private static FileSystemWatcher? _watcher;
    private static event Action<string>? ChangedCore;
    private static string _lastSeen = string.Empty;

    private static string Directory =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeAiChat");

    /// <summary>Raised (on a thread-pool thread) with the sender id of a change made by any pane.</summary>
    public static event Action<string> Changed
    {
        add
        {
            lock (Gate)
            {
                ChangedCore += value;
                EnsureWatcher();
            }
        }
        remove
        {
            lock (Gate)
            {
                ChangedCore -= value;
            }
        }
    }

    /// <summary>Announces an account change made by the pane <paramref name="senderId"/>.</summary>
    public static void Notify(string senderId)
    {
        var content = $"{senderId}|{Environment.ProcessId}|{DateTime.UtcNow.Ticks}";
        try
        {
            System.IO.Directory.CreateDirectory(Directory);
            File.WriteAllText(Path.Combine(Directory, FileName), content);
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("account change signal could not be written", ex);
        }

        Raise(content); // panes of this process right away (the watcher may coalesce or lag)
    }

    private static void EnsureWatcher()
    {
        if (_watcher is not null)
        {
            return;
        }

        try
        {
            System.IO.Directory.CreateDirectory(Directory);
            var watcher = new FileSystemWatcher(Directory, FileName)
            {
                NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.Size | NotifyFilters.CreationTime | NotifyFilters.FileName
            };
            watcher.Changed += (_, _) => OnFileEvent();
            watcher.Created += (_, _) => OnFileEvent();
            watcher.Renamed += (_, _) => OnFileEvent();
            watcher.EnableRaisingEvents = true;
            _watcher = watcher;
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("account change watcher could not start", ex);
        }
    }

    private static void OnFileEvent()
    {
        string content;
        try
        {
            // The writer may still hold the file for a moment.
            Thread.Sleep(50);
            using var stream = new FileStream(Path.Combine(Directory, FileName), FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var reader = new StreamReader(stream);
            content = reader.ReadToEnd().Trim();
        }
        catch
        {
            return;
        }

        Raise(content);
    }

    private static void Raise(string content)
    {
        Action<string>? handlers;
        lock (Gate)
        {
            if (content.Length == 0 || string.Equals(content, _lastSeen, StringComparison.Ordinal))
            {
                return; // one change, several file events
            }

            _lastSeen = content;
            handlers = ChangedCore;
        }

        var sender = content.Split('|')[0];
        if (handlers is not null)
        {
            _ = Task.Run(() =>
            {
                foreach (var handler in handlers.GetInvocationList().Cast<Action<string>>())
                {
                    try { handler(sender); } catch { }
                }
            });
        }
    }
}
