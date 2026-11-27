using System.Diagnostics;
using System.Text.Json;

namespace ImageClassification.Nas;

/// <summary>
/// 背景執行 BackupScript（例如推到另一台 NAS），不擋下一張卡的匯入。
/// - Request(來源根目錄, 資料夾)：匯入完成後呼叫，立即返回。來源跟著當時的儲存目標走，
///   只比對這張卡寫入的「品牌/型號/日期」資料夾（目標可能是一整個照片庫，不能整棵掃）。
/// - 待備援清單存在 backup-pending.json：失敗或服務重啟都不會漏。
/// - 單一工作執行緒；執行中又收到請求，就在這輪結束後再補跑一輪（新檔一個都不漏）。
/// - 失敗每 BackupRetryMinutes 分鐘重試，第一次失敗與補完各通知一次。
/// - 服務啟動時對預設 OutputPath 全量補跑一次（腳本只新增，重跑無害）。
/// </summary>
public sealed class Backup
{
    private readonly Settings _settings;
    private readonly Notifier _notifier;
    private readonly string _pendingFile;
    private readonly string _dirsFile;
    private readonly AutoResetEvent _signal = new(false);
    private readonly object _gate = new();
    /// <summary>來源根目錄 → 要比對的相對資料夾；null＝整個根目錄。</summary>
    private readonly Dictionary<string, HashSet<string>?> _jobs = new();
    private bool _requested;
    private bool _failing;
    private DateTime _nextRetry = DateTime.MaxValue;
    private Thread? _worker;

    public Backup(Settings settings, Notifier notifier, string appDir)
    {
        _settings = settings;
        _notifier = notifier;
        _pendingFile = Path.Combine(appDir, "backup-pending.json");
        _dirsFile = Path.Combine(appDir, "backup-dirs.txt");
    }

    public bool Enabled => !string.IsNullOrWhiteSpace(_settings.BackupScript);

    /// <summary>背景是否正在跑或排著要跑（給狀態顯示用）。</summary>
    public bool Busy { get; private set; }

    public void Start(CancellationToken ct)
    {
        if (!Enabled) return;
        LoadPending();
        _worker = new Thread(() => Loop(ct)) { IsBackground = true, Name = "backup" };
        _worker.Start();
        Request(_settings.OutputPath, null);
    }

    /// <param name="root">來源根目錄（匯入時的儲存目標）。</param>
    /// <param name="dirs">相對於 root 的資料夾；null＝整個 root。</param>
    public void Request(string root, IEnumerable<string>? dirs)
    {
        if (!Enabled) return;
        lock (_gate)
        {
            if (dirs is null) _jobs[root] = null;
            else if (!_jobs.TryGetValue(root, out var set)) _jobs[root] = new HashSet<string>(dirs, StringComparer.Ordinal);
            else set?.UnionWith(dirs);
            _requested = true;
            SavePending();
        }
        _signal.Set();
    }

    private void Loop(CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            var wait = _nextRetry == DateTime.MaxValue
                ? Timeout.InfiniteTimeSpan
                : TimeSpan.FromMilliseconds(Math.Max(0, (_nextRetry - DateTime.Now).TotalMilliseconds));
            WaitHandle.WaitAny(new[] { _signal, ct.WaitHandle }, wait);
            if (ct.IsCancellationRequested) return;

            List<(string Root, string[]? Dirs)> batch;
            lock (_gate)
            {
                var due = _nextRetry != DateTime.MaxValue && DateTime.Now >= _nextRetry;
                if (!_requested && !due) continue;
                _requested = false;
                batch = _jobs.Select(j => (j.Key, j.Value?.ToArray())).ToList();
            }

            Busy = true;
            var ok = true;
            foreach (var (root, dirs) in batch)
            {
                if (ct.IsCancellationRequested) return;
                if (RunOnce(root, dirs, ct)) Done(root, dirs);
                else ok = false;
            }
            Busy = false;
            if (ct.IsCancellationRequested) return;

            if (ok)
            {
                _nextRetry = DateTime.MaxValue;
                if (_failing) _notifier.Send("✅ 先前失敗的備援已補完。");
                _failing = false;
                // 這輪執行中又有新請求：_requested 仍為 true，下一圈立刻再跑。
                lock (_gate) if (_requested) _signal.Set();
            }
            else
            {
                _nextRetry = DateTime.Now.AddMinutes(_settings.BackupRetryMinutes);
                if (!_failing) _notifier.Send($"⚠️ 備援失敗，會每 {_settings.BackupRetryMinutes} 分鐘重試，詳情看日誌。");
                _failing = true;
            }
        }
    }

    /// <summary>從待備援清單移除這輪做完的部分；執行期間新加的資料夾留著。</summary>
    private void Done(string root, string[]? dirs)
    {
        lock (_gate)
        {
            if (!_jobs.TryGetValue(root, out var set)) return;
            if (dirs is null)
            {
                if (set is null) _jobs.Remove(root);
            }
            else if (set is not null)
            {
                set.ExceptWith(dirs);
                if (set.Count == 0) _jobs.Remove(root);
            }
            SavePending();
        }
    }

    private void LoadPending()
    {
        try
        {
            if (!File.Exists(_pendingFile)) return;
            var saved = JsonSerializer.Deserialize<Dictionary<string, string[]?>>(File.ReadAllText(_pendingFile));
            if (saved is null) return;
            lock (_gate)
            {
                foreach (var (root, dirs) in saved)
                    _jobs[root] = dirs is null ? null : new HashSet<string>(dirs, StringComparer.Ordinal);
            }
            if (saved.Count > 0) Log.Info($"上次未完成的備援：{string.Join("、", saved.Keys)}");
        }
        catch (Exception ex)
        {
            Log.Warn($"讀取 {_pendingFile} 失敗: {ex.Message}");
        }
    }

    private void SavePending()
    {
        try
        {
            if (_jobs.Count == 0) { File.Delete(_pendingFile); return; }
            var json = JsonSerializer.Serialize(_jobs.ToDictionary(j => j.Key, j => j.Value?.OrderBy(d => d, StringComparer.Ordinal).ToArray()),
                new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping });
            File.WriteAllText(_pendingFile + ".tmp", json);
            File.Move(_pendingFile + ".tmp", _pendingFile, true);
        }
        catch (Exception ex)
        {
            Log.Warn($"寫入 {_pendingFile} 失敗: {ex.Message}");
        }
    }

    private bool RunOnce(string root, string[]? dirs, CancellationToken ct)
    {
        Log.Info($"背景備援開始 {root}{(dirs is null ? "" : $"（{dirs.Length} 個資料夾）")}");
        Status.Instance.BackupStarted();
        var started = DateTime.Now;
        string? lastLine = null;
        int code;
        try
        {
            // nice 19：讓備援讓出 CPU 給下一張卡的匯入。DSM 沒有 ionice。
            var psi = new ProcessStartInfo("/usr/bin/nice") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var a in new[] { "-n", "19", "/bin/sh", _settings.BackupScript }) psi.ArgumentList.Add(a);
            psi.Environment["BACKUP_SRC"] = root;
            if (dirs is not null)
            {
                File.WriteAllLines(_dirsFile, dirs);
                psi.Environment["BACKUP_DIRS"] = _dirsFile;
            }
            using var p = Process.Start(psi)!;
            p.OutputDataReceived += (_, e) =>
            {
                if (string.IsNullOrWhiteSpace(e.Data)) return;
                lastLine = e.Data;
                Status.Instance.BackupLine(e.Data);
                Log.Info($"  backup: {e.Data}");
            };
            p.ErrorDataReceived += (_, e) => { if (!string.IsNullOrWhiteSpace(e.Data)) Log.Warn($"  backup: {e.Data}"); };
            p.BeginOutputReadLine();
            p.BeginErrorReadLine();
            using (ct.Register(() => { try { p.Kill(true); } catch { /* 已結束 */ } }))
            {
                p.WaitForExit();
            }
            code = p.ExitCode;
        }
        catch (Exception ex)
        {
            Log.Error($"備援無法執行: {ex.Message}");
            Status.Instance.BackupFinished(false, DateTime.Now.AddMinutes(_settings.BackupRetryMinutes));
            return false;
        }

        var secs = (DateTime.Now - started).TotalSeconds;
        if (code != 0)
        {
            Log.Warn($"背景備援失敗，結束碼 {code}");
            Status.Instance.BackupFinished(false, DateTime.Now.AddMinutes(_settings.BackupRetryMinutes));
            return false;
        }
        Status.Instance.BackupFinished(true, null);

        Log.Info($"背景備援完成（{secs:F0} 秒）");
        // 只有真的傳了東西才通知；腳本最後一行是「新增 N 個…」，沒東西要傳時是「要傳 0 個」。
        if (lastLine is not null && !lastLine.Contains("要傳 0 個 "))
        {
            _notifier.Send($"☁️ 備援完成：{lastLine}（{secs / 60:F0} 分鐘）");
        }
        return true;
    }
}
