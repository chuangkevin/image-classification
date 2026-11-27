using System.Text.Json;
using System.Text.Json.Nodes;

namespace ImageClassification.Nas;

/// <summary>
/// 儲存目標：網頁上選的輸出根目錄與常用清單，存在 target.json，服務重啟後沿用。
/// 只能選 TargetRoots 底下、已存在的資料夾（不跟隨符號連結、不進 @eaDir／#recycle 這類系統資料夾）；
/// sd-import.ini 的 OutputPath 是預設值，永遠可以選回去。
/// 換目標只影響下一張卡，正在複製的卡用開始時的目標做完。
/// </summary>
public sealed class Target
{
    public static Target Instance { get; private set; } = null!;
    private const int MaxRecent = 8;
    private const int MaxListing = 2000;

    private readonly object _gate = new();
    private readonly string _file;
    private readonly string _default;
    private readonly string[] _roots;
    private string _current;
    private readonly List<string> _recent = new();

    private Target(Settings settings, string appDir)
    {
        _file = Path.Combine(appDir, "target.json");
        _default = Normalize(settings.OutputPath) ?? settings.OutputPath;
        _roots = settings.TargetRoots.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(Normalize).OfType<string>().Distinct().ToArray();
        _current = _default;
    }

    public static void Init(Settings settings, string appDir)
    {
        var t = new Target(settings, appDir);
        t.Load();
        Instance = t;
    }

    public string Current { get { lock (_gate) return _current; } }

    private void Load()
    {
        try
        {
            if (!File.Exists(_file)) return;
            var json = JsonNode.Parse(File.ReadAllText(_file));
            foreach (var n in json?["recent"]?.AsArray() ?? new JsonArray())
            {
                if (n?.GetValue<string>() is { } p && Validate(p, out var ok, out _) && !_recent.Contains(ok!)) _recent.Add(ok!);
            }
            var cur = json?["current"]?.GetValue<string>();
            if (cur is null) return;
            if (Validate(cur, out var c, out var why)) _current = c!;
            else Log.Warn($"記住的儲存目標 {cur} 不能用（{why}），改用預設 {_default}");
        }
        catch (Exception ex)
        {
            Log.Warn($"讀取 {_file} 失敗: {ex.Message}");
        }
    }

    /// <summary>選定新目標並寫進 target.json。</summary>
    public bool Set(string path, out string? error)
    {
        if (!Validate(path, out var p, out error)) return false;
        lock (_gate)
        {
            var old = _current;
            _current = p!;
            _recent.Remove(p!);
            _recent.Insert(0, p!);
            while (_recent.Count > MaxRecent) _recent.RemoveAt(_recent.Count - 1);
            Save();
            if (old != p) Log.Info($"儲存目標改為 {p}（下一張卡開始生效）");
        }
        return true;
    }

    /// <summary>從常用清單移除（不影響目前的目標）。</summary>
    public void Forget(string path)
    {
        lock (_gate)
        {
            if (Normalize(path) is { } p && _recent.Remove(p)) Save();
        }
    }

    private void Save()
    {
        try
        {
            var json = new JsonObject
            {
                ["current"] = _current,
                ["recent"] = new JsonArray(_recent.Select(r => (JsonNode?)r).ToArray()),
            };
            File.WriteAllText(_file + ".tmp", json.ToJsonString(new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            }));
            File.Move(_file + ".tmp", _file, true);
        }
        catch (Exception ex)
        {
            Log.Warn($"寫入 {_file} 失敗: {ex.Message}");
        }
    }

    public object Snapshot()
    {
        lock (_gate)
        {
            return new { current = _current, @default = _default, recent = _recent.ToArray(), roots = _roots };
        }
    }

    /// <summary>列出資料夾底下的子資料夾；path 空白時列出可選的根目錄。</summary>
    public object List(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return new
            {
                path = (string?)null,
                parent = (string?)null,
                dirs = _roots.Where(System.IO.Directory.Exists).Select(r => new { name = r, path = r }).ToArray(),
            };
        }
        if (!Browsable(path, out var p, out var error)) return new { error };
        var dirs = new DirectoryInfo(p!).EnumerateDirectories()
            .Where(d => !IsSystemName(d.Name) && d.LinkTarget is null)
            .Select(d => d.Name)
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .Take(MaxListing)
            .Select(n => new { name = n, path = p + "/" + n })
            .ToArray();
        return new { path = p, parent = _roots.Contains(p) ? null : Path.GetDirectoryName(p), dirs };
    }

    private bool Validate(string path, out string? normalized, out string? error)
    {
        normalized = Normalize(path);
        if (normalized is not null && normalized == _default) { error = null; return true; }
        return Browsable(path, out normalized, out error);
    }

    /// <summary>在 TargetRoots 底下、存在、路徑上沒有符號連結或系統資料夾。</summary>
    private bool Browsable(string path, out string? normalized, out string? error)
    {
        normalized = Normalize(path);
        error = null;
        if (normalized is null) { error = "路徑必須是絕對路徑"; return false; }
        var p = normalized;
        var root = _roots.FirstOrDefault(r => p == r || p.StartsWith(r + "/", StringComparison.Ordinal));
        if (root is null) { error = $"只能選 {string.Join("、", _roots)} 底下的資料夾"; return false; }
        if (!System.IO.Directory.Exists(p)) { error = "資料夾不存在"; return false; }

        var walk = root;
        if (new DirectoryInfo(walk).LinkTarget is not null) { error = "不能選符號連結"; return false; }
        foreach (var part in p[root.Length..].Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (IsSystemName(part)) { error = "不能選系統資料夾"; return false; }
            walk += "/" + part;
            if (new DirectoryInfo(walk).LinkTarget is not null) { error = "不能選符號連結"; return false; }
        }
        return true;
    }

    private static bool IsSystemName(string name) =>
        name.StartsWith('.') || name.StartsWith('@') || name.StartsWith('#');

    private static string? Normalize(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return null;
        path = path.Trim();
        if (!path.StartsWith('/')) return null;
        var full = Path.GetFullPath(path).TrimEnd('/');
        return full.Length == 0 ? "/" : full;
    }
}
