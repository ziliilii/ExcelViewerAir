using System.Diagnostics;
using System.IO;
using ExcelViewer.Controls;
using ExcelViewer.Model;

namespace ExcelViewer;

/// <summary>每个文件只缓存当前工作表。状态在 UI 线程提交，后台读取不修改已显示的数据。</summary>
internal sealed class WorkbookTab(string path)
{
    private static readonly SemaphoreSlim LoadSlots = new(2);
    private CancellationTokenSource? _load;
    private bool _checking;
    private bool _autoLoading;
    private bool _closed;
    private FileStamp? _loadedStamp;
    private FileStamp? _pendingStamp;
    private long _retryAfter;

    public string FilePath { get; } = path;
    public string Name => Path.GetFileName(FilePath);
    public List<string> Names { get; private set; } = [];
    public int Index { get; private set; } = -1;
    public Sheet? Sheet { get; private set; }
    public ExcelGrid.ViewPosition? Position { get; set; }
    private readonly Dictionary<string, SheetSizes> _sizes = new(StringComparer.OrdinalIgnoreCase);

    public SheetSizes? CurrentSizes
    {
        get
        {
            if (Sheet == null)
            {
                return null;
            }
            if (!_sizes.TryGetValue(Sheet.Name, out var sizes))
            {
                _sizes[Sheet.Name] = sizes = new();
            }
            return sizes;
        }
    }

    public string Query { get; set; } = "";
    public string Status { get; private set; } = "";
    public string? Error { get; private set; }
    public bool Loading => _load != null;

    // Excel 保存时可能用临时文件替换原路径。只检查元数据，连续两次一致才重读。
    private readonly record struct FileStamp(DateTime Modified, DateTime Created, long Length)
    {
        public static FileStamp Read(string path)
        {
            var info = new FileInfo(path);
            return new(info.LastWriteTimeUtc, info.CreationTimeUtc, info.Length);
        }
    }

    public async Task<bool> HasChangedAsync()
    {
        if (_closed || Loading || _checking || Environment.TickCount64 < _retryAfter)
        {
            return false;
        }

        _checking = true;
        try
        {
            var stamp = await Task.Run(() =>
            {
                try { return FileStamp.Read(FilePath); }
                catch (IOException) { return default; }
                catch (UnauthorizedAccessException) { return default; }
            });

            if (_closed || Loading)
            {
                return false;
            }

            if (stamp == _loadedStamp && Error == null)
            {
                _pendingStamp = null;
                return false;
            }

            var stable = stamp == _pendingStamp;
            _pendingStamp = stamp;
            return stable;
        }
        finally
        {
            _checking = false;
        }
    }

    // 返回 false 表示请求已被后来的操作取代，调用者不能再更新界面。
    public async Task<bool> LoadAsync(string? sheetName = null, bool automatic = false)
    {
        if (_closed)
        {
            return false;
        }

        _load?.Cancel();
        _autoLoading = automatic;
        using var cts = new CancellationTokenSource();
        _load = cts;
        var token = cts.Token;
        var wanted = sheetName ?? (Index >= 0 ? Names[Index] : null);
        var started = Stopwatch.GetTimestamp();
        try
        {
            var rejectEmpty = automatic && Sheet != null;
            var data = await Task.Run(() => ReadAsync(wanted, rejectEmpty, token), token);
            token.ThrowIfCancellationRequested();

            if (Index < 0 || !StringComparer.OrdinalIgnoreCase.Equals(Names[Index], data.Names[data.Index]))
            {
                Position = null;
            }

            (Names, Index, Sheet, _loadedStamp) = data;
            _pendingStamp = null;
            _retryAfter = 0;
            Error = null;
            Status = automatic ? $"已刷新 {DateTime.Now:HH:mm:ss}"
                : $"打开耗时 {Stopwatch.GetElapsedTime(started).TotalMilliseconds:F0} ms";
        }
        catch (Exception) when (token.IsCancellationRequested)
        {
            return false;
        }
        catch (Exception ex)
        {
            Error = ex.Message;
            Status = Sheet == null ? "打开失败" : "刷新失败，保留上次内容";
            _retryAfter = Environment.TickCount64 + 4000;
        }
        finally
        {
            if (_load == cts)
            {
                _load = null;
            }
        }

        return true;
    }

    private async Task<(List<string> Names, int Index, Sheet Sheet, FileStamp Stamp)> ReadAsync(
        string? wanted, bool rejectEmpty, CancellationToken token)
    {
        // 批量打开时限制同时解析的大表数量，每次读取使用独立的字符串池。
        await LoadSlots.WaitAsync(token).ConfigureAwait(false);
        try
        {
            var stamp = FileStamp.Read(FilePath);
            if (rejectEmpty && stamp.Length == 0)
            {
                throw new IOException("文件暂时为空");
            }

            var names = WorkbookLoader.ReadSheetNames(FilePath);
            token.ThrowIfCancellationRequested();
            var index = wanted == null ? 0 : names.FindIndex(n => StringComparer.OrdinalIgnoreCase.Equals(n, wanted));
            index = Math.Max(0, index);
            var sheet = WorkbookLoader.LoadSheet(FilePath, index, new StringPool(), token);
            if (FileStamp.Read(FilePath) != stamp)
            {
                throw new IOException("文件正在保存");
            }

            return (names, index, sheet, stamp);
        }
        finally
        {
            LoadSlots.Release();
        }
    }

    public void PauseRefresh()
    {
        _pendingStamp = null;
        if (_autoLoading)
        {
            _load?.Cancel();
        }
    }

    public void Close()
    {
        _closed = true;
        _load?.Cancel();
    }
}
