using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Windows;

namespace ExcelViewer;

/// <summary>
/// 文件身份：把「同一个表」的各种写法归一成同一个键。
///
/// 归一化做三件事：去掉首尾引号与空格、按当前目录补成完整路径、按文件自身的符号链接指向真实文件。
/// 不做的事：8.3 短文件名（<c>PROGRA~1</c>）与父目录上的 junction 都不展开 ——
/// 那要按文件句柄取「卷 + 文件 ID」才准；配表场景里同一个文件基本就是同一条路径，
/// 先用路径比，判不出来的情况只是"没去掉重"，不会张冠李戴。
/// </summary>
internal static class FileKey
{
    /// <summary>归一路径。同一个文件的两种写法会得到相同的字符串（大小写由比较方决定）。</summary>
    public static string Of(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return string.Empty;
        }

        var full = path.Trim().Trim('"');

        try
        {
            full = Path.GetFullPath(full);
        }
        catch (Exception)
        {
            // 非法路径（超长、含非法字符）就按原样当键：至少它和自己能对上
        }

        try
        {
            if (File.Exists(full) && File.ResolveLinkTarget(full, returnFinalTarget: true) is { } target)
            {
                full = Path.GetFullPath(target.FullName);
            }
        }
        catch (Exception)
        {
            // 解析链接失败不影响用路径本身当键
        }

        return full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    }
}

/// <summary>一次转交所有文件，先在启动进程中展开相对路径。空列表表示只激活窗口。</summary>
internal sealed record OpenRequest(string[] Paths)
{
    public static OpenRequest? FromCommandLine(string[] args)
    {
        // 自检、探针和 SVN 比对必须在自己的进程里运行。
        if (args.Any(a => a.StartsWith('-')))
        {
            return null;
        }

        return new OpenRequest(args.Where(a => !string.IsNullOrWhiteSpace(a)).Select(FileKey.Of).ToArray());
    }

    // 沿用单文件的行协议，每个路径独立编码。
    public string Encode() => Paths.Length == 0 ? "none"
        : "view\t" + string.Join('\t', Paths.Select(path => Convert.ToBase64String(Encoding.UTF8.GetBytes(path))));

    public static OpenRequest? Decode(string? line)
    {
        if (string.IsNullOrWhiteSpace(line))
        {
            return null;
        }

        if (line.Equals("none", StringComparison.OrdinalIgnoreCase))
        {
            return new OpenRequest([]);
        }

        if (!line.StartsWith("view\t", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        try
        {
            var paths = line[5..].Split('\t').Select(part => Encoding.UTF8.GetString(Convert.FromBase64String(part))).ToArray();
            return paths.Any(string.IsNullOrWhiteSpace) ? null : new OpenRequest(paths);
        }
        catch (FormatException)
        {
            return null;
        }
    }
}

/// <summary>
/// 单实例：让「同一个表重复打开」落到同一个窗口上。
///
/// 做法是一个命名互斥体加一条命名管道：
///   * 第一个启动的进程抢到互斥体，成为「主持进程」，开一条管道开始接活；
///   * 后来启动的进程抢不到互斥体，就把「要打开哪个文件」写成一行交给主持进程，然后自己退出。
/// 主持进程在同一窗口里打开或选中对应的文件标签。
///
/// 三个必须守住的点：
///   1. 抢不到主持权又连不上通道（对方正在退出/卡住）时必须能自己开窗，不能什么都不弹；
///   2. 请求必须在 UI 线程上处理（开窗、定位都得在 UI 线程）；
///   3. 自检 / 探针 / 改动比对一律不参与，否则 <c>--probe</c> 之类会把自己的窗口塞给别人才跑不下去。
/// </summary>
internal sealed class SingleInstance : IDisposable
{
    /// <summary>主持进程的互斥体。Local\ 作用域＝按登录会话隔离，多用户各开各的互不干扰。</summary>
    public const string HostMutexName = @"Local\ExcelViewer.Host.v1";

    /// <summary>请求通道的名字。</summary>
    public const string RequestPipeName = "ExcelViewer.Open.v1";

    private readonly Mutex _mutex;
    private readonly string _pipeName;
    private readonly CancellationTokenSource _stop = new();

    private bool _ownsMutex;
    private bool _disposed;

    public SingleInstance(string mutexName = HostMutexName, string pipeName = RequestPipeName)
    {
        _pipeName = pipeName;
        _mutex = new Mutex(initiallyOwned: false, mutexName);
    }

    /// <summary>本进程是不是主持进程。</summary>
    public bool IsHost => _ownsMutex;

    /// <summary>
    /// 抢主持进程的身份。抢到就由本进程开通道、接收后来者交过来的请求；抢不到返回 false。
    /// </summary>
    public bool TryBecomeHost()
    {
        if (_ownsMutex)
        {
            return true;
        }

        if (_disposed)
        {
            return false;
        }

        try
        {
            _ownsMutex = _mutex.WaitOne(0);
        }
        catch (AbandonedMutexException)
        {
            // 上一个主持进程被强杀：互斥体是「被遗弃」状态，所有权已经转过来了
            _ownsMutex = true;
        }

        return _ownsMutex;
    }

    /// <summary>开始接收请求。<paramref name="handle"/> 在 UI 线程上被调用。</summary>
    public void StartHosting(Action<OpenRequest> handle)
    {
        if (!_ownsMutex || _disposed)
        {
            return;
        }

        var thread = new Thread(() => AcceptLoop(handle))
        {
            IsBackground = true,
            Name = "ExcelViewer 单实例请求",
        };
        thread.Start();
    }

    /// <summary>
    /// 把请求交给已经在跑的那个查看器。成功返回 true，本进程随即应该退出。
    /// 连不上（对方还没起来 / 正在退出 / 卡住）返回 false，由调用方决定怎么降级。
    /// </summary>
    public bool TryHandoff(OpenRequest request, int attempts = 12, int connectMs = 150)
    {
        var payload = Encoding.UTF8.GetBytes(request.Encode() + "\n");

        for (var i = 0; i < attempts; i++)
        {
            try
            {
                using var pipe = new NamedPipeClientStream(".", _pipeName, PipeDirection.Out);
                pipe.Connect(connectMs);
                pipe.Write(payload, 0, payload.Length);
                pipe.Flush();
                return true;
            }
            catch (TimeoutException)
            {
                // 主持进程还在启动：等一下再连
            }
            catch (UnauthorizedAccessException)
            {
                // 权限层面就打不开（例如对方以管理员身份在跑）：重试也没用，直接降级
                return false;
            }
            catch (IOException)
            {
                // 通道实例被占满 / 主持进程正在退出
            }
            catch (Exception)
            {
                // 通道上的任何意外都不能把启动搞崩：降级成"自己开一个窗口"
                return false;
            }

            Thread.Sleep(60);
        }

        return false;
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;

        try
        {
            _stop.Cancel();
        }
        catch (ObjectDisposedException)
        {
        }

        if (_ownsMutex)
        {
            try
            {
                _mutex.ReleaseMutex();
            }
            catch (ApplicationException)
            {
                // 不是持锁线程（或已经释放）：进程就要退了，剩下的交给系统
            }
            catch (ObjectDisposedException)
            {
            }

            _ownsMutex = false;
        }

        _mutex.Dispose();
    }

    /// <summary>
    /// 一条连接只收一行请求。每条连接都新建一个管道实例，
    /// 这样上一条连接出什么错都不会把下一条带坏。
    /// </summary>
    private void AcceptLoop(Action<OpenRequest> handle)
    {
        while (!_stop.IsCancellationRequested)
        {
            try
            {
                using var pipe = new NamedPipeServerStream(
                    _pipeName,
                    PipeDirection.In,
                    maxNumberOfServerInstances: 1,
                    PipeTransmissionMode.Byte,
                    // 默认 DACL 就是「当前用户 + SYSTEM + 管理员」，别的登录用户连不进来，
                    // 不需要再加 PipeOptions.CurrentUserOnly
                    PipeOptions.None);

                pipe.WaitForConnection();

                string? line;
                using (var reader = new StreamReader(pipe, new UTF8Encoding(false)))
                {
                    // 客户端写完一行就关；读到一半断掉时拿到的半截数据由 Decode 兜住
                    line = reader.ReadLine();
                }

                if (OpenRequest.Decode(line) is { } request)
                {
                    RunOnUiThread(handle, request);
                }
            }
            catch (ObjectDisposedException)
            {
                break;
            }
            catch (IOException)
            {
                // 客户端中途断开：换一条新连接继续接活
            }
            catch (Exception)
            {
                // 单个连接出问题不能让整条通道停摆
                Thread.Sleep(50);
            }
        }
    }

    private static void RunOnUiThread(Action<OpenRequest> handle, OpenRequest request)
    {
        var app = Application.Current;
        if (app is null)
        {
            handle(request);
            return;
        }

        // 请求来自后台线程，开窗与定位都必须在 UI 线程上做
        app.Dispatcher.BeginInvoke(new Action(() => handle(request)));
    }
}
