using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace ExcelViewer;

/// <summary>
/// 单窗口多文件自检：路径、请求转交、实际标签切换与自动刷新。
/// 用法: ExcelViewer.exe --dedup-selftest
/// </summary>
internal static class DedupSelfTest
{
    private static int _failures;

    public static int Run()
    {
        _failures = 0;

        CaseFileKey();
        CaseParse();
        CaseWire();
        CasePipe();
        CaseTabs();

        Console.WriteLine(_failures == 0 ? "DEDUP SELFTEST OK" : $"DEDUP SELFTEST FAILED: {_failures} 项不通过");
        return _failures == 0 ? 0 : 1;
    }

    // ---------------- 路径归一 ----------------

    private static void CaseFileKey()
    {
        Console.WriteLine("路径归一：");

        Check("正斜杠和反斜杠是同一个键",
            FileKey.Of(@"C:/配置/Item.xlsx") == FileKey.Of(@"C:\配置\Item.xlsx"),
            FileKey.Of(@"C:/配置/Item.xlsx"));

        Check("相对路径按当前目录补成完整路径",
            FileKey.Of("Item.xlsx") == FileKey.Of(Path.Combine(Environment.CurrentDirectory, "Item.xlsx")),
            FileKey.Of("Item.xlsx"));

        Check("路径里的 . 和 .. 被抹平",
            FileKey.Of(@"C:\配置\.\子目录\..\Item.xlsx") == FileKey.Of(@"C:\配置\Item.xlsx"),
            FileKey.Of(@"C:\配置\.\子目录\..\Item.xlsx"));

        Check("带首尾引号的路径也认",
            FileKey.Of("\"C:\\配置\\Item.xlsx\"") == FileKey.Of(@"C:\配置\Item.xlsx"),
            FileKey.Of("\"C:\\配置\\Item.xlsx\""));

        Check("不同的文件是不同的键",
            FileKey.Of(@"C:\配置\Item.xlsx") != FileKey.Of(@"C:\配置\Level.xlsx"));

        Check("空路径得到空键", FileKey.Of("   ").Length == 0);
    }

    // ---------------- 命令行解析 ----------------

    private static void CaseParse()
    {
        Console.WriteLine("命令行解析：");

        var view = OpenRequest.FromCommandLine(new[] { @"test\Item.xlsx" });
        Check("单个文件 → 完整路径", view?.Paths.Single() == FileKey.Of(@"test\Item.xlsx"));
        Check("没有参数 → 只定位窗口", OpenRequest.FromCommandLine([]) is { Paths.Length: 0 });

        Check("--diff 不参与去重",
            OpenRequest.FromCommandLine(new[] { "--diff", @"test\Item.xlsx", @"test\Level.xlsx" }) is null);

        Check("--diff-svn 不参与去重",
            OpenRequest.FromCommandLine(new[] { "--diff-svn", "-L", "a", "-L", "b", "c" }) is null);

        Check("--selftest 不参与去重",
            OpenRequest.FromCommandLine(new[] { "--selftest", @"test\Item.xlsx" }) is null);

        var files = new[] { @"D:\配表\Item 列表.xlsx", @"test\Level.xlsx" };
        var request = OpenRequest.FromCommandLine(files);
        Check("多个文件按顺序展开为完整路径", request != null && request.Paths.SequenceEqual(files.Select(FileKey.Of)));
    }

    private static void CaseWire()
    {
        Console.WriteLine("请求编码：");
        var files = new[] { @"D:\配表\Item 列表 (1).xlsx", @"D:\配表\Level.xlsx" };
        var decoded = OpenRequest.Decode(new OpenRequest(files).Encode());
        Check("批量查看请求能原样解回来", decoded != null && decoded.Paths.SequenceEqual(files));
        Check("空请求能往返", OpenRequest.Decode(new OpenRequest([]).Encode()) is { Paths.Length: 0 });

        Check("坏数据解出来是 null（不抛异常）",
            OpenRequest.Decode("view\t这不是 base64") is null
            && OpenRequest.Decode("") is null
            && OpenRequest.Decode(null) is null
            && OpenRequest.Decode("what\t" + Convert.ToBase64String(Encoding.UTF8.GetBytes("x"))) is null);
    }

    private static void CaseTabs()
    {
        var dir = Directory.CreateTempSubdirectory("ExcelViewer-tabs-");
        var workspace = Environment.GetEnvironmentVariable("EXCELVIEWER_WORKSPACE");
        Environment.SetEnvironmentVariable("EXCELVIEWER_WORKSPACE", dir.FullName);
        var window = new MainWindow { Left = -4000, Top = -4000, ShowInTaskbar = false, ShowActivated = false };
        try
        {
            var a = Path.Combine(dir.FullName, "表 A.csv");
            var b = Path.Combine(dir.FullName, "表 B.csv");
            File.WriteAllText(a, "id,name\n1,alpha\n2,beta\n");
            File.WriteAllText(b, "id,name\n1,other\n");
            window.Show();
            window.OpenFiles([a, b, a.ToUpperInvariant()]);
            var tabs = window.FileTabs;
            Check("批量打开及重复路径只保留两个标签", tabs.Items.Count == 2 && tabs.SelectedIndex == 0);
            var first = (WorkbookTab)tabs.Items[0];
            var second = (WorkbookTab)tabs.Items[1];
            Check("两张表加载完成", Until(() => first.Sheet != null && second.Sheet != null));
            window.SearchBox.Text = "alpha";
            Check("当前文件搜索命中", Until(() => window.Grid.Search.HasHits));
            window.Grid.GoToCell(2, 1);
            CaseTheme(window, dir.FullName);
            var original = window.Grid.Sheet;
            window.OpenFiles([b]);
            Check("切到第二个文件，清空前一张表的搜索", window.Grid.Sheet == second.Sheet && window.SearchBox.Text == "");

            window.AutoRefresh.IsChecked = false;
            File.WriteAllText(b, "id,name\n1,updated\n");
            Pump(2300);
            Check("关闭自动刷新后保持原内容", window.Grid.Sheet?.Get(1, 1) == "other");
            window.AutoRefresh.IsChecked = true;
            window.OpenFiles([a]);
            Check("重复打开选中已有标签并恢复位置和查询",
                window.Grid.Sheet == original && window.Grid.ActiveRow == 2 && window.SearchBox.Text == "alpha");
            var temp = Path.Combine(dir.FullName, "export.tmp");
            File.WriteAllText(temp, "id,name\n1,gamma\n2,zeta\n");
            File.Move(temp, a, true);
            Check("原子替换及后台标签刷新", Until(() => window.Grid.Sheet?.Get(2, 1) == "zeta"
                && second.Sheet?.Get(1, 1) == "updated" && window.Grid.Search.Query == "alpha"));
            Check("刷新不抢焦点且旧搜索缓存失效", tabs.SelectedIndex == 0 && window.Grid.ActiveRow == 2
                && window.Grid.ActiveCol == 1 && !window.Grid.Search.HasHits);
            File.Delete(a);
            Check("文件暂时消失保留上次结果", Until(() => first.Error != null) && window.Grid.Sheet?.Get(2, 1) == "zeta");
            File.WriteAllText(a, "new\n");
            Check("文件恢复后自动重试并限制选区", Until(() => window.Grid.Sheet?.Get(0, 0) == "new")
                && window.Grid.ActiveRow == 0 && window.Grid.ActiveCol == 0);

            window.CloseFileMenu.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Check("关闭当前文件后转到相邻标签", tabs.Items.Count == 1 && window.Grid.Sheet == second.Sheet);
            window.CloseFileMenu.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Check("关闭最后一个标签后回到空窗口", tabs.Items.Count == 0 && window.Grid.Sheet == null);
        }
        finally
        {
            Environment.SetEnvironmentVariable("EXCELVIEWER_WORKSPACE", workspace);
            window.Close();
            dir.Delete(recursive: true);
        }
    }

    private static void CaseTheme(MainWindow window, string dir)
    {
        var file = Path.Combine(dir, "theme.txt");
        var sheet = window.Grid.Sheet;
        var row = window.Grid.ActiveRow;
        var tabs = window.FileTabs.SelectedIndex;
        object BackgroundBrush() => window.FindResource("ChromeBrush");
        void Select(MenuItem item) => item.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));

        Check("初次使用跟随系统", window.MenuThemeSystem.IsChecked && !File.Exists(file));
        window.ApplyTheme(systemDark: false);
        var light = BackgroundBrush();
        window.ApplyTheme(systemDark: true);
        var dark = BackgroundBrush();
        Check("系统切换时界面同步变化", !Equals(light, dark) && window.MenuThemeSystem.IsChecked);

        Select(window.MenuThemeLight);
        window.ApplyTheme(systemDark: true);
        Check("固定浅色并保存", window.MenuThemeLight.IsChecked && !window.MenuThemeSystem.IsChecked
            && Equals(light, BackgroundBrush()) && File.ReadAllText(file) == "Light");
        Select(window.MenuThemeDark);
        window.ApplyTheme(systemDark: false);
        Check("固定深色并保存", window.MenuThemeDark.IsChecked && !window.MenuThemeLight.IsChecked
            && !Equals(light, BackgroundBrush()) && File.ReadAllText(file) == "Dark");
        Select(window.MenuThemeSystem);
        Check("保存跟随系统选项", File.ReadAllText(file) == "System" && window.MenuThemeSystem.IsChecked);
        Check("切换主题保留文件、选区和搜索", window.Grid.Sheet == sheet && window.Grid.ActiveRow == row
            && window.FileTabs.SelectedIndex == tabs && window.Grid.Search.HasHits);
    }

    private static bool Until(Func<bool> ready)
    {
        var deadline = DateTime.UtcNow.AddSeconds(10);
        while (!ready() && DateTime.UtcNow < deadline)
        {
            Pump(50);
        }
        return ready();
    }

    // ---------------- 管道转交（端到端） ----------------

    private static void CasePipe()
    {
        Console.WriteLine("进程间转交：");

        var suffix = Guid.NewGuid().ToString("N");
        var mutexName = @"Local\ExcelViewer.SelfTest." + suffix;
        var pipeName = "ExcelViewer.SelfTest." + suffix;

        using var host = new SingleInstance(mutexName, pipeName);
        Check("第一个进程抢到主持权", host.TryBecomeHost());

        // 互斥体的所有权是按线程算的（同一个线程自己再抢会成功），所以要另起一个线程来验
        var otherOwns = true;
        var other = new Thread(() =>
        {
            using var secondHost = new SingleInstance(mutexName, pipeName);
            otherOwns = secondHost.TryBecomeHost();
        });
        other.Start();
        other.Join();
        Check("主持权在会话内唯一", !otherOwns);

        OpenRequest? received = null;
        var got = new ManualResetEventSlim();
        host.StartHosting(request =>
        {
            received = request;
            got.Set();
        });

        using var client = new SingleInstance(mutexName, pipeName);
        var first = new OpenRequest([@"C:\配置\Item.xlsx"]);
        Check("请求能交给主持进程", client.TryHandoff(first, attempts: 20, connectMs: 200));

        // 主持进程把请求转到 UI 线程处理；这里泵一下消息循环，让那一步真的跑到
        var deadline = DateTime.UtcNow + TimeSpan.FromSeconds(3);
        while (!got.IsSet && DateTime.UtcNow < deadline)
        {
            Pump(50);
        }

        Check("主持进程收到了请求", received is not null);
        Check("收到的是同一个文件", received is not null && received.Paths.SequenceEqual(first.Paths),
            received?.Paths.FirstOrDefault());

        // 一条连接收完就应该回到监听状态：第二条请求也要能进来
        got.Reset();
        received = null;
        var second = new OpenRequest([@"C:\配置\Level.xlsx", @"C:\配置\Item.xlsx"]);
        Check("第二条请求也能交过去（监听没有停在第一条上）",
            client.TryHandoff(second, attempts: 20, connectMs: 200));

        deadline = DateTime.UtcNow + TimeSpan.FromSeconds(3);
        while (!got.IsSet && DateTime.UtcNow < deadline)
        {
            Pump(50);
        }

        Check("第二条请求的类型和路径都对",
            received is not null && received.Paths.SequenceEqual(second.Paths),
            received?.Paths.FirstOrDefault());

        using var lonely = new SingleInstance(
            @"Local\ExcelViewer.SelfTest." + Guid.NewGuid().ToString("N"),
            "ExcelViewer.SelfTest." + Guid.NewGuid().ToString("N"));
        Check("没有主持进程时转交失败（不会挂住）",
            !lonely.TryHandoff(first, attempts: 2, connectMs: 50));
    }

    // ---------------- 工具 ----------------

    /// <summary>泵一下消息循环，好让 BeginInvoke 过来的请求真的被执行。</summary>
    private static void Pump(int ms)
    {
        var frame = new DispatcherFrame();
        var timer = new DispatcherTimer(
            TimeSpan.FromMilliseconds(ms),
            DispatcherPriority.Background,
            (_, _) => frame.Continue = false,
            Dispatcher.CurrentDispatcher);
        timer.Start();
        Dispatcher.PushFrame(frame);
        timer.Stop();
    }

    private static void Check(string what, bool ok, string? detail = null)
    {
        var note = ok || string.IsNullOrEmpty(detail) ? string.Empty : "  → " + detail;
        Console.WriteLine($"  [{(ok ? "OK" : "FAIL")}] {what}{note}");
        if (!ok)
        {
            _failures++;
        }
    }
}
