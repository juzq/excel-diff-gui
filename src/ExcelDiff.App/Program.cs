using System.IO;
using System.Windows;

namespace ExcelDiff.App;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnMainWindowClose };
        var window = new MainWindow(args);
        app.Run(window);
        return window.ExitCode;
    }
}

internal sealed record OpenRequest(string Mine, string Theirs, string? Base = null, string? Output = null)
{
    public bool ThreeWay => Base is not null;

    public static OpenRequest? Parse(string[] args)
    {
        if (args.Length == 0) return null;
        if (args.Length == 2 && args.All(arg => !string.IsNullOrWhiteSpace(arg)) &&
            args[0] is not ("diff" or "merge")) return new(args[0], args[1]);
        var required = args[0] switch
        {
            "diff" => new[] { "--left", "--right" },
            "merge" => new[] { "--base", "--mine", "--theirs", "--output" },
            _ => throw new ArgumentException("请传入两个工作簿路径，或使用 diff / merge 命名参数。")
        };
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        for (var index = 1; index + 1 < args.Length; index += 2)
        {
            var key = args[index];
            var value = args[index + 1];
            if (!required.Contains(key) || string.IsNullOrWhiteSpace(value) || value.StartsWith("--", StringComparison.Ordinal)
                || !values.TryAdd(key, value))
                throw new ArgumentException($"参数「{key}」重复、无法识别或缺少路径。");
        }
        var missing = required.Where(key => !values.ContainsKey(key)).ToArray();
        if (missing.Length > 0 || args.Length != required.Length * 2 + 1)
            throw new ArgumentException("启动参数不完整。请检查这些文件角色：" +
                string.Join("、", missing.Length > 0 ? missing : required) + "。也可以在窗口中重新选择文件。");
        return args[0] == "diff" ? new(values["--left"], values["--right"]) :
            new(values["--mine"], values["--theirs"], values["--base"], values["--output"]);
    }

    public void Validate()
    {
        foreach (var (role, path) in new[] { ("共同原版", Base), ("我的版本 / 左侧", Mine), ("对方版本 / 右侧", Theirs) })
            if (path is not null && !File.Exists(path))
                throw new FileNotFoundException($"缺少「{role}」文件。{Path.GetFullPath(path)}。");
        if (Output is { } target && (Directory.Exists(target) || !Directory.Exists(Path.GetDirectoryName(Path.GetFullPath(target)))))
            throw new DirectoryNotFoundException($"结果目标不是有效的文件路径。{Path.GetFullPath(target)}。");
    }
}
