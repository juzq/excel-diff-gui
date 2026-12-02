using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelDiff.Core;
using ExcelDiff.OpenXml;
using Microsoft.Win32;

namespace ExcelDiff.App;

public partial class MainWindow : Window
{
    private readonly string[] arguments;
    private readonly Preferences preferences = new();
    private BySide<WorkbookFile?> files;
    private List<SheetItem> sheets = [];
    private SheetItem? current;
    private MergeSession? threeWayReview;
    private WorkbookHistory history = new();
    private SaveTarget? svnTarget;
    private string? mineInputPath;
    private CancellationTokenSource? work;
    private bool selectingSheet;
    private bool externalMerge;
    private bool closed;

    public MainWindow(string[] arguments)
    {
        this.arguments = arguments;
        InitializeComponent();
        RenderRoles();
        MineGrid.Loaded += OnGridLoaded;
        TheirsGrid.Loaded += OnGridLoaded;
    }

    public int ExitCode { get; private set; }
    private bool ThreeWay => files.Base is not null;
    private string MineRole => ThreeWay ? "我的版本" : "左侧";
    private string TheirRole => ThreeWay ? "对方版本" : "右侧";

    private async void OnLoaded(object sender, RoutedEventArgs e)
    {
        externalMerge = arguments.FirstOrDefault() == "merge";
        if (externalMerge) ExitCode = 1;
        try
        {
            if (OpenRequest.Parse(arguments) is { } request) await OpenAsync(request);
        }
        catch (Exception error)
        {
            ExitCode = 2;
            Report(error);
        }
    }

    private async void OnOpenTwo(object sender, RoutedEventArgs e)
    {
        if (work is not null) return;
        var picker = FilePicker("选择两份工作簿", multi: true);
        if (picker.ShowDialog(this) != true) return;
        if (picker.FileNames.Length != 2)
        {
            Report(new ArgumentException("请选择两份工作簿进行比较。"));
            return;
        }
        await OpenAsync(new(picker.FileNames[0], picker.FileNames[1]));
    }

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = work is null && e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 2 }
            ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private async void OnDrop(object sender, DragEventArgs e)
    {
        if (work is null && e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 2 } paths)
            await OpenAsync(new(paths[0], paths[1]));
    }

    private static OpenFileDialog FilePicker(string title, bool multi = false) => new()
    {
        Title = title, Filter = "Excel 工作簿 (*.xlsx)|*.xlsx|所有文件|*.*",
        Multiselect = multi, CheckFileExists = true
    };

    private async Task OpenAsync(OpenRequest request)
    {
        await Busy("正在读取工作簿目录…", async token =>
        {
            var opened = await Task.Run(() =>
            {
                request.Validate();
                var mine = new WorkbookFile(request.Mine, token);
                var theirs = new WorkbookFile(request.Theirs, token);
                var original = request.Base is { } originalPath ? new WorkbookFile(originalPath, token) : null;
                var target = request.Output is { } path ? SaveTarget.Capture(path) : null;
                return (Files: new BySide<WorkbookFile?>(original, mine, theirs), Target: target);
            }, token);
            history.Dispose();
            history = new();
            files = opened.Files;
            svnTarget = opened.Target;
            mineInputPath = files.Mine!.Path;
            ExitCode = externalMerge ? 1 : 0;
            ChangedSheets.IsChecked = true;
            RowFilter.SelectedIndex = 0;
            await ReloadComparison(null, token);
        }, startup: arguments.Length > 0 && files.Mine is null);
    }

    private async Task ReloadComparison(string? preferredSheet, CancellationToken token)
    {
        threeWayReview = ThreeWay ? new(Side.Mine, true) : null;
        sheets = preferences.MatchSheets(files).Select(match => new SheetItem(match)).ToList();
        StartPanel.Visibility = sheets.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        ResetSelection();
        RenderRoles();
        UpdateButtons();
        RefreshSheetList(sheets.FirstOrDefault(item => item.Match.Name == preferredSheet));
        await LoadAll(token);
    }

    private async void OnSheetChanged(object sender, SelectionChangedEventArgs e)
    {
        if (selectingSheet || SheetList.SelectedItem is not SheetItem next || next == current) return;
        current = next;
        ResetSelection();
        if (next.Alignment is not null)
        {
            threeWayReview?.Register(next.Alignment);
            RenderTable();
        }
        else await Busy("正在比较工作表…", token => LoadSheet(next, token));
    }

    private async Task LoadSheet(SheetItem item, CancellationToken token)
    {
        if (item.Alignment is null)
            item.Alignment = await Task.Run(() => CreateAlignment(item.Match, token), token);
        item.Update(threeWayReview?.Register(item.Alignment));
        if (item == current) RenderTable();
    }

    private SheetAlignment CreateAlignment(SheetMatch match, CancellationToken token)
    {
        var rules = preferences.Get(files, match, token);
        try { return new(match, rules, token); }
        catch (ArgumentException) when (rules is not null) { return new(match, null, token); }
    }

    private async Task LoadAll(CancellationToken token)
    {
        for (var index = 0; index < sheets.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var item = sheets[index];
            StatusText.Text = $"正在比较工作表 {index + 1}/{sheets.Count}  ·  {item.Label}";
            if (item.Alignment is null || threeWayReview is not null && threeWayReview.Get(item.Match) is null)
                await LoadSheet(item, token);
        }
        UpdateButtons();
        RefreshSheetList(current);
        UpdateStatus();
    }

    private void RefreshSheetList(SheetItem? selected)
    {
        selectingSheet = true;
        try
        {
            var visible = sheets.Where(item => ChangedSheets.IsChecked != true || item.Status != "相同").ToArray();
            SheetList.ItemsSource = visible;
            current = visible.Contains(selected) ? selected : visible.FirstOrDefault();
            SheetList.SelectedItem = current;
            if (current is not null) SheetList.ScrollIntoView(current);
        }
        finally { selectingSheet = false; }
        RenderTable();
    }

    private async void OnChangedSheets(object sender, RoutedEventArgs e)
    {
        if (work is not null) return;
        if (ChangedSheets.IsChecked == true)
            await Busy("正在查找有变化的工作表…", LoadAll);
        RefreshSheetList(current);
    }

    private async Task Busy(string message, Func<CancellationToken, Task> operation, bool startup = false)
    {
        if (work is not null) return;
        using var cancellation = new CancellationTokenSource();
        work = cancellation;
        CancelButton.Visibility = Visibility.Visible;
        SheetList.IsEnabled = false;
        CompareBar.IsEnabled = false;
        ChangedSheets.IsEnabled = false;
        SheetPairs.IsEnabled = false;
        StatusText.Text = message;
        UpdateButtons();
        try { await operation(cancellation.Token); }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested)
        {
            if (!closed) StatusText.Text = "操作已取消";
        }
        catch (Exception error)
        {
            if (startup) ExitCode = 2;
            if (!closed) Report(error);
        }
        finally
        {
            work = null;
            if (!closed)
            {
                CancelButton.Visibility = Visibility.Collapsed;
                SheetList.IsEnabled = true;
                ChangedSheets.IsEnabled = true;
                SheetPairs.IsEnabled = sheets.Count > 1;
                CompareBar.IsEnabled = current?.Alignment is not null;
                UpdateButtons();
            }
        }
    }

    private void RenderRoles()
    {
        RolesPanel.Children.Clear();
        if (files.Mine is null)
        {
            RolesPanel.Children.Add(new TextBlock { Text = "打开 .xlsx 工作簿以查看工作表与单元格差异", Foreground = Brush("#536977") });
            return;
        }
        void Add(string role, string path)
        {
            var row = new DockPanel { Margin = new(0, 1, 0, 1), ToolTip = path };
            var label = new TextBlock { Text = role, Width = 96, FontWeight = FontWeights.SemiBold };
            DockPanel.SetDock(label, Dock.Left);
            row.Children.Add(label);
            row.Children.Add(new TextBlock { Text = path, TextTrimming = TextTrimming.CharacterEllipsis });
            RolesPanel.Children.Add(row);
        }
        if (files.Base is { } original) Add("共同原版", original.Path);
        Add(MineRole, files.Mine.Path);
        Add(TheirRole, files.Theirs!.Path);
        if (svnTarget is { } target) Add("SVN 写回目标", target.Path);
    }

    private void UpdateButtons()
    {
        UndoButton.IsEnabled = work is null && history.CanUndo;
        RedoButton.IsEnabled = work is null && history.CanRedo;
        ConflictNext.Visibility = ConflictPrevious.Visibility = ThreeWay ? Visibility.Visible : Visibility.Collapsed;
        ConflictNext.IsEnabled = ConflictPrevious.IsEnabled =
            threeWayReview?.Results.Any(result => result.Conflicts.Count > 0) == true;
    }

    private void OnCancelWork(object sender, RoutedEventArgs e) => work?.Cancel();

    private void OnClosing(object? sender, CancelEventArgs e)
    {
        if (work is not null)
        {
            work.Cancel();
            e.Cancel = true;
            return;
        }
        if (svnTarget is { } output && history.HasApplied(output.Path) &&
            sheets.All(item => item.Alignment is not null) &&
            threeWayReview?.Results.Any(result => result.Conflicts.Count > 0) == false)
            ExitCode = 0;
        history.Dispose();
        closed = true;
    }

    private void Report(Exception error)
    {
        StatusText.Text = error.Message;
        StatusText.ToolTip = error.Message;
        MessageBox.Show(this, error.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    private void OnShortcut(object sender, KeyEventArgs e)
    {
        if (Keyboard.Modifiers == ModifierKeys.Control)
        {
            if (e.Key == Key.O) { e.Handled = true; OnOpenTwo(sender, e); }
            if (e.Key == Key.Z) { e.Handled = true; OnUndo(sender, e); }
            if (e.Key == Key.Y) { e.Handled = true; OnRedo(sender, e); }
        }
        if (e.Key == Key.F7)
        {
            e.Handled = true;
            if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) OnPrevious(sender, e);
            else OnNext(sender, e);
        }
    }

    internal static SolidColorBrush Brush(string rgb)
    {
        var brush = (SolidColorBrush)new BrushConverter().ConvertFromString(rgb)!;
        brush.Freeze();
        return brush;
    }

    private sealed class SheetItem(SheetMatch match) : INotifyPropertyChanged
    {
        private static readonly Brush Added = Brush("#00685E");
        private static readonly Brush Deleted = Brush("#A43D39");
        private static readonly Brush Modified = Brush("#70501A");
        private static readonly Brush Neutral = Brush("#536977");
        public SheetMatch Match { get; } = match;
        public string Label => Match.Label;
        public SheetAlignment? Alignment { get; set; }
        public string Status { get; private set; } = match.Sources.Mine is null ? "新增" :
            match.Sources.Theirs is null ? "删除" : "待比较";
        public Brush Accent => Status switch { "新增" => Added, "删除" => Deleted, "相同" or "待比较" => Neutral, _ => Modified };
        public event PropertyChangedEventHandler? PropertyChanged;
        public void Update(ResultSheet? result)
        {
            if (Alignment is not { } alignment) return;
            Status = result?.Conflicts.Count > 0 ? $"冲突 {result.Conflicts.Count}" :
                Match.Sources.Mine is null && Match.Sources.Theirs is null ? "共同原版" :
                Match.Sources.Mine is null ? "新增" : Match.Sources.Theirs is null ? "删除" :
                alignment.Rows.Any(row => row.Issue is not null) ? "键待核对" :
                alignment.ContentChanged(Side.Mine, Side.Theirs) ? "修改" : alignment.Moved.Count != 0 ? "顺序" : "相同";
            PropertyChanged?.Invoke(this, new(nameof(Status)));
            PropertyChanged?.Invoke(this, new(nameof(Accent)));
        }
    }
}
