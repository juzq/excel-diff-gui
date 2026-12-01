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
    private MergeSession? merge;
    private SaveTarget? svnTarget;
    private CancellationTokenSource? work;
    private bool selectingSheet;
    private bool saved;
    private bool hasSaved;
    private bool externalMerge;
    private bool closed;

    public MainWindow(string[] arguments)
    {
        this.arguments = arguments;
        InitializeComponent();
        RenderRoles();
        MineGrid.Loaded += OnGridLoaded;
        TheirsGrid.Loaded += OnGridLoaded;
        ResultGrid.Loaded += OnGridLoaded;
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
            Report(new ArgumentException("请选择两份工作簿，或用「三方合并…」分别指定三个角色。"));
            return;
        }
        await OpenAsync(new(picker.FileNames[0], picker.FileNames[1]));
    }

    private async void OnOpenThree(object sender, RoutedEventArgs e)
    {
        if (work is not null) return;
        if (Dialogs.ThreeFiles(this) is { } selected) await OpenAsync(selected);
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
        if (!ConfirmDiscard()) return;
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
            files = opened.Files;
            svnTarget = opened.Target;
            merge = request.ThreeWay ? new(Side.Mine, true) : null;
            saved = false;
            hasSaved = false;
            if (!externalMerge) ExitCode = 0;
            if (svnTarget is not null) ExitCode = 1;
            var matches = preferences.MatchSheets(files);
            sheets = matches.Select(match => new SheetItem(match)).ToList();
            current = null;
            ResetSelection();
            ChangedSheets.IsChecked = true;
            RowFilter.SelectedIndex = 0;
            StartPanel.Visibility = sheets.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            RenderRoles();
            UpdateButtons();
            RefreshSheetList(sheets.FirstOrDefault());
            await LoadAll(token);
        }, startup: arguments.Length > 0 && files.Mine is null);
    }

    private async void OnSheetChanged(object sender, SelectionChangedEventArgs e)
    {
        if (selectingSheet || SheetList.SelectedItem is not SheetItem next || next == current) return;
        current = next;
        ResetSelection();
        if (next.Alignment is not null)
        {
            if (merge is not null) merge.Register(next.Alignment);
            RenderTable();
        }
        else await Busy("正在比较工作表…", token => LoadSheet(next, token));
    }

    private async Task LoadSheet(SheetItem item, CancellationToken token)
    {
        if (item.Alignment is null)
            item.Alignment = await Task.Run(() => CreateAlignment(item.Match, token), token);
        if (merge is not null && merge.Get(item.Match) is null)
            merge.Register(item.Alignment);
        item.Update(merge?.Get(item.Match));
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
            if (item.Alignment is null || merge is not null && merge.Get(item.Match) is null)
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

    private async void OnBeginMerge(object sender, RoutedEventArgs e)
    {
        if (work is not null || merge is not null || current?.Alignment is null) return;
        if (Dialogs.ChooseBottom(this) is not { } bottom) return;
        merge = new(bottom, false);
        await Busy("正在创建合并结果…", LoadAll);
        RenderTable();
    }

    private void OnUndo(object sender, RoutedEventArgs e)
    {
        if (work is not null || merge?.Undo() is not { } match) return;
        saved = false;
        var item = sheets.Single(item => item.Match == match);
        item.Update(merge.Get(match));
        RefreshSheetList(item);
        UpdateButtons();
    }

    private async void OnSave(object sender, RoutedEventArgs e) => await SaveResult(saveAs: false);

    private async void OnSaveAs(object sender, RoutedEventArgs e) => await SaveResult(saveAs: true);

    private async Task SaveResult(bool saveAs)
    {
        if (work is not null || merge is null) return;
        if (ResultGrid.IsKeyboardFocusWithin && !ResultGrid.CommitEdit(DataGridEditingUnit.Cell, true)) return;
        await Busy("正在检查保存内容…", async token =>
        {
            await LoadAll(token);
            if (merge.Results.Any(result => result.Conflicts.Count > 0))
            {
                StatusText.Text = "请先解决全部冲突。";
                Navigate(1, conflictsOnly: true);
                return;
            }

            var bottom = files[merge.Bottom]!;
            var target = svnTarget ?? new SaveTarget(bottom.Path, bottom.Version);
            if (saveAs)
            {
                var picker = new SaveFileDialog
                {
                    Title = "另存合并结果", Filter = "Excel 工作簿 (*.xlsx)|*.xlsx", DefaultExt = ".xlsx",
                    AddExtension = true, OverwritePrompt = true,
                    FileName = Preferences.LogicalName(bottom.Path) + "-合并.xlsx"
                };
                if (picker.ShowDialog(this) != true) return;
                if (!string.Equals(Path.GetExtension(picker.FileName), ".xlsx", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("另存文件名必须使用 .xlsx 扩展名。");
                var destination = Path.GetFullPath(picker.FileName);
                var input = new[] { files.Base, files.Mine, files.Theirs }.OfType<WorkbookFile>().FirstOrDefault(file =>
                    SamePath(file.Path, destination));
                target = svnTarget is { } workingCopy && SamePath(workingCopy.Path, destination) ? workingCopy :
                    input is not null ? new(destination, input.Version) : SaveTarget.Capture(destination);
            }
            StatusText.Text = "正在写入并复读合并结果…";
            await Task.Run(() => WorkbookSave.Save(files, merge, target, token), token);
            saved = hasSaved = true;
            StatusText.Text = $"已保存 {target.Path}";
            StatusText.ToolTip = target.Path;
            if (svnTarget is { } output && SamePath(output.Path, target.Path))
            {
                ExitCode = 0;
                _ = Dispatcher.InvokeAsync(Close);
            }
        });
    }

    private static bool SamePath(string left, string right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase);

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
        ResultPanel.IsEnabled = false;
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
                ResultPanel.IsEnabled = true;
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
        UndoButton.IsEnabled = work is null && merge?.CanUndo == true;
        SaveAsButton.IsEnabled = SaveButton.IsEnabled = work is null && merge is not null;
        var outputPath = svnTarget?.Path ?? (merge is null ? null : files[merge.Bottom]?.Path);
        SaveButton.ToolTip = outputPath is null ? "Ctrl+S" : $"写回 {outputPath}（Ctrl+S）";
        BeginMerge.Visibility = merge is null ? Visibility.Visible : Visibility.Collapsed;
        ConflictNext.Visibility = ConflictPrevious.Visibility = ThreeWay ? Visibility.Visible : Visibility.Collapsed;
        ConflictNext.IsEnabled = ConflictPrevious.IsEnabled = merge?.Results.Any(result => result.Conflicts.Count > 0) == true;
        ResultSplitter.Visibility = ResultPanel.Visibility = merge is null ? Visibility.Collapsed : Visibility.Visible;
        if (merge is not null && ResultHeight.Height.Value == 0) ResultHeight.Height = new(0.7, GridUnitType.Star);
        if (merge is null) ResultHeight.Height = new(0);
        TakeMine.Content = $"采纳{MineRole} ▾";
        TakeTheirs.Content = $"采纳{TheirRole} ▾";
    }

    private void OnCancelWork(object sender, RoutedEventArgs e) => work?.Cancel();

    private bool ConfirmDiscard() => saved || merge is null || (!hasSaved && !merge.HasActions) ||
        MessageBox.Show(this, "当前合并有未保存的选择。放弃并继续？", Title,
            MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;

    private void OnClosing(object? sender, CancelEventArgs e)
    {
        if (work is not null)
        {
            work.Cancel();
            e.Cancel = true;
            return;
        }
        if (!ConfirmDiscard()) { e.Cancel = true; return; }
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
        if (e.Key == Key.S && Keyboard.Modifiers == (ModifierKeys.Control | ModifierKeys.Shift))
        {
            e.Handled = true;
            OnSaveAs(sender, e);
            return;
        }
        if (Keyboard.Modifiers == ModifierKeys.Control)
        {
            if (e.Key == Key.O) { e.Handled = true; OnOpenTwo(sender, e); }
            if (e.Key == Key.S) { e.Handled = true; OnSave(sender, e); }
            if (e.Key == Key.Z && Keyboard.FocusedElement is not TextBox) { e.Handled = true; OnUndo(sender, e); }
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
