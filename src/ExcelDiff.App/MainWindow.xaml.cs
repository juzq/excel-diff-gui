using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelDiff.Core;
using ExcelDiff.OpenXml;
using Microsoft.Win32;

namespace ExcelDiff.App;

public partial class MainWindow : Window
{
    private readonly string[] arguments;
    private readonly Preferences preferences = new();
    private readonly bool externalMerge;
    private AppearanceMode appearanceMode;
    private BySide<WorkbookFile?> files;
    private List<SheetItem> sheets = [];
    private SheetItem? current;
    private MergeSession? threeWayReview;
    private WorkbookHistory? history;
    private SaveTarget? svnTarget;
    private CancellationTokenSource? work;
    private bool selectingSheet;
    private bool savedMergeComplete;
    private bool closingAfterSave;
    private bool closed;

    public MainWindow(string[] arguments)
    {
        this.arguments = arguments;
        externalMerge = arguments.FirstOrDefault() == "merge";
        ExitCode = externalMerge ? 1 : 0;
        appearanceMode = preferences.GetAppearance();
        Appearance.Apply(appearanceMode);
        InitializeComponent();
        Appearance.PrepareWindow(this, waitForDarkFirstFrame: true);
        ContentRendered += OnFirstContentRendered;
        UpdateAppearanceButton();
        SystemEvents.UserPreferenceChanged += OnSystemPreferenceChanged;
        emptyGrids = CreateSheetGrids(null);
        ShowSheetGrids(emptyGrids);
        RenderRoles();
    }

    private void OnAppearanceClick(object sender, RoutedEventArgs e)
    {
        var mode = Appearance.NextMode(appearanceMode);
        try { preferences.SaveAppearance(mode); }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            Report(new IOException("无法保存主题设置。" + error.Message, error));
            return;
        }

        appearanceMode = mode;
        Appearance.Apply(mode);
        UpdateAppearanceButton();
    }

    private void UpdateAppearanceButton()
    {
        var (icon, label) = DescribeAppearance(appearanceMode);
        var (_, nextLabel) = DescribeAppearance(Appearance.NextMode(appearanceMode));
        AppearanceIcon.Data = (Geometry)FindResource(icon);
        AutomationProperties.SetName(AppearanceButton, $"主题：{label}");
        AutomationProperties.SetHelpText(AppearanceButton, $"切换为{nextLabel}");
        AppearanceButton.ToolTip = $"主题：{label}。点击切换为{nextLabel}";
    }

    private static (string Icon, string Label) DescribeAppearance(AppearanceMode mode) => mode switch
    {
        AppearanceMode.Light => ("LightThemeIcon", "明亮"),
        AppearanceMode.Dark => ("DarkThemeIcon", "暗黑"),
        _ => ("SystemThemeIcon", "跟随系统")
    };

    private void OnSystemPreferenceChanged(object sender, UserPreferenceChangedEventArgs e) =>
        Dispatcher.InvokeAsync(() =>
        {
            if (closed) return;
            if (appearanceMode == AppearanceMode.System) Appearance.Apply(appearanceMode);
            UpdateAppearanceButton();
        });

    protected override void OnClosed(EventArgs e)
    {
        SystemEvents.UserPreferenceChanged -= OnSystemPreferenceChanged;
        base.OnClosed(e);
    }

    public int ExitCode { get; private set; }
    private bool ThreeWay => files.Base is not null;
    private string MineRole => ThreeWay ? "我的版本" : "左侧";
    private string TheirRole => ThreeWay ? "对方版本" : "右侧";

    private async void OnFirstContentRendered(object? sender, EventArgs e)
    {
        ContentRendered -= OnFirstContentRendered;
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
        if (history?.HasChanges == true &&
            await ConfirmUnsaved("打开其他文件") == Dialogs.UnsavedChoice.Cancel) return;
        await Busy("正在读取工作簿目录…", async token =>
        {
            LoadingProgress.Value = 0;
            ComparisonContent.Visibility = Visibility.Hidden;
            LoadingOverlay.Visibility = Visibility.Visible;

            var progressTarget = 0d;
            var progressDone = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var progressTimer = new DispatcherTimer(DispatcherPriority.Background)
            {
                Interval = TimeSpan.FromMilliseconds(16)
            };
            progressTimer.Tick += (_, _) =>
            {
                LoadingProgress.Value = Math.Min(progressTarget, LoadingProgress.Value + 5);
                if (LoadingProgress.Value < progressTarget) return;
                progressTimer.Stop();
                if (progressTarget == LoadingProgress.Maximum) progressDone.TrySetResult();
            };

            void AdvanceProgress(double target)
            {
                progressTarget = target;
                progressTimer.Start();
            }

            try
            {
                await System.Windows.Threading.Dispatcher.Yield(DispatcherPriority.Background);
                IProgress<int> progress = new Progress<int>(percent =>
                {
                    if (!token.IsCancellationRequested && percent > progressTarget)
                        AdvanceProgress(percent);
                });
                var opened = await Task.Run(() =>
                {
                    request.Validate();
                    var mine = new WorkbookFile(request.Mine, token);
                    var theirs = new WorkbookFile(request.Theirs, token);
                    var original = request.Base is { } basePath ? new WorkbookFile(basePath, token) : null;
                    var target = request.Output is { } path ? SaveTarget.Capture(path) : null;
                    var sources = new BySide<WorkbookFile?>(original, mine, theirs);
                    var (compared, review) = CompareSheets(sources, sources, token, progress);
                    return (Files: sources, Target: target, Sheets: compared, Review: review);
                }, token);

                token.ThrowIfCancellationRequested();
                AdvanceProgress(LoadingProgress.Maximum);
                await progressDone.Task.WaitAsync(token);
                // Let WPF render 100% before replacing the loading overlay.
                await System.Windows.Threading.Dispatcher.Yield(DispatcherPriority.Background);
                token.ThrowIfCancellationRequested();
                history?.Dispose();
                history = new(opened.Files, opened.Target);
                files = opened.Files;
                svnTarget = opened.Target;
                sheets = opened.Sheets;
                threeWayReview = opened.Review;
                savedMergeComplete = false;
                ExitCode = externalMerge ? 1 : 0;
                current = null;
                ChangedSheets.IsChecked = true;
                RowFilter.SelectedIndex = 0;
                ShowComparison();
            }
            finally
            {
                progressTimer.Stop();
                LoadingOverlay.Visibility = Visibility.Collapsed;
                ComparisonContent.Visibility = Visibility.Visible;
            }
        }, startup: arguments.Length > 0 && files.Mine is null);
    }

    private (List<SheetItem> Sheets, MergeSession? Review) CompareSheets(BySide<WorkbookFile?> sources,
        BySide<WorkbookFile?> inputs, CancellationToken token, IProgress<int>? progress = null)
    {
        var review = sources.Base is null ? null : new MergeSession(Side.Mine, true);
        var matches = preferences.MatchSheets(sources, inputs);
        var compared = new List<SheetItem>(matches.Count);
        var lastPercent = 0;
        foreach (var match in matches)
        {
            token.ThrowIfCancellationRequested();
            var comparison = CreateComparison(inputs, match, token);
            var item = new SheetItem(match);
            item.SetComparison(comparison, review?.Register(comparison.Alignment));
            compared.Add(item);
            var percent = (int)(99d * compared.Count / matches.Count);
            if (percent > lastPercent)
            {
                progress?.Report(percent);
                lastPercent = percent;
            }
        }
        return (compared, review);
    }

    private void ShowComparison()
    {
        ClearSheetGrids();
        StartPanel.Visibility = sheets.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        ResetSelection();
        RenderRoles();
        UpdateButtons();
        RefreshSheetList(null);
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
        else await Busy("正在比较工作表…", async token =>
        {
            await LoadSheet(next, token);
            RefreshSheetList(next);
        });
    }

    private async Task LoadSheet(SheetItem item, CancellationToken token)
    {
        var comparison = item.Comparison ?? await Task.Run(() => CreateComparison(history!.Inputs, item.Match, token), token);
        item.SetComparison(comparison, threeWayReview?.Register(comparison.Alignment));
    }

    private SheetComparison CreateComparison(BySide<WorkbookFile?> inputs, SheetMatch match, CancellationToken token)
    {
        var rules = preferences.Get(inputs, match, token);
        SheetAlignment alignment;
        try { alignment = new(match, rules, token); }
        catch (ArgumentException) when (rules is not null) { alignment = new(match, null, token); }
        return new(alignment, token);
    }

    private bool NeedsComparison(SheetItem item) =>
        item.Comparison is null || threeWayReview is not null && threeWayReview.Get(item.Match) is null;

    private async Task LoadAll(CancellationToken token)
    {
        for (var index = 0; index < sheets.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var item = sheets[index];
            if (!NeedsComparison(item)) continue;
            StatusText.Text = $"正在比较工作表 {index + 1}/{sheets.Count}  ·  {item.Label}";
            await LoadSheet(item, token);
            if (item == current && (ChangedSheets.IsChecked != true || item.Status != "相同"))
                RenderTable();
        }
        UpdateButtons();
        RefreshSheetList(current);
        UpdateStatus();
    }

    private void RefreshSheetList(SheetItem? selected, bool selectTarget = false)
    {
        var visible = sheets.Where(item => ChangedSheets.IsChecked != true || item.Status != "相同").ToArray();
        var next = visible.Contains(selected) ? selected : visible.FirstOrDefault();
        var listChanged = SheetList.ItemsSource is not SheetItem[] previous || !previous.SequenceEqual(visible);
        var selectionChanged = next != current;
        if (selectionChanged && !selectTarget) ResetSelection();
        current = next;

        selectingSheet = true;
        try
        {
            if (listChanged) SheetList.ItemsSource = visible;
            if (SheetList.SelectedItem != current) SheetList.SelectedItem = current;
            if (current is not null && (listChanged || selectionChanged)) SheetList.ScrollIntoView(current);
        }
        finally { selectingSheet = false; }
        RenderTable(selectTarget);
    }

    private async void OnChangedSheets(object sender, RoutedEventArgs e)
    {
        if (work is not null) return;
        if (ChangedSheets.IsChecked == true && sheets.Any(NeedsComparison))
            await Busy("正在查找有变化的工作表…", LoadAll);
        else
            RefreshSheetList(current);
    }

    private async Task Busy(string message, Func<CancellationToken, Task> operation, bool startup = false,
        bool allowSheetSelection = false)
    {
        if (work is not null) return;
        using var cancellation = new CancellationTokenSource();
        work = cancellation;
        SheetList.IsEnabled = allowSheetSelection && !sheets.Any(NeedsComparison);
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
        var inputs = history?.Inputs ?? default;
        MinePathLabel.Text = inputs.Mine is { } mine ? $"{MineRole}  {mine.Path}" : "";
        TheirsPathLabel.Text = inputs.Theirs is { } theirs ? $"{TheirRole}  {theirs.Path}" : "";

        RolesPanel.Children.Clear();
        RolesPanel.Visibility = files.Mine is null || files.Base is not null || svnTarget is not null
            ? Visibility.Visible : Visibility.Collapsed;
        if (files.Mine is null)
        {
            var hint = new TextBlock { Text = "打开 .xlsx 工作簿以查看工作表与单元格差异" };
            hint.SetResourceReference(TextBlock.ForegroundProperty, "Muted");
            RolesPanel.Children.Add(hint);
            return;
        }
        void Add(string role, string path)
        {
            var row = new DockPanel { Margin = new(0, 1, 0, 1), ToolTip = path };
            var label = new TextBlock { Text = role, Width = 96, FontWeight = FontWeights.SemiBold };
            DockPanel.SetDock(label, Dock.Left);
            row.Children.Add(label);
            row.Children.Add(new TextBlock { Text = path, TextWrapping = TextWrapping.Wrap });
            RolesPanel.Children.Add(row);
        }
        if (files.Base is { } original) Add("共同原版", original.Path);
        if (svnTarget is { } target) Add("SVN 写回目标", target.Path);
    }

    private void UpdateButtons()
    {
        UndoButton.IsEnabled = work is null && history?.CanUndo == true;
        RedoButton.IsEnabled = work is null && history?.CanRedo == true;
        SaveButton.IsEnabled = work is null && history?.HasChanges == true;
        UnsavedState.Visibility = history?.HasChanges == true ? Visibility.Visible : Visibility.Collapsed;
        if (history?.HasChanges == true)
        {
            var sides = history.IsDirty(Side.Mine) && history.IsDirty(Side.Theirs) ? "两侧" :
                history.IsDirty(Side.Mine) ? MineRole : TheirRole;
            UnsavedState.Text = $"未保存 · {sides}";
        }
        ConflictNext.Visibility = ConflictPrevious.Visibility = ThreeWay ? Visibility.Visible : Visibility.Collapsed;
        ConflictNext.IsEnabled = ConflictPrevious.IsEnabled =
            threeWayReview?.Results.Any(result => result.Conflicts.Count > 0) == true;
    }

    private async void OnClosing(object? sender, CancelEventArgs e)
    {
        if (work is not null)
        {
            work.Cancel();
            e.Cancel = true;
            return;
        }
        if (history is { HasChanges: true } session)
        {
            var choice = Dialogs.ConfirmUnsaved(this, "退出", TemporaryTargets(session, includeSaved: true));
            if (choice != Dialogs.UnsavedChoice.Discard)
            {
                e.Cancel = true;
                if (choice == Dialogs.UnsavedChoice.Save && await SaveChanges(warnAboutTemporaryFiles: false))
                {
                    _ = Dispatcher.BeginInvoke(new Action(() =>
                    {
                        closingAfterSave = true;
                        try { Close(); }
                        finally { closingAfterSave = false; }
                    }));
                }
                return;
            }
        }
        else if (!closingAfterSave && history is { } savedSession &&
            TemporaryTargets(savedSession, includeSaved: true) is { Length: > 0 } temporaryPaths &&
            !Dialogs.ConfirmTemporaryFiles(this, temporaryPaths, "继续退出"))
        {
            e.Cancel = true;
            return;
        }
        if (externalMerge && savedMergeComplete) ExitCode = 0;
        history?.Dispose();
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
            if (e.Key == Key.S) { e.Handled = true; OnSave(sender, e); }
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

    private sealed class SheetComparison
    {
        public SheetAlignment Alignment { get; }
        public IReadOnlySet<int> ChangedRows { get; }
        public IReadOnlySet<int> ChangedColumns { get; }
        public int ChangedDataRowCount { get; }
        public int KeyIssueCount { get; }
        public bool HasContentChanges { get; }

        public SheetComparison(SheetAlignment alignment, CancellationToken token)
        {
            Alignment = alignment;
            var changedRows = new HashSet<int>();
            var changedColumns = new HashSet<int>();
            foreach (var row in alignment.Rows)
            {
                token.ThrowIfCancellationRequested();
                if (row.Issue is not null) KeyIssueCount++;
                if ((row.Positions.Mine > 0) != (row.Positions.Theirs > 0)) changedRows.Add(row.Id);
            }
            foreach (var column in alignment.Columns)
                if ((column.Positions.Mine > 0) != (column.Positions.Theirs > 0)) changedColumns.Add(column.Id);

            if (alignment.Data.Mine is { } mine && alignment.Data.Theirs is { } theirs)
            {
                CompareCells(Side.Mine, Side.Theirs, mine, theirs);
                CompareCells(Side.Theirs, Side.Mine, theirs, mine);
            }

            ChangedRows = changedRows;
            ChangedColumns = changedColumns;
            ChangedDataRowCount = changedRows.Count(id => !alignment.RowsById[id].IsHeader);
            HasContentChanges = changedRows.Count > 0 || alignment.SheetStructureChanged(Side.Mine, Side.Theirs);

            void CompareCells(Side side, Side other, SheetData sheet, SheetData otherSheet)
            {
                var rows = alignment.Rows.Where(row => row.Positions[side] > 0).ToDictionary(row => row.Positions[side]);
                var columns = alignment.Columns.Where(column => column.Positions[side] > 0)
                    .ToDictionary(column => column.Positions[side]);
                foreach (var (address, value) in sheet.Cells)
                {
                    token.ThrowIfCancellationRequested();
                    if (!rows.TryGetValue(address.Row, out var row) || !columns.TryGetValue(address.Column, out var column)) continue;
                    var otherValue = otherSheet.Get(row.Positions[other], column.Positions[other]);
                    if (value == otherValue) continue;
                    changedRows.Add(row.Id);
                    changedColumns.Add(column.Id);
                }
            }
        }
    }

    private sealed class SheetItem(SheetMatch match) : INotifyPropertyChanged
    {
        public SheetMatch Match { get; private set; } = match;
        public BySide<string?> SourceNames => Match.Sources.Select(source => source?.Name);
        public string Label => Match.Label;
        public SheetComparison? Comparison { get; private set; }
        public SheetAlignment? Alignment => Comparison?.Alignment;
        public string Status { get; private set; } = match.Sources.Mine is null ? "新增" :
            match.Sources.Theirs is null ? "删除" : "待比较";
        public event PropertyChangedEventHandler? PropertyChanged;
        public void SetComparison(SheetComparison comparison, ResultSheet? result)
        {
            Match = comparison.Alignment.Match;
            Comparison = comparison;
            var status = result?.Conflicts.Count > 0 ? $"冲突 {result.Conflicts.Count}" :
                Match.Sources.Mine is null && Match.Sources.Theirs is null ? "共同原版" :
                Match.Sources.Mine is null ? "新增" : Match.Sources.Theirs is null ? "删除" :
                comparison.KeyIssueCount != 0 ? "键待核对" : comparison.HasContentChanges ? "修改" :
                comparison.Alignment.Moved.Count != 0 ? "顺序" : "相同";
            if (Status == status) return;
            Status = status;
            PropertyChanged?.Invoke(this, new(nameof(Status)));
        }
    }
}
