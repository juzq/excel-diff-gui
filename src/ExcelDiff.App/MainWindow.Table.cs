using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelDiff.Core;

namespace ExcelDiff.App;

public partial class MainWindow
{
    // Keep a bounded set of columns realized to avoid rebinding cells during horizontal scrolling.
    private const int NonVirtualizedDataColumnLimit = 32;
    private const int DeferredVerticalScrollRowThreshold = 1_000;

    private bool syncingCells;
    private bool syncingScroll;
    private int selectedRow;
    private int selectedColumn;
    private ChangeTarget? selectedTarget;
    private const int SheetGridCacheSize = 3;
    private const int CachedRowLimit = 100_000;
    private readonly List<SheetGrids> sheetGrids = [];
    private readonly SheetGrids emptyGrids;
    private SheetGrids? displayedGrids;
    private ComparisonGrid MineGrid => displayedGrids!.Mine;
    private ComparisonGrid TheirsGrid => displayedGrids!.Theirs;

    private enum Filter { All, Content, Order, Key, Conflicts }
    private Filter CurrentFilter => (Filter)Math.Max(0, RowFilter.SelectedIndex);
    private ComparisonGrid[] Grids => [MineGrid, TheirsGrid];

    private void ResetSelection()
    {
        ClearHeaderSelection();
        selectedRow = 0;
        selectedColumn = 0;
        selectedTarget = null;
    }

    private void RenderTable(bool selectTarget = false)
    {
        if (displayedGrids is null || syncingCells) return;
        var comparison = current?.Comparison;
        var result = current is null ? null : threeWayReview?.Get(current.Match);
        var filter = CurrentFilter;
        var grids = comparison is null ? emptyGrids : GetSheetGrids(current!, comparison.Alignment);
        var switchGrids = displayedGrids != grids;
        var rebuildRows = grids.Filter != filter || !ReferenceEquals(grids.Result, result);
        if (!switchGrids && !rebuildRows && !selectTarget) return;

        ClearHeaderSelection();
        syncingCells = true;
        syncingScroll = true;
        try
        {
            var horizontal = grids.Mine.Viewer?.HorizontalOffset ?? 0;
            var vertical = grids.Mine.Viewer?.VerticalOffset ?? 0;
            var replacedRows = false;
            var replacedColumns = false;
            if (switchGrids || rebuildRows)
            {
                var alignment = comparison?.Alignment;
                MineLabel.Text = alignment?.Data.Mine?.Name ?? (files.Mine is null ? "" : "缺少此工作表");
                TheirsLabel.Text = alignment?.Data.Theirs?.Name ?? (files.Theirs is null ? "" : "缺少此工作表");
                var anchor = alignment?.Key;
                MatchSummary.Text = alignment switch
                {
                    null => "",
                    { Key: { } key } => "主键  " + string.Join(" + ", key.Columns.Select(id => alignment.ColumnsById[id].Label)),
                    { UsesContentAlignment: true } => "按行内容对齐",
                    _ => "按 Excel 行号"
                };
                if (anchor is { Unique: false })
                    MatchSummary.Text += $"  ·  {comparison!.KeyIssueCount} 行待核对";
                CompareBar.IsEnabled = work is null && alignment is not null;
            }

            if (comparison is not null && rebuildRows)
            {
                var alignment = comparison.Alignment;
                var rows = VisibleRows(comparison, result, filter);
                var slots = FoldRows(grids, rows, comparison, result, filter);
                replacedRows = !RefreshRowsInPlace(grids, alignment, slots, result);
                if (replacedRows)
                {
                    grids.Mine.ItemsSource = CreateItems(Side.Mine);
                    grids.Theirs.ItemsSource = CreateItems(Side.Theirs);
                }
                replacedColumns = UpdateColumns(grids, comparison, result);

                GridRows CreateItems(Side side) => new(slots.Select(slot => slot is RowMatch row
                    ? new GridRow(alignment, row, side, result) : slot).ToList());
            }

            grids.Filter = filter;
            grids.Result = result;
            ShowSheetGrids(grids);

            if (selectTarget && selectedTarget is { Row: 0, Column: > 0 })
                selectedRow = MineGrid.Items.OfType<GridRow>().FirstOrDefault()?.Row.Id ?? 0;
            if ((replacedRows || switchGrids) && selectedRow != 0 && FindGridRow(MineGrid, selectedRow) is null)
            {
                selectedRow = 0;
                selectedColumn = 0;
            }
            if (selectedColumn != 0 && FindGridColumn(MineGrid, selectedColumn) is null) selectedColumn = 0;

            if (selectedRow == 0 && (selectTarget || switchGrids || replacedRows || replacedColumns))
            {
                foreach (var grid in Grids)
                {
                    grid.CurrentCell = default;
                    grid.SelectedCells.Clear();
                    if (selectTarget && selectedColumn != 0) grid.ScrollIntoView(null, FindGridColumn(grid, selectedColumn));
                }
            }
            else if (replacedRows || replacedColumns || selectTarget || switchGrids)
                SelectGridCells(scroll: true, focus: null);

            if (replacedColumns && !switchGrids && !selectTarget)
                RestoreScrollPosition(horizontal, vertical);
        }
        finally
        {
            syncingScroll = false;
            syncingCells = false;
            UpdateSelection();
            UpdateStatus();
        }
    }

    private SheetGrids GetSheetGrids(SheetItem item, SheetAlignment alignment)
    {
        var index = sheetGrids.FindIndex(grids => grids.Item == item && (grids.Alignment == alignment ||
            grids.Alignment!.Columns.SequenceEqual(alignment.Columns)));
        var grids = index >= 0 ? sheetGrids[index] : CreateSheetGrids(alignment, item);
        if (index >= 0) sheetGrids.RemoveAt(index);
        if (grids.Alignment != alignment)
        {
            grids.Alignment = alignment;
            grids.Filter = null;
            grids.ExpandedRows.Clear();
            grids.ExpandedColumns.Clear();
        }
        sheetGrids.Add(grids);
        return grids;
    }

    private static bool RefreshRowsInPlace(SheetGrids grids, SheetAlignment alignment,
        IReadOnlyList<object> rows, ResultSheet? result)
    {
        if (grids.Mine.ItemsSource is not GridRows mine || grids.Theirs.ItemsSource is not GridRows theirs ||
            mine.Count != rows.Count) return false;
        for (var index = 0; index < rows.Count; index++)
        {
            if (mine[index] is GridRow { Row: var previous } && rows[index] is RowMatch next)
            {
                if (previous.Id != next.Id || previous.Positions != next.Positions) return false;
            }
            else if (!Equals(mine[index], rows[index])) return false;
        }
        for (var index = 0; index < rows.Count; index++)
        {
            if (rows[index] is not RowMatch row) continue;
            ((GridRow)mine[index]).Update(alignment, row, result);
            ((GridRow)theirs[index]).Update(alignment, row, result);
        }
        RefreshVisibleCells(grids.Mine);
        RefreshVisibleCells(grids.Theirs);
        return true;
    }

    private static void RefreshVisibleCells(DependencyObject element)
    {
        if (element is ComparisonCellText text)
        {
            text.Refresh();
            return;
        }
        for (var index = 0; index < VisualTreeHelper.GetChildrenCount(element); index++)
            RefreshVisibleCells(VisualTreeHelper.GetChild(element, index));
    }

    private SheetGrids CreateSheetGrids(SheetAlignment? alignment, SheetItem? item = null)
    {
        var style = (Style)FindResource(typeof(DataGrid));
        return new(item, alignment, CreateGrid(), CreateGrid());

        ComparisonGrid CreateGrid()
        {
            var grid = new ComparisonGrid { Style = style, IsReadOnly = true };
            grid.Loaded += OnGridLoaded;
            grid.CurrentCellChanged += OnCurrentCell;
            grid.PreviewMouseLeftButtonDown += OnSelectHeader;
            grid.PreviewMouseLeftButtonDown += OnEditCell;
            grid.PreviewMouseRightButtonUp += OnCopyMenu;
            return grid;
        }
    }

    private void ShowSheetGrids(SheetGrids grids)
    {
        if (displayedGrids == grids) return;
        if (displayedGrids is { } previous)
            previous.Mine.Visibility = previous.Theirs.Visibility = Visibility.Collapsed;
        displayedGrids = grids;
        if (grids.Mine.Parent is null)
        {
            MineGridHost.Children.Add(grids.Mine);
            TheirsGridHost.Children.Add(grids.Theirs);
        }
        grids.Mine.Visibility = grids.Theirs.Visibility = Visibility.Visible;

        while (sheetGrids.Count > SheetGridCacheSize ||
               sheetGrids.Where(item => item != grids).Sum(item => item.Alignment!.Rows.Count) > CachedRowLimit)
        {
            var oldest = sheetGrids[0];
            sheetGrids.RemoveAt(0);
            MineGridHost.Children.Remove(oldest.Mine);
            TheirsGridHost.Children.Remove(oldest.Theirs);
        }
    }

    private void ClearSheetGrids()
    {
        ShowSheetGrids(emptyGrids);
        foreach (var grids in sheetGrids)
        {
            MineGridHost.Children.Remove(grids.Mine);
            TheirsGridHost.Children.Remove(grids.Theirs);
        }
        sheetGrids.Clear();
        emptyGrids.Filter = null;
    }

    private static IReadOnlyList<RowMatch> VisibleRows(SheetComparison comparison, ResultSheet? result, Filter filter)
    {
        var alignment = comparison.Alignment;
        if (filter == Filter.All) return alignment.Rows;

        var conflictRows = filter is Filter.Content or Filter.Conflicts
            ? result?.Conflicts.Keys.Select(target => target.Row).ToHashSet() : null;
        return alignment.Rows.Where(row => filter switch
        {
            Filter.Content => comparison.ChangedRows.Contains(row.Id) || row.Issue is not null ||
                conflictRows?.Contains(row.Id) == true,
            Filter.Order => alignment.Moved.Contains(row.Id),
            Filter.Key => row.Issue is not null,
            Filter.Conflicts => conflictRows?.Contains(row.Id) == true,
            _ => true
        }).ToArray();
    }

    private void SetColumns(DataGrid grid, IReadOnlyList<ColumnMatch> columns, Side side, FoldSlot[] folds, bool keepHiddenColumns)
    {
        var existing = grid.Columns.OfType<ComparisonColumn>().ToDictionary(column => column.ColumnId);
        grid.Columns.Clear();
        var gridColumnCount = columns.Count + folds.Length - (keepHiddenColumns ? 0 : folds.Sum(fold => fold.HiddenCount));
        grid.EnableColumnVirtualization = gridColumnCount > NonVirtualizedDataColumnLimit;
        grid.Columns.Add(existing.GetValueOrDefault(0) ?? new ComparisonColumn(-1, 0, range => ToggleFold(FoldAxis.Rows, range))
        {
            Header = new GridColumnHeader("行号", "右键复制整张工作表"),
            CellStyle = selectedRowHeaderStyle ??= new Style(typeof(DataGridCell))
            {
                Triggers = { HeaderSelectionTrigger(ChangeScope.Row, "DataContext.Row.Id") }
            },
            Width = new(58),
            IsReadOnly = true,
            ElementStyle = RowNumberStyle
        });
        var foldIndex = 0;
        var hiddenEnd = 0;
        for (var index = 0; index < columns.Count; index++)
        {
            if (foldIndex < folds.Length && folds[foldIndex].Range.Start == index)
            {
                var fold = folds[foldIndex++];
                grid.Columns.Add(new DataGridTextColumn
                {
                    Header = CreateFoldButton(FoldAxis.Columns, fold, range => ToggleFold(FoldAxis.Columns, range)),
                    HeaderStyle = (Style)FindResource("FoldColumnHeader"),
                    CellStyle = FoldColumnCellStyle,
                    Width = new(38),
                    MinWidth = 38,
                    CanUserResize = false,
                    IsReadOnly = true
                });
                if (!fold.Expanded)
                {
                    if (!keepHiddenColumns)
                    {
                        index = fold.Range.End - 1;
                        continue;
                    }
                    hiddenEnd = fold.Range.End;
                }
            }
            var column = columns[index];
            var dataColumn = existing.GetValueOrDefault(column.Id) ?? CreateDataColumn(column, index, side);
            dataColumn.Visibility = index < hiddenEnd ? Visibility.Collapsed : Visibility.Visible;
            grid.Columns.Add(dataColumn);
        }
        grid.FrozenColumnCount = 1;
    }

    private ComparisonColumn CreateDataColumn(ColumnMatch column, int index, Side side)
    {
        var matchedLabel = column.Label;
        var position = column.Positions[side];
        var address = position == 0 ? "—" : Address.Letters(position);
        var label = column.Labels[side];
        var title = label.Length == 0 ? matchedLabel : label;
        return new ComparisonColumn(index, column.Id)
        {
            Header = new GridColumnHeader(title.Length == 0 ? address : address + "  " + title,
                $"{address}  {title}".TrimEnd() + " · Ctrl 或 Shift 多选，右键复制"),
            HeaderStyle = selectedColumnHeaderStyle ??= new Style(typeof(DataGridColumnHeader),
                (Style)FindResource(typeof(DataGridColumnHeader)))
            {
                Triggers = { HeaderSelectionTrigger(ChangeScope.Column, "Column.ColumnId") }
            },
            MinWidth = 64,
            Width = new(Math.Clamp(matchedLabel.Length * 7 + 24, 118, 245)),
            ElementStyle = CellTextStyle,
            CellStyle = SelectedCellStyle
        };
    }

    private static readonly Style RowNumberStyle = new(typeof(TextBlock))
    {
        Setters =
        {
            new Setter(TextBlock.MarginProperty, new Thickness(6, 0, 4, 0)),
            new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center),
            new Setter(TextBlock.FontFamilyProperty, new FontFamily("Consolas, Microsoft YaHei UI")),
            new Setter(TextBlock.ForegroundProperty, new DynamicResourceExtension("Muted"))
        }
    };

    private static readonly Style CellTextStyle = new(typeof(TextBlock))
    {
        Setters =
        {
            new Setter(TextBlock.MarginProperty, new Thickness(6, 0, 5, 0)),
            new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis),
            new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center)
        }
    };

    private static readonly Style SelectedCellStyle = new(typeof(DataGridCell))
    {
        Triggers =
        {
            new Trigger
            {
                Property = DataGridCell.IsSelectedProperty,
                Value = true,
                Setters =
                {
                    new Setter(BorderBrushProperty, new DynamicResourceExtension("Accent")),
                    new Setter(BorderThicknessProperty, new Thickness(2)),
                    new Setter(DataGridCell.ForegroundProperty, new DynamicResourceExtension("SelectedCellText"))
                }
            }
        }
    };

    private sealed record GridColumnHeader(string Text, string Tip);

    private sealed class ComparisonColumn(int columnIndex, int columnId, Action<FoldRange>? toggleRows = null) : DataGridTextColumn
    {
        public int ColumnId => columnId;

        protected override FrameworkElement GenerateElement(DataGridCell cell, object dataItem) =>
            toggleRows is null ? new ComparisonCellText(cell, columnIndex, dataItem) { Style = ElementStyle }
                : new RowNumberCell(cell, dataItem, ElementStyle, toggleRows);
    }

    private sealed class ComparisonCellText : TextBlock
    {
        private readonly DataGridCell cell;
        private readonly int columnIndex;
        private object? displayedItem;

        public ComparisonCellText(DataGridCell cell, int columnIndex, object dataItem)
        {
            this.cell = cell;
            this.columnIndex = columnIndex;
            DataContextChanged += OnDataContextChanged;
            UpdateContent(dataItem);
        }

        private void OnDataContextChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            // A recycled cell can disconnect its old text element after preparing new content.
            if (ReferenceEquals(cell.Content, this) || cell.Content is RowNumberCell number && ReferenceEquals(number.Content, this))
                UpdateContent(e.NewValue);
        }

        public void Refresh() => UpdateContent(cell.DataContext, force: true);

        public void UpdateContent(object? item, bool force = false)
        {
            if (!force && ReferenceEquals(displayedItem, item)) return;
            displayedItem = item;
            var row = item as GridRow;
            if (columnIndex < 0)
            {
                Text = row?.Number ?? "";
                ToolTip = row?.RowTip;
                if (item is FoldSlot) cell.SetResourceReference(DataGridCell.BackgroundProperty, "FoldBackground");
                else cell.ClearValue(DataGridCell.BackgroundProperty);
            }
            else if (row is not null && columnIndex < row.Alignment.Columns.Count)
            {
                var display = row.GetCell(columnIndex);
                Text = display.Text;
                ToolTip = display.Tip;
                if (display.BackgroundKey is { } key) cell.SetResourceReference(DataGridCell.BackgroundProperty, key);
                else cell.Background = null;
            }
            else
            {
                Text = "";
                ToolTip = null;
                if (item is FoldSlot) cell.SetResourceReference(DataGridCell.BackgroundProperty, "FoldBackground");
                else cell.ClearValue(DataGridCell.BackgroundProperty);
            }
        }
    }

    private void OnFilter(object sender, SelectionChangedEventArgs e)
    {
        if (IsLoaded) RenderTable();
    }

    private void OnCurrentCell(object? sender, EventArgs e)
    {
        if (syncingCells || work is not null || sender is not DataGrid grid ||
            (grid != MineGrid && grid != TheirsGrid) || grid.CurrentCell.Item is not GridRow row ||
            grid.CurrentCell.Column is not ComparisonColumn column) return;
        ClearHeaderSelection();
        selectedRow = row.Row.Id;
        selectedColumn = column.ColumnId;
        selectedTarget = null;
        syncingCells = true;
        try { SelectGridCells(scroll: true, focus: grid); }
        finally { syncingCells = false; }
        UpdateSelection();
    }

    private void SelectGridCells(bool scroll, DataGrid? focus)
    {
        if (selectedRow == 0) return;
        foreach (var grid in Grids)
        {
            if (grid == focus || grid.Visibility != Visibility.Visible || FindGridRow(grid, selectedRow) is not { } row ||
                FindGridColumn(grid, selectedColumn) is not { } column) continue;
            if (scroll) grid.ScrollIntoView(row, column);
            var cell = new DataGridCellInfo(row, column);
            grid.CurrentCell = cell;
            grid.SelectedCells.Clear();
            grid.SelectedCells.Add(cell);
        }
    }

    private static GridRow? FindGridRow(DataGrid grid, int id) =>
        (grid.ItemsSource as GridRows)?.OfType<GridRow>().FirstOrDefault(row => row.Row.Id == id);

    private static ComparisonColumn? FindGridColumn(DataGrid grid, int id) =>
        grid.Columns.OfType<ComparisonColumn>().FirstOrDefault(column => column.ColumnId == id && column.Visibility == Visibility.Visible);

    private void UpdateSelection()
    {
        var item = current;
        var alignment = item?.Alignment;
        var result = item is null ? null : threeWayReview?.Get(item.Match);
        var row = alignment?.RowsById.GetValueOrDefault(selectedRow);
        var column = alignment?.ColumnsById.GetValueOrDefault(selectedColumn);
        string Point(Side side) => row is null || column is null || row.Positions[side] == 0 || column.Positions[side] == 0
            ? "—" : new Address(row.Positions[side], column.Positions[side]).ToString();
        SelectionText.Text = row is null ? "" : column is null
            ? $"{MineRole} {Position(row.Positions.Mine)}    {TheirRole} {Position(row.Positions.Theirs)}" :
            $"{MineRole} {Point(Side.Mine)}    {TheirRole} {Point(Side.Theirs)}";
        if (SelectedHeaders is { Count: > 0 } headers && (headers.Count > 1 || row is null))
            SelectionText.Text = $"已选 {headers.Count} {(selectedColumn == 0 ? "行" : "列")}";
        else if (row?.Issue is { } issue) SelectionText.Text += "    " + issue;

        var conflict = result is null ? null : ConflictFor(result);
        ConflictBanner.Visibility = conflict is not null ||
            CurrentFilter == Filter.Conflicts && result?.Conflicts.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        if (conflict is null)
        {
            ConflictText.Text = $"此表有 {result?.Conflicts.Count ?? 0} 个未解决冲突。使用「下个冲突」定位。";
            return;
        }
        var target = conflict.Target;
        if (target.Scope == ChangeScope.Cell)
        {
            var conflictRow = alignment!.RowsById[target.Row];
            var conflictColumn = alignment.ColumnsById[target.Column];
            string Describe(Side side) => DescribeValue(alignment.Value(side, conflictRow, conflictColumn));
            ConflictText.Text = $"{conflict.Reason}  ·  原值 {Describe(Side.Base)}  /  我方 {Describe(Side.Mine)}  /  对方 {Describe(Side.Theirs)}";
        }
        else
        {
            string Describe(Side side) => target.Scope switch
            {
                ChangeScope.Row => Position(alignment!.RowsById[target.Row].Positions[side]),
                ChangeScope.Column => alignment!.ColumnsById[target.Column].Positions[side] is var pos && pos > 0 ? Address.Letters(pos) : "缺少",
                _ => alignment!.Data[side]?.Name ?? "缺少"
            };
            ConflictText.Text = $"{conflict.Reason}  ·  原版 {Describe(Side.Base)}  /  我方 {Describe(Side.Mine)}  /  对方 {Describe(Side.Theirs)}";
            if (target.Scope is ChangeScope.Row or ChangeScope.Column && row is not null && column is not null)
                ConflictText.Text += $"  ·  当前格原值 {DescribeValue(alignment!.Value(Side.Base, row, column))}";
        }
    }

    private static string DescribeValue(CellValue value) => value.Kind == CellKind.Blank ? "（空白）" :
        $"「{value.Display}」({value.TypeName})";
    private static string Position(int index) => index == 0 ? "—" : index.ToString();

    private MergeConflict? ConflictFor(ResultSheet result)
    {
        if (selectedTarget is { } target && result.Conflicts.TryGetValue(target, out var selected)) return selected;
        foreach (var candidate in new[] { new ChangeTarget(ChangeScope.Cell, selectedRow, selectedColumn),
            new(ChangeScope.Row, selectedRow), new(ChangeScope.Column, Column: selectedColumn),
            new(ChangeScope.Sheet), new(ChangeScope.Name), new(ChangeScope.Order) })
            if (result.Conflicts.TryGetValue(candidate, out var conflict)) return conflict;
        return null;
    }

    private void UpdateStatus()
    {
        StatusText.ToolTip = null;
        if (current?.Comparison is not { } comparison)
        {
            StatusText.Text = sheets.Count == 0 ? "就绪" : "没有符合筛选条件的工作表";
            return;
        }
        var count = MineGrid.Items.Count - (displayedGrids?.RowFoldCount ?? 0);
        var result = threeWayReview?.Get(current.Match);
        StatusText.Text = $"{current.Label}  ·  显示 {count} 行  ·  内容变化 {comparison.ChangedDataRowCount}  ·  顺序变化 {comparison.Alignment.Moved.Count}" +
            (result is null ? "" : $"  ·  当前表待解决 {result.Conflicts.Count}");
    }

    private void OnGridLoaded(object sender, RoutedEventArgs e)
    {
        if (sender is not ComparisonGrid grid || grid.Viewer is not null || FindViewer(grid) is not { } scroll) return;
        grid.Viewer = scroll;
        // A thumb drag across a large sheet can trigger a new layout in both panes for each mouse move.
        scroll.IsDeferredScrollingEnabled = true;
        CommandManager.AddPreviewCanExecuteHandler(scroll, (_, command) =>
        {
            if (command.Command == ScrollBar.DeferScrollToHorizontalOffsetCommand ||
                command.Command == ScrollBar.DeferScrollToVerticalOffsetCommand &&
                grid.Items.Count < DeferredVerticalScrollRowThreshold)
            {
                command.CanExecute = false;
                command.Handled = true;
            }
        });
        scroll.ScrollChanged += (_, change) =>
        {
            if (syncingScroll || syncingCells || change.OriginalSource != scroll ||
                change.HorizontalChange == 0 && change.VerticalChange == 0) return;
            var other = grid == MineGrid ? TheirsGrid : grid == TheirsGrid ? MineGrid : null;
            if (other is not { IsVisible: true, Viewer: { } viewer }) return;

            syncingScroll = true;
            if (change.HorizontalChange != 0) viewer.ScrollToHorizontalOffset(scroll.HorizontalOffset);
            if (change.VerticalChange != 0) viewer.ScrollToVerticalOffset(scroll.VerticalOffset);
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() => syncingScroll = false));
        };
    }

    private sealed class ComparisonGrid : DataGrid
    {
        public ScrollViewer? Viewer { get; set; }
    }

    private sealed class SheetGrids(SheetItem? item, SheetAlignment? alignment, ComparisonGrid mine, ComparisonGrid theirs)
    {
        public SheetItem? Item { get; } = item;
        public SheetAlignment? Alignment { get; set; } = alignment;
        public ComparisonGrid Mine { get; } = mine;
        public ComparisonGrid Theirs { get; } = theirs;
        public Filter? Filter { get; set; }
        public ResultSheet? Result { get; set; }
        public HashSet<FoldRange> ExpandedRows { get; } = [];
        public HashSet<FoldRange> ExpandedColumns { get; } = [];
        public int RowFoldCount { get; set; }
        public FoldSlot[]? ColumnFolds { get; set; }
        public bool KeepHiddenColumns { get; set; }
    }

    private static ScrollViewer? FindViewer(DependencyObject root)
    {
        for (var index = 0; index < VisualTreeHelper.GetChildrenCount(root); index++)
        {
            var child = VisualTreeHelper.GetChild(root, index);
            if (child is ScrollViewer viewer) return viewer;
            if (FindViewer(child) is { } nested) return nested;
        }
        return null;
    }

    private sealed class GridRow(SheetAlignment alignment, RowMatch row, Side side, ResultSheet? result)
    {
        public SheetAlignment Alignment => alignment;
        public RowMatch Row => row;
        public string Number => Position(row.Positions[side]);
        public string RowTip => (row.Issue is null ? "" : row.Issue + " · ") +
            $"原版 {Position(row.Positions.Base)} / 左侧 {Position(row.Positions.Mine)} / 右侧 {Position(row.Positions.Theirs)} · Ctrl 或 Shift 多选，右键复制";

        public void Update(SheetAlignment nextAlignment, RowMatch nextRow, ResultSheet? nextResult)
        {
            alignment = nextAlignment;
            row = nextRow;
            result = nextResult;
        }

        public GridCell GetCell(int columnIndex)
        {
            var column = alignment.Columns[columnIndex];
            var conflict = result?.Conflicts.ContainsKey(new(ChangeScope.Cell, row.Id, column.Id)) == true ||
                result?.Conflicts.ContainsKey(new(ChangeScope.Row, row.Id)) == true ||
                result?.Conflicts.ContainsKey(new(ChangeScope.Column, Column: column.Id)) == true;
            var rowIndex = row.Positions[side];
            var colIndex = column.Positions[side];
            if (rowIndex == 0 || colIndex == 0)
                return new("", "此版本缺少对应的行或列", conflict ? "ConflictCell" : row.Issue is null ? "MissingCell" : "InvalidCell");

            var mine = alignment.Value(Side.Mine, row, column);
            var theirs = alignment.Value(Side.Theirs, row, column);
            var value = side == Side.Mine ? mine : theirs;
            var other = side == Side.Mine ? Side.Theirs : Side.Mine;
            var backgroundKey = conflict ? "ConflictCell" : row.Issue is not null ? "InvalidCell" :
                row.Positions[other] == 0 || column.Positions[other] == 0 ? side == Side.Mine ? "DeletedCell" : "AddedCell" :
                mine != theirs ? "ChangedCell" : row.IsHeader ? "GridHeader" : null;
            return new(value.Display, $"{new Address(rowIndex, colIndex)}  ·  {DescribeValue(value)}", backgroundKey);
        }
    }

    private readonly record struct GridCell(string Text, string Tip, string? BackgroundKey);
}
