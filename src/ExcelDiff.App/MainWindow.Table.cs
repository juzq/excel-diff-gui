using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelDiff.Core;

namespace ExcelDiff.App;

public partial class MainWindow
{
    private bool syncingCells;
    private bool syncingScroll;
    private int selectedRow;
    private int selectedColumn;
    private ChangeTarget? selectedTarget;
    private SheetAlignment? displayedAlignment;
    private readonly Dictionary<DataGrid, ScrollViewer> viewers = [];

    private enum Filter { All, Content, Order, Key, Conflicts }
    private Filter CurrentFilter => (Filter)Math.Max(0, RowFilter.SelectedIndex);
    private DataGrid[] Grids => [MineGrid, TheirsGrid, ResultGrid];

    private void ResetSelection()
    {
        selectedRow = 0;
        selectedColumn = 0;
        selectedTarget = null;
    }

    private void RenderTable()
    {
        if (MineGrid is null || syncingCells) return;
        var alignment = current?.Alignment;
        var result = current is null ? null : merge?.Get(current.Match);
        MineLabel.Text = $"{MineRole}  ·  {alignment?.Data.Mine?.Name ?? (files.Mine is null ? "工作簿" : "缺少此工作表")}";
        TheirsLabel.Text = $"{TheirRole}  ·  {alignment?.Data.Theirs?.Name ?? (files.Theirs is null ? "工作簿" : "缺少此工作表")}";
        ResultLabel.Text = "合并结果  ·  " + (result is { Present: true } ? result.Name : "此工作表不在结果中");
        var anchor = alignment?.Key;
        MatchSummary.Text = alignment is null ? "" : anchor is null ? "按 Excel 行号" :
            "主键  " + string.Join(" + ", anchor.Columns.Select(id => alignment.ColumnsById[id].Label));
        if (anchor is { Unique: false })
            MatchSummary.Text += $"  ·  {alignment!.Rows.Count(row => row.Issue is not null)} 行待核对";
        CompareBar.IsEnabled = work is null && alignment is not null;

        syncingCells = true;
        syncingScroll = true;
        try
        {
            var rebuild = displayedAlignment != alignment || ResultGrid.Columns.Count == 0 && merge is not null;
            var rows = alignment?.Rows.Where(row => Visible(row, alignment, result)).ToList() ?? [];
            if (alignment is not null && result is not null)
            {
                // Use one row sequence in all panes. Outside the result's sequence, removed rows
                // remain visible near their source neighbours for review and navigation.
                var eligible = rows.Select(row => row.Id).ToHashSet();
                var order = result.Rows.Where(eligible.Contains).ToList();
                var included = order.ToHashSet();
                var next = 0;
                for (var index = 0; index < rows.Count; index++)
                    if (included.Contains(rows[index].Id)) rows[index] = alignment.RowsById[order[next++]];
            }
            if (rebuild)
            {
                foreach (var grid in Grids)
                {
                    grid.Columns.Clear();
                    grid.ItemsSource = null;
                }
                displayedAlignment = alignment;
            }
            if (alignment is null)
            {
                foreach (var grid in Grids) grid.ItemsSource = null;
                return;
            }

            var resultRows = result is null ? null : PhysicalPositions(result.Rows,
                alignment.Rows.Where(row => row.Positions[result.LayoutSide] > 0)
                    .Select(row => (row.Id, row.Positions[result.LayoutSide])));
            var resultCols = result is null ? null : PhysicalPositions(result.Columns,
                alignment.Columns.Where(col => col.Positions[result.LayoutSide] > 0)
                    .Select(col => (col.Id, col.Positions[result.LayoutSide])));
            SetGrid(MineGrid, Side.Mine, null);
            SetGrid(TheirsGrid, Side.Theirs, null);
            if (merge is not null) SetGrid(ResultGrid, null, result);
            if (selectedRow != 0 && rows.All(row => row.Id != selectedRow))
            {
                selectedRow = 0;
                selectedColumn = 0;
            }
            SelectGridCells(scroll: selectedRow > 0, focus: null);

            void SetGrid(DataGrid grid, Side? side, ResultSheet? actual)
            {
                grid.ItemsSource = rows.Select(row => new GridRow(alignment, row, side, actual, resultRows, resultCols)).ToArray();
                if (grid.Columns.Count == 0)
                {
                    grid.Columns.Add(new DataGridTextColumn
                    {
                        Header = "行号", Width = new(58), IsReadOnly = true,
                        Binding = new Binding(nameof(GridRow.Number)) { Mode = BindingMode.OneWay },
                        ElementStyle = RowNumberStyle
                    });
                    foreach (var column in alignment.Columns)
                        grid.Columns.Add(CreateColumn(column));
                    grid.FrozenColumnCount = 1;
                }
                for (var index = 0; index < alignment.Columns.Count; index++)
                {
                    var column = alignment.Columns[index];
                    var position = side is { } role ? column.Positions[role] : resultCols?.GetValueOrDefault(column.Id) ?? 0;
                    var label = side is { } columnRole ? column.Labels[columnRole] : column.Label;
                    grid.Columns[index + 1].Header = Header(position, label, column.Label);
                }
            }
        }
        finally
        {
            syncingScroll = false;
            syncingCells = false;
            UpdateSelection();
            UpdateStatus();
        }
    }

    private static Dictionary<int, int> PhysicalPositions(IEnumerable<int> currentOrder, IEnumerable<(int Id, int Position)> originals)
    {
        var gaps = new Dictionary<int, int>();
        var prior = 0;
        foreach (var (id, position) in originals.OrderBy(item => item.Position))
        {
            gaps[id] = position - prior - 1;
            prior = position;
        }
        var result = new Dictionary<int, int>();
        var current = 0;
        foreach (var id in currentOrder) result[id] = current += 1 + gaps.GetValueOrDefault(id);
        return result;
    }

    private static TextBlock Header(int position, string label, string matchedLabel)
    {
        var address = position == 0 ? "—" : Address.Letters(position);
        var full = string.IsNullOrEmpty(label) ? matchedLabel : label;
        return new TextBlock
        {
            Text = full.Length == 0 ? address : address + "  " + full,
            ToolTip = $"{address}  {full}".TrimEnd(), TextTrimming = TextTrimming.CharacterEllipsis,
            VerticalAlignment = VerticalAlignment.Center
        };
    }

    private bool Visible(RowMatch row, SheetAlignment sheet, ResultSheet? result) => CurrentFilter switch
    {
        Filter.Content => sheet.RowChanged(row, Side.Mine, Side.Theirs) || row.Issue is not null ||
            result?.Conflicts.Keys.Any(target => target.Row == row.Id) == true,
        Filter.Order => sheet.Moved.Contains(row.Id),
        Filter.Key => row.Issue is not null,
        Filter.Conflicts => result?.Conflicts.Keys.Any(target => target.Row == row.Id) == true,
        _ => true
    };

    private static readonly Style RowNumberStyle = new(typeof(TextBlock))
    {
        Setters =
        {
            new Setter(TextBlock.MarginProperty, new Thickness(6, 0, 4, 0)),
            new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center),
            new Setter(TextBlock.FontFamilyProperty, new FontFamily("Consolas, Microsoft YaHei UI")),
            new Setter(TextBlock.ForegroundProperty, Brush("#536977")),
            new Setter(TextBlock.ToolTipProperty, new Binding(nameof(GridRow.RowTip)))
        }
    };

    private static DataGridTextColumn CreateColumn(ColumnMatch column)
    {
        var path = $"[{column.Id}]";
        var content = new Style(typeof(TextBlock));
        content.Setters.Add(new Setter(TextBlock.MarginProperty, new Thickness(6, 0, 5, 0)));
        content.Setters.Add(new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis));
        content.Setters.Add(new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center));
        content.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, new Binding(path + ".Tip")));
        var cell = new Style(typeof(DataGridCell));
        cell.Setters.Add(new Setter(BackgroundProperty, new Binding(path + ".Background")));
        var highlight = new Trigger { Property = DataGridCell.IsSelectedProperty, Value = true };
        highlight.Setters.Add(new Setter(BorderBrushProperty, Brush("#00685E")));
        highlight.Setters.Add(new Setter(BorderThicknessProperty, new Thickness(2)));
        highlight.Setters.Add(new Setter(DataGridCell.ForegroundProperty, Brush("#173A3A")));
        cell.Triggers.Add(highlight);
        return new()
        {
            MinWidth = 64, Width = new(Math.Clamp(column.Label.Length * 7 + 24, 118, 245)),
            Binding = new Binding(path + ".Text") { Mode = BindingMode.TwoWay, UpdateSourceTrigger = UpdateSourceTrigger.Explicit },
            ElementStyle = content, CellStyle = cell
        };
    }

    private void OnFilter(object sender, SelectionChangedEventArgs e)
    {
        if (IsLoaded) RenderTable();
    }

    private void OnCurrentCell(object? sender, EventArgs e)
    {
        if (syncingCells || work is not null || sender is not DataGrid grid ||
            grid.CurrentCell.Item is not GridRow row || grid.CurrentCell.Column is not { } column) return;
        selectedRow = row.Row.Id;
        selectedColumn = column.DisplayIndex == 0 ? 0 : row.Alignment.Columns[column.DisplayIndex - 1].Id;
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
            if (grid == focus || grid.Visibility != Visibility.Visible || grid.Columns.Count == 0 ||
                grid.ItemsSource is not GridRow[] items) continue;
            var row = Array.Find(items, item => item.Row.Id == selectedRow);
            if (row is null) continue;
            var match = displayedAlignment?.ColumnsById.GetValueOrDefault(selectedColumn);
            var index = match is null ? 0 : displayedAlignment!.Columns.ToList().IndexOf(match) + 1;
            var column = grid.Columns[index];
            if (scroll) grid.ScrollIntoView(row, column);
            var cell = new DataGridCellInfo(row, column);
            grid.CurrentCell = cell;
            grid.SelectedCells.Clear();
            grid.SelectedCells.Add(cell);
        }
    }

    private void UpdateSelection()
    {
        var item = current;
        var alignment = item?.Alignment;
        var result = item is null ? null : merge?.Get(item.Match);
        var row = alignment?.RowsById.GetValueOrDefault(selectedRow);
        var column = alignment?.ColumnsById.GetValueOrDefault(selectedColumn);
        string Point(Side side) => row is null || column is null || row.Positions[side] == 0 || column.Positions[side] == 0
            ? "—" : new Address(row.Positions[side], column.Positions[side]).ToString();
        SelectionText.Text = row is null ? "" : column is null
            ? $"{MineRole} {Position(row.Positions.Mine)}    {TheirRole} {Position(row.Positions.Theirs)}" :
            $"{MineRole} {Point(Side.Mine)}    {TheirRole} {Point(Side.Theirs)}";
        if (row?.Issue is { } issue) SelectionText.Text += "    " + issue;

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
        if (current?.Alignment is not { } alignment)
        {
            StatusText.Text = sheets.Count == 0 ? "就绪" : "没有符合筛选条件的工作表";
            return;
        }
        var content = alignment.Rows.Count(row => !row.IsHeader && alignment.RowChanged(row, Side.Mine, Side.Theirs));
        var count = MineGrid.Items.Count;
        var result = merge?.Get(current.Match);
        StatusText.Text = $"{current.Label}  ·  显示 {count} 行  ·  内容变化 {content}  ·  顺序变化 {alignment.Moved.Count}" +
            (result is null ? "" : $"  ·  当前表待解决 {result.Conflicts.Count}");
    }

    private void OnGridLoaded(object sender, RoutedEventArgs e)
    {
        if (sender is not DataGrid grid || FindViewer(grid) is not { } scroll || !viewers.TryAdd(grid, scroll)) return;
        scroll.ScrollChanged += (_, change) =>
        {
            if (syncingScroll || syncingCells || change.OriginalSource != scroll ||
                change.HorizontalChange == 0 && change.VerticalChange == 0) return;
            syncingScroll = true;
            foreach (var (other, viewer) in viewers)
            {
                if (other == grid || !other.IsVisible) continue;
                if (change.HorizontalChange != 0) viewer.ScrollToHorizontalOffset(scroll.HorizontalOffset);
                if (change.VerticalChange != 0) viewer.ScrollToVerticalOffset(scroll.VerticalOffset);
            }
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() => syncingScroll = false));
        };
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

    private sealed class GridRow(SheetAlignment alignment, RowMatch row, Side? side, ResultSheet? result,
        IReadOnlyDictionary<int, int>? resultRows, IReadOnlyDictionary<int, int>? resultCols)
    {
        private static readonly Brush Insert = Brush("#DCEFE5");
        private static readonly Brush Delete = Brush("#F8E2DE");
        private static readonly Brush Change = Brush("#FFF0CB");
        private static readonly Brush Conflict = Brush("#FDD8C1");
        private static readonly Brush Invalid = Brush("#EEE5F8");
        private static readonly Brush Missing = Brush("#EDF2F4");
        private static readonly Brush HeaderColor = Brush("#EAF0F4");
        public SheetAlignment Alignment => alignment;
        public RowMatch Row => row;
        public string Number => Position(side is { } role ? row.Positions[role] : resultRows?.GetValueOrDefault(row.Id) ?? 0);
        public string RowTip => (row.Issue is null ? "" : row.Issue + " · ") +
            $"原版 {Position(row.Positions.Base)} / 左侧 {Position(row.Positions.Mine)} / 右侧 {Position(row.Positions.Theirs)}";

        public GridCell this[int columnId]
        {
            get
            {
                var column = alignment.ColumnsById[columnId];
                var changed = alignment.Value(Side.Mine, row, column) != alignment.Value(Side.Theirs, row, column);
                var conflict = result?.Conflicts.ContainsKey(new(ChangeScope.Cell, row.Id, columnId)) == true ||
                    result?.Conflicts.ContainsKey(new(ChangeScope.Row, row.Id)) == true ||
                    result?.Conflicts.ContainsKey(new(ChangeScope.Column, Column: columnId)) == true;
                if (side is { } source)
                {
                    var rowIndex = row.Positions[source];
                    var colIndex = column.Positions[source];
                    var other = source == Side.Mine ? Side.Theirs : Side.Mine;
                    var value = alignment.Value(source, row, column);
                    if (rowIndex == 0 || colIndex == 0) return new("", "此版本缺少对应的行或列", row.Issue is null ? Missing : Invalid);
                    var background = row.Issue is not null ? Invalid :
                        row.Positions[other] == 0 || column.Positions[other] == 0 ? source == Side.Mine ? Delete : Insert :
                        changed ? Change : row.IsHeader ? HeaderColor : null;
                    return new(value.Display, $"{new Address(rowIndex, colIndex)}  ·  {DescribeValue(value)}", background);
                }

                var outputRow = resultRows?.GetValueOrDefault(row.Id) ?? 0;
                var outputCol = resultCols?.GetValueOrDefault(columnId) ?? 0;
                if (result is not { Present: true } || outputRow == 0 || outputCol == 0)
                    return new("", "此行或列不在结果中", conflict ? Conflict : Missing);
                var choice = result.Cell(row.Id, columnId).Value;
                var changedResult = result.Overrides.ContainsKey((row.Id, columnId));
                return new(choice.Display, $"{new Address(outputRow, outputCol)}  ·  {DescribeValue(choice)}",
                    conflict ? Conflict : row.Issue is not null ? Invalid : changedResult ? Insert : row.IsHeader ? HeaderColor : null);
            }
        }
    }

    private sealed class GridCell(string text, string tip, Brush? background)
    {
        public string Text { get; set; } = text;
        public string Tip { get; } = tip;
        public Brush? Background { get; } = background;
    }
}
