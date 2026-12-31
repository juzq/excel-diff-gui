using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using ExcelDiff.Core;

namespace ExcelDiff.App;

public partial class MainWindow
{
    private const int RowContext = 10;
    private const int ColumnContext = 1;
    private const int IncrementalExpandRowLimit = 256;
    private const int IncrementalCollapseRowLimit = 32;
    private const int EagerHiddenColumnLimit = 128;

    private enum FoldAxis { Rows, Columns }

    private sealed record FoldRange(int Start, int End, bool AtEnd = false)
    {
        public int Count => End - Start;
    }

    private sealed record FoldSlot(FoldRange Range, bool Expanded)
    {
        public int HiddenCount => Expanded ? 0 : Range.Count;
        public bool UseIncrementalRowUpdates => Range.Count <= (Expanded ? IncrementalExpandRowLimit : IncrementalCollapseRowLimit);
    }

    private sealed class GridRows(List<object> items) : Collection<object>(items), INotifyCollectionChanged
    {
        public event NotifyCollectionChangedEventHandler? CollectionChanged;

        public int FindFold(FoldRange range) => items.FindIndex(item => item is FoldSlot fold && fold.Range == range);

        public void Toggle(int index, FoldSlot fold, SheetAlignment alignment, Side side, ResultSheet? result)
        {
            var first = index + 1;
            var count = fold.Range.Count;
            var previous = items[index];
            items[index] = fold;

            if (fold.UseIncrementalRowUpdates)
            {
                CollectionChanged?.Invoke(this, new(NotifyCollectionChangedAction.Replace, fold, previous, index));
                if (fold.Expanded)
                {
                    for (var offset = 0; offset < count; offset++)
                    {
                        var position = first + offset;
                        var row = CreateRow(offset);
                        items.Insert(position, row);
                        CollectionChanged?.Invoke(this, new(NotifyCollectionChangedAction.Add, row, position));
                    }
                }
                else
                {
                    for (var position = first + count - 1; position >= first; position--)
                    {
                        var row = items[position];
                        items.RemoveAt(position);
                        CollectionChanged?.Invoke(this, new(NotifyCollectionChangedAction.Remove, row, position));
                    }
                }
                return;
            }

            if (fold.Expanded)
            {
                var rows = new GridRow[count];
                for (var offset = 0; offset < rows.Length; offset++)
                    rows[offset] = CreateRow(offset);
                items.InsertRange(first, rows);
            }
            else items.RemoveRange(first, count);

            // WPF's DataGrid collection view requires single-item change notifications or a reset.
            CollectionChanged?.Invoke(this, new(NotifyCollectionChangedAction.Reset));

            GridRow CreateRow(int offset) => new(alignment, alignment.Rows[fold.Range.Start + offset], side, result);
        }
    }

    private static readonly Style FoldColumnCellStyle = new(typeof(DataGridCell))
    {
        Setters =
        {
            new Setter(BackgroundProperty, new DynamicResourceExtension("FoldBackground")),
            new Setter(FocusableProperty, false)
        }
    };

    private static IReadOnlyList<object> FoldRows(SheetGrids grids, IReadOnlyList<RowMatch> rows,
        SheetComparison comparison, ResultSheet? result, Filter filter)
    {
        grids.RowFoldCount = 0;
        if (filter != Filter.All) return rows;

        var conflictRows = result?.Conflicts.Keys.Where(target => target.Row > 0).Select(target => target.Row).ToHashSet();
        var anchors = Enumerable.Range(0, rows.Count).Where(index =>
        {
            var row = rows[index];
            return comparison.ChangedRows.Contains(row.Id) || comparison.Alignment.Moved.Contains(row.Id) ||
                row.Issue is not null || conflictRows?.Contains(row.Id) == true;
        });
        var folds = GetFoldSlots(rows.Count, anchors, RowContext, grids.ExpandedRows);
        if (folds.Length == 0) return rows;

        grids.RowFoldCount = folds.Length;
        var slots = new List<object>(rows.Count + folds.Length - folds.Sum(fold => fold.HiddenCount));
        var index = 0;
        foreach (var fold in folds)
        {
            while (index < fold.Range.Start) slots.Add(rows[index++]);
            slots.Add(fold);
            if (!fold.Expanded) index = fold.Range.End;
        }
        while (index < rows.Count) slots.Add(rows[index++]);
        return slots;
    }

    private bool UpdateColumns(SheetGrids grids, SheetComparison comparison, ResultSheet? result)
    {
        var columns = comparison.Alignment.Columns;
        var conflictColumns = result?.Conflicts.Keys.Where(target => target.Column > 0).Select(target => target.Column).ToHashSet();
        var anchors = Enumerable.Range(0, columns.Count).Where(index =>
            comparison.ChangedColumns.Contains(columns[index].Id) || conflictColumns?.Contains(columns[index].Id) == true);
        var folds = GetFoldSlots(columns.Count, anchors, ColumnContext, grids.ExpandedColumns);
        if (grids.ColumnFolds is not null && grids.ColumnFolds.SequenceEqual(folds)) return false;

        if (folds.Sum(fold => fold.HiddenCount) <= EagerHiddenColumnLimit) grids.KeepHiddenColumns = true;
        SetColumns(grids.Mine, columns, Side.Mine, folds, grids.KeepHiddenColumns);
        SetColumns(grids.Theirs, columns, Side.Theirs, folds, grids.KeepHiddenColumns);
        grids.ColumnFolds = folds;
        return true;
    }

    private static FoldSlot[] GetFoldSlots(int count, IEnumerable<int> anchors, int context, HashSet<FoldRange> expanded)
    {
        var folds = new List<FoldSlot>();
        var end = 0;
        foreach (var anchor in anchors)
        {
            var start = Math.Max(0, anchor - context);
            if (start > end) Add(new(end, start));
            end = Math.Min(count, anchor + context + 1);
        }
        if (end > 0 && end < count) Add(new(end, count, AtEnd: true));
        return folds.ToArray();

        void Add(FoldRange range) => folds.Add(new(range, expanded.Contains(range)));
    }

    private void ToggleFold(FoldAxis axis, FoldRange range)
    {
        if (work is not null || syncingCells || displayedGrids is not { Alignment: not null } grids) return;
        ClearHeaderSelection();
        var vertical = grids.Mine.Viewer?.VerticalOffset ?? 0;
        syncingCells = true;
        syncingScroll = true;
        try
        {
            if (axis == FoldAxis.Rows)
            {
                if (ToggleRows(grids, range) is not { } fold) return;
                if (selectedRow != 0 && FindGridRow(grids.Mine, selectedRow) is null) ResetSelection();
                if (vertical > 0 && !fold.UseIncrementalRowUpdates)
                    foreach (var grid in Grids) grid.Viewer?.ScrollToVerticalOffset(vertical);
            }
            else
            {
                if (!ToggleColumns(grids, range)) return;
                if (selectedColumn != 0 && FindGridColumn(grids.Mine, selectedColumn) is null) selectedColumn = 0;
            }

            if (selectedRow != 0) SelectGridCells(scroll: false, focus: null);
            else
                foreach (var grid in Grids)
                {
                    grid.CurrentCell = default;
                    grid.SelectedCells.Clear();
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

    private static FoldSlot? ToggleRows(SheetGrids grids, FoldRange range)
    {
        if (grids.Alignment is not { } alignment || grids.Mine.ItemsSource is not GridRows mine ||
            grids.Theirs.ItemsSource is not GridRows theirs) return null;
        var index = mine.FindFold(range);
        if (index < 0) return null;

        var fold = new FoldSlot(range, !grids.ExpandedRows.Remove(range));
        if (fold.Expanded) grids.ExpandedRows.Add(range);
        mine.Toggle(index, fold, alignment, Side.Mine, grids.Result);
        theirs.Toggle(index, fold, alignment, Side.Theirs, grids.Result);
        return fold;
    }

    private bool ToggleColumns(SheetGrids grids, FoldRange range)
    {
        if (grids.ColumnFolds is not { } folds || grids.Alignment is not { } alignment) return false;
        var index = Array.FindIndex(folds, fold => fold.Range == range);
        if (index < 0) return false;

        var fold = new FoldSlot(range, !grids.ExpandedColumns.Remove(range));
        if (fold.Expanded) grids.ExpandedColumns.Add(range);
        folds[index] = fold;

        if (!grids.KeepHiddenColumns)
        {
            // Wide sheets can start with only the columns that are actually displayed.
            var horizontal = grids.Mine.Viewer?.HorizontalOffset ?? 0;
            grids.KeepHiddenColumns = true;
            SetColumns(grids.Mine, alignment.Columns, Side.Mine, folds, keepHiddenColumns: true);
            SetColumns(grids.Theirs, alignment.Columns, Side.Theirs, folds, keepHiddenColumns: true);
            if (horizontal > 0)
                foreach (var grid in Grids) grid.Viewer?.ScrollToHorizontalOffset(horizontal);
            return true;
        }

        // Each pane keeps all data columns and the fold markers in alignment order.
        var marker = 1 + range.Start + index;
        var visibility = fold.Expanded ? Visibility.Visible : Visibility.Collapsed;
        foreach (var grid in Grids)
        {
            for (var offset = 1; offset <= range.Count; offset++)
                grid.Columns[marker + offset].Visibility = visibility;
            UpdateFoldButton((Button)grid.Columns[marker].Header, FoldAxis.Columns, fold);
        }
        return true;
    }

    private static Button CreateFoldButton(FoldAxis axis, FoldSlot fold, Action<FoldRange> toggle)
    {
        var button = new Button
        {
            Width = 32,
            Height = 21,
            MinHeight = 0,
            Margin = new(0),
            Padding = new(0),
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center
        };
        UpdateFoldButton(button, axis, fold);
        button.Click += (_, _) => toggle(fold.Range);
        return button;
    }

    private static void UpdateFoldButton(Button button, FoldAxis axis, FoldSlot fold)
    {
        var range = fold.Range;
        var arrow = axis == FoldAxis.Rows
            ? range.Start == 0 ? "↑" : range.AtEnd ? "↓" : "↕"
            : range.Start == 0 ? "←" : range.AtEnd ? "→" : "↔";
        var action = fold.Expanded ? "折叠这" : "展开折叠的";
        var tip = $"{action} {range.Count} {(axis == FoldAxis.Rows ? "行" : "列")}";
        button.Content = fold.Expanded ? "−" : arrow;
        button.ToolTip = tip;
        AutomationProperties.SetName(button, tip);
    }

    private sealed class RowNumberCell : ContentControl
    {
        private readonly DataGridCell cell;
        private readonly ComparisonCellText number;
        private readonly Action<FoldRange> toggle;

        public RowNumberCell(DataGridCell cell, object item, Style style, Action<FoldRange> toggle)
        {
            this.cell = cell;
            this.toggle = toggle;
            HorizontalContentAlignment = HorizontalAlignment.Stretch;
            VerticalContentAlignment = VerticalAlignment.Stretch;
            number = new ComparisonCellText(cell, -1, item) { Style = style };
            Update(item);
            DataContextChanged += (_, e) =>
            {
                if (ReferenceEquals(cell.Content, this)) Update(e.NewValue);
            };
        }

        private void Update(object? item)
        {
            if (item is FoldSlot fold)
            {
                Content = CreateFoldButton(FoldAxis.Rows, fold, toggle);
                cell.SetResourceReference(DataGridCell.BackgroundProperty, "FoldBackground");
            }
            else
            {
                var returningFromFold = Content is Button;
                Content = number;
                number.UpdateContent(item, force: returningFromFold);
            }
        }
    }

    private void RestoreScrollPosition(double horizontal, double vertical)
    {
        UpdateLayout();
        foreach (var viewer in new[] { MineGrid.Viewer, TheirsGrid.Viewer })
        {
            viewer?.ScrollToHorizontalOffset(horizontal);
            viewer?.ScrollToVerticalOffset(vertical);
        }
        UpdateLayout();
    }
}
