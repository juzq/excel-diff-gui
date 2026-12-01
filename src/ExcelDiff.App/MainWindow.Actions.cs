using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using ExcelDiff.Core;

namespace ExcelDiff.App;

public partial class MainWindow
{
    private async void OnMatching(object sender, RoutedEventArgs e)
    {
        if (work is not null || current?.Alignment is not { } old || Dialogs.Match(this, old) is not { } rules) return;
        var item = current;
        await Busy("正在应用匹配设置…", async token =>
        {
            var alignment = await Task.Run(() => new SheetAlignment(item.Match, rules, token), token);
            if (merge is not null)
            {
                merge.Reconfigure(alignment);
                saved = false;
            }
            item.Alignment = alignment;
            item.Update(merge?.Get(item.Match));
            ResetSelection();
            RefreshSheetList(item);
            try { preferences.Put(files, item.Match, rules); }
            catch (Exception error) when (error is System.IO.IOException or UnauthorizedAccessException)
            {
                StatusText.Text = "规则已应用到当前会话，本地设置写入失败。";
                StatusText.ToolTip = error.Message;
            }
        });
    }

    private async void OnPairSheets(object sender, RoutedEventArgs e)
    {
        if (work is not null || sheets.Count < 2) return;
        if (Dialogs.PairSheets(this, sheets.Select(item => item.Match).ToArray(), current?.Match, ThreeWay) is not { } pair) return;
        var members = new[] { pair.Base, pair.Mine, pair.Theirs }.OfType<SheetSource>().ToHashSet();
        var touched = sheets.Where(item => new[] { item.Match.Sources.Base, item.Match.Sources.Mine, item.Match.Sources.Theirs }
            .OfType<SheetSource>().Any(members.Contains)).ToArray();
        var newMatch = new SheetMatch(pair);
        if (touched.Length == 1 && touched[0].Match == newMatch) return;
        await Busy("正在配对工作表…", async token =>
        {
            var newAlignment = await Task.Run(() => CreateAlignment(newMatch, token), token);
            merge?.Forget(touched.Select(item => item.Match));
            var next = new SheetItem(newMatch) { Alignment = newAlignment };
            if (merge is not null)
            {
                merge.Register(newAlignment);
                saved = false;
            }
            next.Update(merge?.Get(newMatch));
            var byMatch = sheets.ToDictionary(item => item.Match);
            sheets = Preferences.Pair(sheets.Select(item => item.Match).ToArray(), pair).Select(match =>
                match == newMatch ? next : byMatch.GetValueOrDefault(match) ?? new SheetItem(match)).ToList();
            try { preferences.SaveSheets(files, sheets.Select(item => item.Match)); }
            catch (Exception error) when (error is System.IO.IOException or UnauthorizedAccessException)
            {
                StatusText.ToolTip = error.Message;
            }
            ResetSelection();
            RefreshSheetList(next);
            if (ThreeWay || ChangedSheets.IsChecked == true) await LoadAll(token);
        });
    }

    private void OnTakeMine(object sender, RoutedEventArgs e) => ShowTakeMenu(TakeMine, Side.Mine);
    private void OnTakeTheirs(object sender, RoutedEventArgs e) => ShowTakeMenu(TakeTheirs, Side.Theirs);

    private void ShowTakeMenu(Button button, Side side)
    {
        if (work is not null || current?.Alignment is not { } sheet || merge?.Get(current.Match) is not { } result) return;
        var menu = new ContextMenu { PlacementTarget = button, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom };
        var hasSheet = sheet.Data[side] is not null;
        var row = sheet.RowsById.GetValueOrDefault(selectedRow);
        var column = sheet.ColumnsById.GetValueOrDefault(selectedColumn);
        if (ConflictFor(result) is { } conflict)
        {
            var deletes = conflict.Target.Scope switch
            {
                ChangeScope.Sheet => !hasSheet,
                ChangeScope.Row => sheet.RowsById[conflict.Target.Row].Positions[side] == 0,
                ChangeScope.Column => sheet.ColumnsById[conflict.Target.Column].Positions[side] == 0,
                _ => false
            };
            var label = deletes ? conflict.Target.Scope switch
            {
                ChangeScope.Sheet => "从结果中删除此 Sheet（解决冲突）",
                ChangeScope.Column => "从结果中删除此列（解决冲突）",
                _ => "从结果中删除此行（解决冲突）"
            } : "用此版本解决当前冲突";
            Add(label, conflict.Target);
            menu.Items.Add(new Separator());
        }

        if (row is { Issue: null } && column is not null && row.Positions[side] > 0 && column.Positions[side] > 0 &&
            result.Rows.Contains(row.Id) && result.Columns.Contains(column.Id))
            Add("采纳此单元格", new(ChangeScope.Cell, row.Id, column.Id));
        if (row is not null && result.Present && (row.Positions[side] > 0 || result.Rows.Contains(row.Id)))
            Add(row.Positions[side] == 0 ? "从结果中删除此行" : "采纳此行", new(ChangeScope.Row, row.Id));
        if (column is not null && result.Present && (column.Positions[side] > 0 || result.Columns.Contains(column.Id)))
            Add(column.Positions[side] == 0 ? "从结果中删除此列" : "采纳此列", new(ChangeScope.Column, Column: column.Id));
        if (hasSheet && result.Present && sheet.Data[side]!.Name != result.Name)
            Add("采纳工作表名称", new(ChangeScope.Name));
        if (hasSheet && result.Present && sheet.Moved.Count > 0)
            Add("采纳此版本的记录顺序", new(ChangeScope.Order));
        if (hasSheet || result.Present)
            Add(hasSheet ? "采纳整张 Sheet" : "从结果中删除此 Sheet", new(ChangeScope.Sheet));
        if (menu.Items.Count == 0) menu.Items.Add(new MenuItem { Header = "当前版本无可采纳的项目", IsEnabled = false });
        menu.IsOpen = true;

        void Add(string label, ChangeTarget target)
        {
            var action = new MenuItem { Header = label };
            action.Click += (_, _) =>
            {
                if (current is null || merge is null) return;
                try
                {
                    if ((target.Scope == ChangeScope.Sheet || label.StartsWith("从结果中删除", StringComparison.Ordinal)) &&
                        MessageBox.Show(this, $"确认{label}？可撤销此操作。", Title, MessageBoxButton.YesNo,
                            MessageBoxImage.Question) != MessageBoxResult.Yes) return;
                    merge.Take(current.Match, target, side);
                    AfterAction();
                }
                catch (Exception error) { Report(error); }
            };
            menu.Items.Add(action);
        }
    }

    private void AfterAction()
    {
        saved = false;
        current?.Update(current is null ? null : merge?.Get(current.Match));
        RenderTable();
        UpdateButtons();
    }

    private void OnBeginningEdit(object sender, DataGridBeginningEditEventArgs e)
    {
        if (work is not null || current is null || e.Row.Item is not GridRow row ||
            e.Column.DisplayIndex < 1 || merge?.Get(current.Match) is not { Present: true } result ||
            !result.Rows.Contains(row.Row.Id) || !result.Columns.Contains(row.Alignment.Columns[e.Column.DisplayIndex - 1].Id))
            e.Cancel = true;
        else ResultGrid.PreparingCellForEdit += SetEditor;
    }

    private void SetEditor(object? sender, DataGridPreparingCellForEditEventArgs e)
    {
        ResultGrid.PreparingCellForEdit -= SetEditor;
        if (e.EditingElement is not TextBox editor || e.Row.Item is not GridRow row || current is null ||
            merge?.Get(current.Match) is not { } result) return;
        var value = result.Cell(row.Row.Id, row.Alignment.Columns[e.Column.DisplayIndex - 1].Id).Value;
        editor.Text = value.EditText;
        editor.ToolTip = "直接输入数值或公式。用英文单引号开头可保留文本，例如 '25。";
        editor.SelectAll();
    }

    private void OnCellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
    {
        if (e.EditAction != DataGridEditAction.Commit || current is null || merge is null ||
            e.EditingElement is not TextBox editor || e.Row.Item is not GridRow row) return;
        var col = row.Alignment.Columns[e.Column.DisplayIndex - 1].Id;
        try
        {
            var prior = merge.Get(current.Match)!.Cell(row.Row.Id, col).Value;
            var target = new ChangeTarget(ChangeScope.Cell, row.Row.Id, col);
            if (prior.EditText == editor.Text && !merge.Get(current.Match)!.Conflicts.ContainsKey(target)) return;
            var value = prior.EditText == editor.Text ? prior : CellValue.ParseEdit(editor.Text);
            merge.Edit(current.Match, row.Row.Id, col, value);
            Dispatcher.InvokeAsync(AfterAction, DispatcherPriority.Background);
        }
        catch (Exception error) { e.Cancel = true; Report(error); }
    }

    private async void OnNext(object sender, RoutedEventArgs e) => await Move(1, false);
    private async void OnPrevious(object sender, RoutedEventArgs e) => await Move(-1, false);
    private async void OnConflictNext(object sender, RoutedEventArgs e) => await Move(1, true);
    private async void OnConflictPrevious(object sender, RoutedEventArgs e) => await Move(-1, true);

    private async Task Move(int direction, bool conflicts)
    {
        if (work is not null || current is null) return;
        if (sheets.Any(item => item.Alignment is null))
            await Busy("正在查找差异…", LoadAll);
        Navigate(direction, conflicts);
    }

    private void Navigate(int direction, bool conflictsOnly)
    {
        var useConflicts = conflictsOnly || CurrentFilter == Filter.Conflicts;
        var targets = sheets.Where(item => item.Alignment is not null && (useConflicts || ChangedSheets.IsChecked != true || item.Status != "相同"))
            .SelectMany(item => Targets(item, useConflicts).Select(target => (item, target))).ToList();
        if (targets.Count == 0)
        {
            StatusText.Text = useConflicts ? "没有未解决冲突" : "当前筛选中没有差异";
            return;
        }

        var index = targets.FindIndex(pair => pair.item == current &&
            (selectedTarget is { } explicitTarget ? pair.target == explicitTarget :
                pair.target.Row == selectedRow && pair.target.Column == selectedColumn));
        if (index < 0)
        {
            var currentIndex = sheets.IndexOf(current!);
            index = direction > 0
                ? targets.FindIndex(pair => sheets.IndexOf(pair.item) >= currentIndex) - 1
                : targets.FindLastIndex(pair => sheets.IndexOf(pair.item) <= currentIndex) + 1;
            if (index < -1) index = -1;
            if (direction < 0 && index == 0) index = targets.Count;
        }
        var (item, target) = targets[(index + direction + targets.Count) % targets.Count];
        selectedTarget = target;
        selectedRow = target.Row == 0 && target.Column > 0 ? item.Alignment!.Rows.FirstOrDefault()?.Id ?? 0 : target.Row;
        selectedColumn = target.Column;
        if (useConflicts && CurrentFilter != Filter.All && CurrentFilter != Filter.Conflicts)
            RowFilter.SelectedIndex = (int)Filter.All;
        RefreshSheetList(item);
        if (selectedRow == 0)
            StatusText.Text = target.Scope switch
            {
                ChangeScope.Name => "工作表名称变化",
                ChangeScope.Column => "字段增删或改名",
                ChangeScope.Order => "记录顺序冲突",
                _ => "整张工作表新增、删除或存在冲突"
            };
    }

    private IEnumerable<ChangeTarget> Targets(SheetItem item, bool conflictsOnly)
    {
        var sheet = item.Alignment!;
        if (conflictsOnly)
        {
            foreach (var target in merge?.Get(item.Match)?.Conflicts.Keys ?? Enumerable.Empty<ChangeTarget>())
                yield return target;
            yield break;
        }
        if (CurrentFilter is Filter.All or Filter.Content)
        {
            if (sheet.Data.Mine is null || sheet.Data.Theirs is null) { yield return new(ChangeScope.Sheet); yield break; }
            if (sheet.Data.Mine.Name != sheet.Data.Theirs.Name) yield return new(ChangeScope.Name);
            foreach (var col in sheet.Columns.Where(col => col.Positions.Mine == 0 || col.Positions.Theirs == 0))
                yield return new(ChangeScope.Column, Column: col.Id);
        }
        foreach (var row in sheet.Rows)
        {
            if (CurrentFilter == Filter.Order)
            {
                if (sheet.Moved.Contains(row.Id)) yield return new(ChangeScope.Order, row.Id);
                continue;
            }
            if (row.Issue is not null || CurrentFilter != Filter.Key && (row.Positions.Mine == 0 || row.Positions.Theirs == 0))
            {
                yield return new(ChangeScope.Row, row.Id);
                continue;
            }
            if (CurrentFilter == Filter.Key) continue;
            foreach (var col in sheet.Columns)
                if (col.Positions.Mine > 0 && col.Positions.Theirs > 0 &&
                    sheet.Value(Side.Mine, row, col) != sheet.Value(Side.Theirs, row, col))
                    yield return new(ChangeScope.Cell, row.Id, col.Id);
        }
    }
}
