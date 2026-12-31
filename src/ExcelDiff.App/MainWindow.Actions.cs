using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Media3D;
using ExcelDiff.OpenXml;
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
            var comparison = await Task.Run(() => new SheetComparison(new(item.Match, rules, token), token), token);
            threeWayReview?.Reconfigure(comparison.Alignment);
            item.SetComparison(comparison, threeWayReview?.Get(item.Match));
            ResetSelection();
            RefreshSheetList(item);
            try { preferences.Put(history!.Inputs, item.Match, rules); }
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
            var comparison = await Task.Run(() => CreateComparison(history!.Inputs, newMatch, token), token);
            threeWayReview?.Forget(touched.Select(item => item.Match));
            var next = new SheetItem(newMatch);
            next.SetComparison(comparison, threeWayReview?.Register(comparison.Alignment));
            var byMatch = sheets.ToDictionary(item => item.Match);
            sheets = Preferences.Pair(sheets.Select(item => item.Match).ToArray(), pair).Select(match =>
                match == newMatch ? next : byMatch.GetValueOrDefault(match) ?? new SheetItem(match)).ToList();
            try { preferences.SaveSheets(history!.Inputs, sheets.Select(item => item.Match)); }
            catch (Exception error) when (error is System.IO.IOException or UnauthorizedAccessException)
            {
                StatusText.ToolTip = error.Message;
            }
            ResetSelection();
            RefreshSheetList(next);
            if (ThreeWay || ChangedSheets.IsChecked == true) await LoadAll(token);
        });
    }

    private void OnCopyMenu(object sender, MouseButtonEventArgs e)
    {
        if (work is not null || sender is not DataGrid grid || current is not { Alignment: not null } item ||
            e.OriginalSource is not DependencyObject clicked || GetChangeTarget(clicked) is not { } target) return;
        ChangeTarget[] targets = [target];
        if (target.Scope is ChangeScope.Row or ChangeScope.Column)
        {
            if (SelectedHeaders?.Contains(target) != true) SelectHeader(grid, target, ModifierKeys.None);
            targets = SelectedHeaders!.ToArray();
        }
        else if (SelectedHeaders is not null)
        {
            ResetSelection();
            UpdateSelection();
        }
        var source = grid == MineGrid ? Side.Mine : Side.Theirs;
        var menu = new ContextMenu { PlacementTarget = grid, Placement = PlacementMode.MousePoint };
        menu.Items.Add(CreateCopyItem(item, target, targets, source));
        e.Handled = true;
        menu.IsOpen = true;
    }

    private async void OnEditCell(object sender, MouseButtonEventArgs e)
    {
        if (e.ClickCount != 2 || work is not null || history is null || sender is not DataGrid grid ||
            current is not { Alignment: { } alignment } item || e.OriginalSource is not DependencyObject clicked ||
            GetChangeTarget(clicked) is not { Scope: ChangeScope.Cell } target) return;

        var side = grid == MineGrid ? Side.Mine : Side.Theirs;
        var row = alignment.RowsById[target.Row];
        var column = alignment.ColumnsById[target.Column];
        var address = new Address(row.Positions[side], column.Positions[side]);
        if (address.Row == 0 || address.Column == 0 || alignment.Data[side] is not { } sheet) return;
        e.Handled = true;
        if (!history.CanEdit(side))
        {
            Report(new InvalidOperationException("写入目标与其他输入指向同一个文件。"));
            return;
        }
        var original = sheet.Get(address.Row, address.Column);
        var role = side == Side.Mine ? MineRole : TheirRole;
        if (Dialogs.EditCell(this, $"{role} · {sheet.Name} · {address}", original) is not { } value ||
            value == original) return;
        await StageChange(item, side, operation => operation.Edit(item.Match, target.Row, target.Column, value));
    }

    private static ChangeTarget? GetChangeTarget(DependencyObject clicked)
    {
        for (DependencyObject? element = clicked; element is not null; element = element switch
        {
            Visual or Visual3D => VisualTreeHelper.GetParent(element),
            FrameworkContentElement content => content.Parent,
            ContentElement content => ContentOperations.GetParent(content),
            _ => null
        })
        {
            if (element is Thumb) break;
            if (element is DataGridColumnHeader { Column: ComparisonColumn header })
                return header.ColumnId == 0 ? new(ChangeScope.Sheet) : new(ChangeScope.Column, Column: header.ColumnId);
            if (element is DataGridCell { DataContext: GridRow row, Column: ComparisonColumn cell })
                return cell.ColumnId == 0 ? new(ChangeScope.Row, row.Row.Id) :
                    new(ChangeScope.Cell, row.Row.Id, cell.ColumnId);
            if (element is DataGrid) break;
        }
        return null;
    }

    private MenuItem CreateCopyItem(SheetItem item, ChangeTarget target, ChangeTarget[] selection, Side source)
    {
        var sheet = item.Alignment!;
        var destination = source == Side.Mine ? Side.Theirs : Side.Mine;
        var targetName = destination == Side.Mine ? "左侧" : "右侧";
        int PositionOf(ChangeTarget selected, Side side) => selected.Scope switch
        {
            ChangeScope.Row => sheet.RowsById[selected.Row].Positions[side],
            ChangeScope.Column => sheet.ColumnsById[selected.Column].Positions[side],
            ChangeScope.Sheet => sheet.Data[side] is null ? 0 : 1,
            _ => 1
        };

        // Delete destination-only entries first, then insert source entries in their workbook order.
        var targets = selection.Where(selected => PositionOf(selected, source) > 0 ||
            PositionOf(selected, destination) > 0).OrderBy(selected => PositionOf(selected, source)).ToArray();
        var deletes = targets.Count(selected => PositionOf(selected, source) == 0);
        var unit = target.Scope == ChangeScope.Row ? "行" : "列";
        var suffix = "";
        if (targets.Length > 1)
        {
            var removal = deletes > 0 ? $"，含删除 {deletes} {unit}" : "";
            suffix = $"（{targets.Length} {unit}{removal}）";
        }
        else if (deletes > 0)
            suffix = target.Scope == ChangeScope.Sheet ? "（删除工作表）" : $"（删除该{unit}）";

        string? blocked = null;
        if (!history!.CanEdit(destination))
            blocked = "输入和目标指向同一文件，无法复制。";
        else if (target.Scope != ChangeScope.Sheet && (sheet.Data[source] is null || sheet.Data[destination] is null))
            blocked = "请先复制整张工作表。";
        else if (target.Scope == ChangeScope.Cell)
        {
            var row = sheet.RowsById[target.Row];
            var column = sheet.ColumnsById[target.Column];
            if (row.Issue is not null)
                blocked = "此行无法唯一匹配，请先调整主键或复制整行。";
            else if (row.Positions[source] == 0 || row.Positions[destination] == 0 ||
                column.Positions[source] == 0 || column.Positions[destination] == 0)
                blocked = "请先复制对应的行或列。";
            else if (sheet.Value(source, row, column) == sheet.Value(destination, row, column))
                blocked = "两侧单元格的内容相同。";
        }
        else if (targets.Length == 0)
            blocked = "两侧都没有要复制的内容。";

        var option = new MenuItem
        {
            Header = $"复制到{targetName}{suffix}",
            IsEnabled = blocked is null,
            ToolTip = blocked ?? $"点击顶部「保存」后写入 {history.TargetPath(destination)}"
        };
        ToolTipService.SetShowOnDisabled(option, true);
        option.Click += async (_, _) => await StageChange(item, destination,
            operation => operation.TakeMany(item.Match, targets, source));
        return option;
    }

    private async Task StageChange(SheetItem item, Side destination, Action<MergeSession> change)
    {
        if (work is not null || history is not { } session || !sheets.Contains(item)) return;
        await Busy("正在应用改动…", async token =>
        {
            if (sheets.Any(sheet => sheet.Alignment is null)) await LoadAll(token);
            var alignments = sheets.Select(sheet => sheet.Alignment!).ToArray();
            if (await Task.Run(() =>
            {
                var operation = new MergeSession(destination, false);
                foreach (var alignment in alignments) operation.Register(alignment);
                change(operation);
                return session.Apply(operation, token);
            }, token))
                await RefreshAfterEdit("已修改，等待保存");
        }, allowSheetSelection: true);
    }

    private async void OnSave(object sender, RoutedEventArgs e) => await SaveChanges();

    private static string[] TemporaryTargets(WorkbookHistory session, bool includeSaved = false)
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (localAppData.Length == 0) return [];
        var tempPrefix = Path.Combine(localAppData, "Temp") + Path.DirectorySeparatorChar;
        return new[] { Side.Mine, Side.Theirs }
            .Where(side => session.IsDirty(side) || includeSaved && session.HasSavedChanges(side))
            .Select(session.TargetPath)
            .Where(path => path.StartsWith(tempPrefix, StringComparison.OrdinalIgnoreCase))
            .ToArray();
    }

    private async Task<bool> SaveChanges(bool warnAboutTemporaryFiles = true)
    {
        if (work is not null || history is not { HasChanges: true } session) return false;
        if (warnAboutTemporaryFiles && TemporaryTargets(session) is { Length: > 0 } temporaryPaths &&
            !Dialogs.ConfirmTemporaryFiles(this, temporaryPaths, "继续保存")) return false;
        var sides = session.IsDirty(Side.Mine) && session.IsDirty(Side.Theirs) ? "两侧" :
            session.IsDirty(Side.Mine) ? MineRole : TheirRole;
        var saved = false;
        await Busy("正在保存工作簿…", async token =>
        {
            await Task.Run(() => session.Save(token), token);
            saved = true;
            savedMergeComplete = svnTarget is not null && session.HasSavedOutput &&
                sheets.All(item => item.Alignment is not null) &&
                threeWayReview?.Results.Any(result => result.Conflicts.Count > 0) == false;
            StatusText.Text = $"已保存{sides}工作簿";
            StatusText.ToolTip = null;
        });
        return saved;
    }

    private async Task<Dialogs.UnsavedChoice> ConfirmUnsaved(string action)
    {
        var choice = Dialogs.ConfirmUnsaved(this, action);
        return choice == Dialogs.UnsavedChoice.Save && !await SaveChanges()
            ? Dialogs.UnsavedChoice.Cancel : choice;
    }

    private async void OnUndo(object sender, RoutedEventArgs e) => await ApplyHistory(backwards: true);
    private async void OnRedo(object sender, RoutedEventArgs e) => await ApplyHistory(backwards: false);

    private async Task ApplyHistory(bool backwards)
    {
        if (work is not null || history is not { } session || !(backwards ? session.CanUndo : session.CanRedo)) return;
        var label = backwards ? "撤销" : "恢复";
        await Busy($"正在{label}…", async _ =>
        {
            if ((backwards ? session.Undo() : session.Redo()) is not null)
                await RefreshAfterEdit($"已{label}");
        }, allowSheetSelection: true);
    }

    private async Task RefreshAfterEdit(string status)
    {
        var session = history!;
        var sources = session.Files;
        // Keep the current view live until every sheet has a completed comparison.
        var (compared, review) = await Task.Run(() => CompareSheets(sources, session.Inputs, CancellationToken.None));
        var selected = current;
        var oldGrid = MineGrid;
        var oldRows = oldGrid.ItemsSource;
        var horizontal = oldGrid.Viewer?.HorizontalOffset ?? 0;
        var vertical = oldGrid.Viewer?.VerticalOffset ?? 0;
        var previous = sheets.ToDictionary(item => item.SourceNames);
        files = sources;
        threeWayReview = review;
        sheets = compared.Select(updated =>
        {
            if (!previous.TryGetValue(updated.SourceNames, out var item)) return updated;
            item.SetComparison(updated.Comparison!, review?.Get(updated.Match));
            return item;
        }).ToList();
        var next = selected is not null && !sheets.Contains(selected)
            ? sheets.FirstOrDefault(item => item.Match.Name == selected.Match.Name) : selected;
        RefreshSheetList(next);

        if (next is not null && current == next &&
            (oldGrid != MineGrid || !ReferenceEquals(oldRows, MineGrid.ItemsSource)))
        {
            syncingScroll = true;
            try { RestoreScrollPosition(horizontal, vertical); }
            finally { syncingScroll = false; }
        }
        StatusText.Text = status;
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
        if (useConflicts && CurrentFilter != Filter.All && CurrentFilter != Filter.Conflicts)
            RowFilter.SelectedIndex = (int)Filter.All;
        selectedTarget = target;
        selectedRow = target.Row;
        selectedColumn = target.Column;
        RefreshSheetList(item, selectTarget: true);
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
            foreach (var target in threeWayReview?.Get(item.Match)?.Conflicts.Keys ?? Enumerable.Empty<ChangeTarget>())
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
