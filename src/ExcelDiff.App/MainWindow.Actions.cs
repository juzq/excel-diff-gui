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
            var comparison = await Task.Run(() => CreateComparison(files, newMatch, token), token);
            threeWayReview?.Forget(touched.Select(item => item.Match));
            var next = new SheetItem(newMatch);
            next.SetComparison(comparison, threeWayReview?.Register(comparison.Alignment));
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

    private void OnMergeMenu(object sender, MouseButtonEventArgs e)
    {
        if (work is not null || sender is not DataGrid grid || current is not { Alignment: { } alignment } item ||
            e.OriginalSource is not DependencyObject clicked || MergeTarget(alignment, clicked) is not { } target) return;
        var source = grid == MineGrid ? Side.Mine : Side.Theirs;
        var menu = new ContextMenu { PlacementTarget = grid, Placement = PlacementMode.MousePoint };
        menu.Items.Add(CreateMergeItem(item, target, source));
        e.Handled = true;
        menu.IsOpen = true;
    }

    private static ChangeTarget? MergeTarget(SheetAlignment sheet, DependencyObject clicked)
    {
        for (DependencyObject? element = clicked; element is not null; element = element switch
        {
            Visual or Visual3D => VisualTreeHelper.GetParent(element),
            FrameworkContentElement content => content.Parent,
            ContentElement content => ContentOperations.GetParent(content),
            _ => null
        })
        {
            if (element is DataGridColumnHeader { Column: { } header })
                return header.DisplayIndex == 0 ? new(ChangeScope.Sheet) :
                    new(ChangeScope.Column, Column: sheet.Columns[header.DisplayIndex - 1].Id);
            if (element is DataGridCell { DataContext: GridRow row, Column: { } cell })
                return cell.DisplayIndex == 0 ? new(ChangeScope.Row, row.Row.Id) :
                    new(ChangeScope.Cell, row.Row.Id, sheet.Columns[cell.DisplayIndex - 1].Id);
            if (element is DataGrid) break;
        }
        return null;
    }

    private MenuItem CreateMergeItem(SheetItem item, ChangeTarget target, Side source)
    {
        var sheet = item.Alignment!;
        var destination = source == Side.Mine ? Side.Theirs : Side.Mine;
        var targetName = destination == Side.Mine ? "左侧" : "右侧";
        var sourceSheet = sheet.Data[source];
        var targetSheet = sheet.Data[destination];
        var row = sheet.RowsById.GetValueOrDefault(target.Row);
        var column = sheet.ColumnsById.GetValueOrDefault(target.Column);
        var action = target.Scope switch
        {
            ChangeScope.Row => "合并该行",
            ChangeScope.Column => "合并该列",
            ChangeScope.Sheet => "合并整张工作表",
            _ => "合并单元格"
        };
        bool Exists(Side side) => target.Scope switch
        {
            ChangeScope.Row => row!.Positions[side] > 0,
            ChangeScope.Column => column!.Positions[side] > 0,
            ChangeScope.Sheet => sheet.Data[side] is not null,
            _ => true
        };
        var deletes = !Exists(source) && Exists(destination);
        var suffix = deletes ? target.Scope switch
        {
            ChangeScope.Row => "（删除该行）",
            ChangeScope.Column => "（删除该列）",
            _ => "（删除工作表）"
        } : "";
        var output = Destination(destination);
        string? blocked = null;
        if (SamePath(files[source]!.Path, output.Path) ||
            files.Base is { } original && SamePath(original.Path, output.Path))
            blocked = "输入和目标指向同一文件，无法执行此合并。";
        else if (target.Scope != ChangeScope.Sheet && (sourceSheet is null || targetSheet is null))
            blocked = "请先合并整张工作表。";
        else if (target.Scope == ChangeScope.Cell)
        {
            if (row!.Issue is not null)
                blocked = "此行无法唯一匹配，请先调整主键或合并整行。";
            else if (row.Positions[source] == 0 || row.Positions[destination] == 0 ||
                column!.Positions[source] == 0 || column.Positions[destination] == 0)
                blocked = "请先合并对应的行或列。";
            else if (sheet.Value(source, row, column) == sheet.Value(destination, row, column))
                blocked = "两侧单元格的内容相同。";
        }
        else if (!Exists(source) && !Exists(destination))
            blocked = "两侧都没有要合并的内容。";

        var option = new MenuItem
        {
            Header = $"{action}到{targetName}{suffix}",
            IsEnabled = blocked is null,
            ToolTip = blocked ?? $"自动写回 {output.Path}"
        };
        ToolTipService.SetShowOnDisabled(option, true);
        option.Click += async (_, _) => await MergeInto(item, target, source, destination);
        return option;
    }

    private SaveTarget Destination(Side side)
    {
        var input = files[side]!;
        if (side == Side.Mine && svnTarget is { } output && !SamePath(output.Path, input.Path)) return output;
        return new(input.Path, input.Version);
    }

    private static bool SamePath(string left, string right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase);

    private async Task MergeInto(SheetItem item, ChangeTarget target, Side source, Side destination)
    {
        if (work is not null || !sheets.Contains(item)) return;
        await Busy("正在合并并保存…", async token =>
        {
            if (sheets.Any(sheet => sheet.Alignment is null)) await LoadAll(token);
            var output = Destination(destination);
            var operation = new MergeSession(destination, false);
            foreach (var sheet in sheets) operation.Register(sheet.Alignment!);
            operation.Take(item.Match, target, source);
            if (await Task.Run(() => history.Apply(files, operation, output, token), token))
                await RefreshAfterWrite(destination, item.Match.Name, $"已保存 {output.Path}");
        });
    }

    private async void OnUndo(object sender, RoutedEventArgs e) => await ApplyHistory(backwards: true);
    private async void OnRedo(object sender, RoutedEventArgs e) => await ApplyHistory(backwards: false);

    private async Task ApplyHistory(bool backwards)
    {
        if (work is not null || !(backwards ? history.CanUndo : history.CanRedo)) return;
        var selected = current?.Match.Name;
        var label = backwards ? "撤销" : "恢复";
        await Busy($"正在{label}并写回文件…", async token =>
        {
            var side = await Task.Run(() => backwards ? history.Undo(token) : history.Redo(token), token);
            if (side is { } changed)
                await RefreshAfterWrite(changed, selected, $"已{label}并写回文件");
        });
    }

    private async Task RefreshAfterWrite(Side changed, string? preferredSheet, string status)
    {
        var path = changed == Side.Mine ? mineInputPath! : files.Theirs!.Path;
        if (changed == Side.Mine && svnTarget is { } output && history.HasApplied(output.Path)) path = output.Path;
        var horizontal = MineGrid.Viewer?.HorizontalOffset ?? 0;
        var vertical = MineGrid.Viewer?.VerticalOffset ?? 0;
        // A completed disk write must be reflected in the window even if cancellation arrives during refresh.
        files = files.With(changed, await Task.Run(() => new WorkbookFile(path)));
        await ReloadComparison(preferredSheet, CancellationToken.None);
        if (current?.Match.Name == preferredSheet)
        {
            await Dispatcher.InvokeAsync(() =>
            {
                MineGrid.Viewer?.ScrollToHorizontalOffset(horizontal);
                MineGrid.Viewer?.ScrollToVerticalOffset(vertical);
            }, System.Windows.Threading.DispatcherPriority.Loaded);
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
        selectedRow = target.Row == 0 && target.Column > 0 ? item.Alignment!.Rows.FirstOrDefault()?.Id ?? 0 : target.Row;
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
