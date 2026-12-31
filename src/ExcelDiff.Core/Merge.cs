namespace ExcelDiff.Core;

public enum ChangeScope { Sheet, Name, Row, Column, Cell, Order }
public readonly record struct ChangeTarget(ChangeScope Scope, int Row = 0, int Column = 0);
public sealed record MergeConflict(ChangeTarget Target, string Reason);
public readonly record struct CellChoice(CellValue Value, Side? Source);
public sealed record ResultSheet(SheetAlignment Alignment, Side LayoutSide, string Name, bool Present,
    List<int> Rows, List<int> Columns, Dictionary<(int Row, int Column), CellChoice> Overrides,
    Dictionary<ChangeTarget, MergeConflict> Conflicts)
{
    public SheetData? Layout => Alignment.Data[LayoutSide];

    public CellChoice Cell(int row, int column) => Overrides.TryGetValue((row, column), out var choice) ? choice :
        new(Alignment.Value(LayoutSide, Alignment.RowsById[row], Alignment.ColumnsById[column]), LayoutSide);

    public int ResultRow(int id) => Rows.IndexOf(id) + 1;
    public int ResultColumn(int id) => Columns.IndexOf(id) + 1;

    public ResultSheet Copy() => this with
    {
        Rows = [.. Rows], Columns = [.. Columns], Overrides = new(Overrides), Conflicts = new(Conflicts)
    };
}

public sealed class MergeSession(Side bottom, bool threeWay)
{
    private readonly Dictionary<SheetMatch, ResultSheet> results = [];
    private readonly Stack<AppliedAction> history = [];
    public Side Bottom { get; } = bottom;
    public bool CanUndo => history.Count > 0;
    public bool HasActions => history.Count > 0;
    public IEnumerable<ResultSheet> Results => results.Values;

    public ResultSheet Register(SheetAlignment alignment)
    {
        if (results.TryGetValue(alignment.Match, out var existing)) return existing;
        return results[alignment.Match] = NewResult(alignment);
    }

    public ResultSheet? Get(SheetMatch match) => results.GetValueOrDefault(match);

    public void Reconfigure(SheetAlignment alignment)
    {
        var result = NewResult(alignment);
        var rebuilt = new List<AppliedAction>();
        foreach (var action in history.Reverse())
        {
            if (action.Match != alignment.Match) { rebuilt.Add(action); continue; }
            var targets = action.Targets.Select(target => Remap(action.Previous.Alignment, target, alignment)).ToArray();
            try
            {
                var next = action.Source is { } side ? ApplySelection(result, targets, side) :
                    EditValue(result, targets[0], action.Value!.Value);
                rebuilt.Add(action with { Previous = result, Targets = targets });
                result = next;
            }
            catch (InvalidOperationException error)
            {
                throw new InvalidOperationException($"已选操作待确认。{Describe(action.Previous.Alignment, action.Targets[0])}。{error.Message}", error);
            }
        }

        history.Clear();
        foreach (var action in rebuilt) history.Push(action);
        results[alignment.Match] = result;
    }

    public void Forget(IEnumerable<SheetMatch> matches)
    {
        var removed = matches.ToHashSet();
        if (history.Any(action => removed.Contains(action.Match)))
            throw new InvalidOperationException("已选操作待确认。此工作表配对会改变操作范围，请撤销相关操作后重新配对。");
        foreach (var match in removed) results.Remove(match);
    }

    public SheetMatch? Undo()
    {
        if (!history.TryPop(out var action)) return null;
        results[action.Match] = action.Previous;
        return action.Match;
    }

    public void Take(SheetMatch match, ChangeTarget target, Side side) => TakeMany(match, [target], side);

    public void TakeMany(SheetMatch match, IReadOnlyList<ChangeTarget> targets, Side side)
    {
        if (targets.Count == 0) return;
        var result = results[match];
        var selection = targets.ToArray();
        Commit(result, ApplySelection(result, selection, side), selection, side, null);
    }

    private static ResultSheet ApplySelection(ResultSheet result, IReadOnlyList<ChangeTarget> targets, Side side)
    {
        var next = result.Copy();
        foreach (var target in targets)
        {
            if (target.Scope == ChangeScope.Cell && target.Row != 0 &&
                result.Alignment.RowsById[target.Row].Issue is not null)
                throw new InvalidOperationException("此行无法唯一匹配。请选择整行明确采纳或修改主键规则。");
            next = Apply(next, target, side);
        }
        return next;
    }

    public void Edit(SheetMatch match, int row, int column, CellValue value)
    {
        var result = results[match];
        var target = new ChangeTarget(ChangeScope.Cell, row, column);
        Commit(result, EditValue(result, target, value), [target], null, value);
    }

    private static ResultSheet EditValue(ResultSheet result, ChangeTarget target, CellValue value)
    {
        if (!result.Present || !result.Rows.Contains(target.Row) || !result.Columns.Contains(target.Column))
            throw new InvalidOperationException("请先将行和列加入结果。");
        var next = result.Copy();
        next.Overrides[(target.Row, target.Column)] = new(value, null);
        next.Conflicts.Remove(target);
        return next;
    }

    private void Commit(ResultSheet previous, ResultSheet next, ChangeTarget[] targets, Side? source, CellValue? value)
    {
        history.Push(new(previous.Alignment.Match, previous, targets, source, value));
        results[previous.Alignment.Match] = next;
    }

    private ResultSheet NewResult(SheetAlignment alignment)
    {
        var result = Create(alignment, Bottom);
        return threeWay ? MergeThree(result) : result;
    }

    private sealed record AppliedAction(SheetMatch Match, ResultSheet Previous, ChangeTarget[] Targets, Side? Source, CellValue? Value);

    private static ChangeTarget Remap(SheetAlignment previous, ChangeTarget target, SheetAlignment alignment)
    {
        bool Overlaps(BySide<int> original, BySide<int> candidate) =>
            original.Base > 0 && original.Base == candidate.Base ||
            original.Mine > 0 && original.Mine == candidate.Mine ||
            original.Theirs > 0 && original.Theirs == candidate.Theirs;
        int OneOrPending(IEnumerable<int> candidates)
        {
            var matches = candidates.Take(2).ToArray();
            if (matches.Length != 1)
                throw new InvalidOperationException($"已选操作待确认。{Describe(previous, target)} 无法唯一定位，请撤销该操作后重试。");
            return matches[0];
        }
        if (target.Row > 0)
            target = target with { Row = OneOrPending(alignment.Rows.Where(row =>
                Overlaps(previous.RowsById[target.Row].Positions, row.Positions) &&
                (target.Scope != ChangeScope.Cell || row.Issue is null)).Select(row => row.Id)) };
        if (target.Column > 0)
            target = target with { Column = OneOrPending(alignment.Columns.Where(column =>
                Overlaps(previous.ColumnsById[target.Column].Positions, column.Positions)).Select(column => column.Id)) };
        return target;
    }

    private static string Describe(SheetAlignment sheet, ChangeTarget target)
    {
        var position = "";
        if (target.Row > 0)
        {
            var row = sheet.RowsById[target.Row].Positions;
            position += $"，原位置行号 {row.Base}/{row.Mine}/{row.Theirs}";
        }
        if (target.Column > 0)
        {
            var column = sheet.ColumnsById[target.Column].Positions;
            position += $"，原位置列号 {Address.Letters(column.Base)}/{Address.Letters(column.Mine)}/{Address.Letters(column.Theirs)}";
        }
        return $"工作表「{sheet.Match.Label}」{position}";
    }

    private static ResultSheet Create(SheetAlignment alignment, Side side) => new(alignment, side,
        alignment.Data[side]?.Name ?? alignment.Match.Name, alignment.Data[side] is not null,
        alignment.Rows.Where(row => row.Positions[side] > 0).OrderBy(row => row.Positions[side]).Select(row => row.Id).ToList(),
        alignment.Columns.Where(col => col.Positions[side] > 0).OrderBy(col => col.Positions[side]).Select(col => col.Id).ToList(),
        [], []);

    private static ResultSheet Apply(ResultSheet result, ChangeTarget target, Side side)
    {
        var alignment = result.Alignment;
        var exists = alignment.Data[side] is not null;
        var row = target.Row == 0 ? null : alignment.RowsById[target.Row];
        var col = target.Column == 0 ? null : alignment.ColumnsById[target.Column];
        result.Conflicts.Remove(target);
        switch (target.Scope)
        {
            case ChangeScope.Sheet:
                return Create(alignment, side);
            case ChangeScope.Name:
                if (exists) result = result with { Name = alignment.Data[side]!.Name };
                break;
            case ChangeScope.Row:
                var copyRow = row!.Positions[side] > 0 && result.Present;
                if (copyRow)
                {
                    Ensure(result.Rows, row.Id, id => alignment.RowsById[id].Positions[side]);
                    foreach (var id in result.Columns.Where(id => alignment.ColumnsById[id].Positions[side] > 0))
                        result.Overrides[(row.Id, id)] = new(alignment.Value(side, row, alignment.ColumnsById[id]), side);
                }
                else result.Rows.Remove(row.Id);
                ClearAssociated(result, target, removing: !copyRow);
                break;
            case ChangeScope.Column:
                var copyColumn = col!.Positions[side] > 0 && result.Present;
                if (copyColumn)
                {
                    Ensure(result.Columns, col.Id, id => alignment.ColumnsById[id].Positions[side]);
                    foreach (var id in result.Rows.Where(id => alignment.RowsById[id].Positions[side] > 0))
                        result.Overrides[(id, col.Id)] = new(alignment.Value(side, alignment.RowsById[id], col), side);
                }
                else result.Columns.Remove(col.Id);
                ClearAssociated(result, target, removing: !copyColumn);
                break;
            case ChangeScope.Cell:
                if (!result.Present || !result.Rows.Contains(row!.Id) || !result.Columns.Contains(col!.Id))
                    throw new InvalidOperationException("请先采纳对应的工作表、行和列。");
                if (row.Positions[side] == 0 || col.Positions[side] == 0)
                    throw new InvalidOperationException("所选版本缺少此行或列。请使用对应的结构操作。");
                result.Overrides[(row.Id, col.Id)] = new(alignment.Value(side, row, col), side);
                break;
            case ChangeScope.Order:
                var ordered = result.Rows.Where(id => alignment.RowsById[id] is { IsHeader: false, Issue: null } item &&
                    item.Positions[side] > 0).OrderBy(id => alignment.RowsById[id].Positions[side]).ToArray();
                var common = ordered.ToHashSet();
                for (int index = 0, next = 0; index < result.Rows.Count; index++)
                    if (common.Contains(result.Rows[index])) result.Rows[index] = ordered[next++];
                break;
        }
        return result;
    }

    private static void ClearAssociated(ResultSheet result, ChangeTarget scope, bool removing)
    {
        foreach (var item in result.Conflicts.Keys.Where(target => target.Scope == ChangeScope.Cell &&
            (scope.Row != 0 && scope.Row == target.Row || scope.Column != 0 && scope.Column == target.Column)).ToArray())
            result.Conflicts.Remove(item);
        if (!removing) return;
        foreach (var item in result.Overrides.Keys.Where(address =>
            scope.Row != 0 && scope.Row == address.Row || scope.Column != 0 && scope.Column == address.Column).ToArray())
            result.Overrides.Remove(item);
    }

    private static void Ensure(List<int> sequence, int id, Func<int, int> sourcePosition)
    {
        if (sequence.Contains(id)) return;
        var position = sourcePosition(id);
        var previous = sequence.Where(item => sourcePosition(item) is > 0 && sourcePosition(item) < position)
            .MaxBy(sourcePosition);
        if (previous != 0) { sequence.Insert(sequence.IndexOf(previous) + 1, id); return; }
        var following = sequence.FindIndex(item => sourcePosition(item) > position);
        sequence.Insert(following < 0 ? sequence.Count : following, id);
    }

    private static ResultSheet MergeThree(ResultSheet result)
    {
        var sheet = result.Alignment;
        var data = sheet.Data;
        void Conflict(ChangeTarget target, string reason) => result.Conflicts[target] = new(target, reason);
        var whole = new ChangeTarget(ChangeScope.Sheet);
        if (data.Base is null)
        {
            if (data.Mine is null) return Create(sheet, Side.Theirs);
            if (data.Theirs is not null && (sheet.ContentChanged(Side.Mine, Side.Theirs) || sheet.Moved.Count != 0))
                Conflict(whole, "双方新增了内容不同的同名工作表");
            return result;
        }

        if (data.Mine is null || data.Theirs is null)
        {
            if (data.Mine is null && data.Theirs is null) return result;
            var remaining = data.Mine is null ? Side.Theirs : Side.Mine;
            if (!sheet.ContentChanged(Side.Base, remaining) && sheet.MovedRows(Side.Base, remaining).Count == 0)
                return result with { Present = false, Rows = [], Columns = [] };
            if (!result.Present) result = Create(sheet, remaining);
            Conflict(whole, "一方删除工作表，另一方修改了工作表");
            return result;
        }

        if (data.Mine.Name == data.Base.Name && data.Theirs.Name != data.Base.Name)
            result = result with { Name = data.Theirs.Name };
        else if (data.Mine.Name != data.Base.Name && data.Theirs.Name != data.Base.Name && data.Mine.Name != data.Theirs.Name)
            Conflict(new(ChangeScope.Name), "双方将工作表改为不同名称");

        foreach (var col in sheet.Columns)
        {
            var (original, mine, theirs) = col.Positions;
            var target = new ChangeTarget(ChangeScope.Column, Column: col.Id);
            if (mine == 0 && theirs > 0 && original == 0)
                result = Apply(result, target, Side.Theirs);
            if (original == 0 || (mine == 0) == (theirs == 0)) continue;
            var remaining = mine == 0 ? Side.Theirs : Side.Mine;
            if (sheet.ColumnChanged(col, Side.Base, remaining))
            {
                if (mine == 0) result = Apply(result, target, Side.Theirs);
                Conflict(target, "一方删除字段，另一方修改了该字段");
            }
            else if (theirs == 0) result = Apply(result, target, Side.Theirs);
        }

        foreach (var row in sheet.Rows)
        {
            if (row.Issue is not null) continue;
            var (original, mine, theirs) = row.Positions;
            var target = new ChangeTarget(ChangeScope.Row, row.Id);
            if (original == 0 && mine == 0 && theirs != 0)
                result = Apply(result, target, Side.Theirs);
            if (original == 0 || (mine == 0) == (theirs == 0)) continue;
            var remaining = mine == 0 ? Side.Theirs : Side.Mine;
            if (sheet.RowChanged(row, Side.Base, remaining))
            {
                if (mine == 0) result = Apply(result, target, Side.Theirs);
                Conflict(target, "一方删除记录，另一方修改了该记录");
            }
            else if (theirs == 0) result = Apply(result, target, Side.Theirs);
        }

        var existingRows = result.Rows.ToHashSet();
        var existingCols = result.Columns.ToHashSet();
        foreach (var row in sheet.Rows.Where(row => existingRows.Contains(row.Id) && row.Issue is null &&
            row.Positions.Mine > 0 && row.Positions.Theirs > 0))
            foreach (var col in sheet.Columns.Where(col => existingCols.Contains(col.Id) &&
                col.Positions.Mine > 0 && col.Positions.Theirs > 0))
            {
                var mine = sheet.Value(Side.Mine, row, col);
                var theirs = sheet.Value(Side.Theirs, row, col);
                var original = sheet.Value(Side.Base, row, col);
                if (mine == theirs) continue;
                var newRecord = row.Positions.Base == 0 && !row.IsHeader;
                if (!newRecord && theirs == original) continue;
                if (!newRecord && mine == original)
                    result.Overrides[(row.Id, col.Id)] = new(theirs, Side.Theirs);
                else
                    Conflict(new(ChangeScope.Cell, row.Id, col.Id), newRecord
                        ? "双方新增了同键记录，字段内容不同" : "双方修改了同一单元格");
            }

        var common = sheet.Rows.Where(row => !row.IsHeader && row.Issue is null &&
            row.Positions.Base > 0 && row.Positions.Mine > 0 && row.Positions.Theirs > 0).ToArray();
        int[] Sequence(Side side) => common.OrderBy(row => row.Positions[side]).Select(row => row.Id).ToArray();
        var originalOrder = Sequence(Side.Base);
        var mineOrder = Sequence(Side.Mine);
        var theirOrder = Sequence(Side.Theirs);
        if (!originalOrder.SequenceEqual(mineOrder) && !originalOrder.SequenceEqual(theirOrder) &&
            !mineOrder.SequenceEqual(theirOrder)) Conflict(new(ChangeScope.Order), "双方采用了不同的记录顺序");
        return result;
    }
}
