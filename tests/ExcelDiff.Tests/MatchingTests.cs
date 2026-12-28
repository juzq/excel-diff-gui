using ExcelDiff.Core;
using Xunit;

namespace ExcelDiff.Tests;

public sealed class MatchingTests
{
    [Fact]
    public void MatchesInsertedRecordsAndReportsMovesSeparately()
    {
        var alignment = Compare(Grid("Tasks", [T("id"), T("award")], [N(1), N(25)], [N(2), N(40)], [N(3), N(60)]),
            Grid("Tasks", [T("id"), T("award")], [N(4), N(10)], [N(2), N(40)], [N(1), N(25)], [N(3), N(60)]));
        Assert.Equal(new[] { 1 }, alignment.Key!.Columns);
        var data = alignment.Rows.Where(row => !row.IsHeader).ToArray();
        var change = Assert.Single(data.Where(row => alignment.RowChanged(row, Side.Mine, Side.Theirs)));
        Assert.Equal(new BySide<int>(0, 0, 2), change.Positions);
        Assert.Single(alignment.Moved);
        var session = new MergeSession(Side.Mine, false);
        var result = session.Register(alignment);
        session.Take(alignment.Match, new(ChangeScope.Row, change.Id), Side.Theirs);
        session.Take(alignment.Match, new(ChangeScope.Order), Side.Theirs);
        Assert.Equal(new[] { "4", "2", "1", "3" }, Values(session.Get(alignment.Match)!, 1).Skip(1));
        Assert.Equal(alignment.Match, session.Undo());
        Assert.Equal(new[] { "4", "1", "2", "3" }, Values(session.Get(alignment.Match)!, 1).Skip(1));
        session.Undo();
        Assert.Equal(result.Rows, session.Get(alignment.Match)!.Rows);
    }

    [Fact]
    public void AlignsAnEnumInsertionAndBlankSeparatorWithoutChangingFollowingRows()
    {
        var mine = Grid("枚举", [T("幸存者状态")], [T("SurvivorStateEnum"), T("空闲"), T("SS_IDLE"), N(0)],
            [T("幸存者性别")], [T("SurvivorGenderEnum"), T("未定义"), T("SG_NONE"), N(0)],
            [CellValue.Blank, T("男"), T("SG_MALE"), N(1)]);
        var theirs = Grid("枚举", [T("幸存者状态")], [T("SurvivorStateEnum"), T("空闲"), T("SS_IDLE"), N(0)],
            [CellValue.Blank, T("冒险中"), T("SS_ADVENTURING"), N(9)], [],
            [T("幸存者性别")], [T("SurvivorGenderEnum"), T("未定义"), T("SG_NONE"), N(0)],
            [CellValue.Blank, T("男"), T("SG_MALE"), N(1)]);

        var alignment = Compare(mine, theirs);
        Assert.Null(alignment.Key);
        var change = Assert.Single(alignment.Rows.Where(row => alignment.RowChanged(row, Side.Mine, Side.Theirs)));
        Assert.Equal(new BySide<int>(0, 0, 3), change.Positions);
        Assert.Equal(new[] { (1, 1), (2, 2), (0, 3), (3, 5), (4, 6), (5, 7) },
            alignment.Rows.Select(row => (row.Positions.Mine, row.Positions.Theirs)));
        Assert.Empty(alignment.Moved);

        var reversed = Compare(theirs, mine);
        var removed = Assert.Single(reversed.Rows.Where(row => reversed.RowChanged(row, Side.Mine, Side.Theirs)));
        Assert.Equal(new BySide<int>(0, 3, 0), removed.Positions);

        var positional = Compare(mine, theirs, rules: new(1, 2, []));
        Assert.Equal(3, positional.Rows.Single(row => row.Positions.Mine == 3).Positions.Theirs);
    }

    [Fact]
    public void KeepsRepeatedRowsAndAnEditedRowAlignedAfterAnInsertion()
    {
        var mine = Grid("枚举", [T("项目")], [T("前一组"), N(0)], [T("重复项"), N(1)], [T("重复项"), N(1)],
            [T("下一组"), N(0)], [T("可修改项"), N(2)], [T("末行"), N(3)]);
        var theirs = Grid("枚举", [T("项目")], [T("前一组"), N(0)], [T("新增项"), N(9)],
            [T("重复项"), N(1)], [T("重复项"), N(1)], [T("下一组"), N(0)], [T("可修改项"), N(4)], [T("末行"), N(3)]);

        var alignment = Compare(mine, theirs);
        Assert.Equal(new[] { (0, 3), (6, 7) }, alignment.Rows.Where(row => alignment.RowChanged(row, Side.Mine, Side.Theirs))
            .Select(row => (row.Positions.Mine, row.Positions.Theirs)));
        Assert.Empty(alignment.Moved);
    }

    [Fact]
    public void CompositeKeysRemainTypedAndAmbiguousRowsDoNotAutoMerge()
    {
        var baseSheet = Grid("Tasks", [T("id"), T("level"), T("award")], [N(1), N(1), N(25)], [N(1), N(2), N(26)],
            [N(2), N(1), N(50)], [N(3), N(1), N(60)]);
        var mine = Grid("Tasks", [T("id"), T("level"), T("award")], [N(1), N(1), N(25)], [N(1), N(2), N(26)],
            [N(2), N(1), N(50)], [N(2), N(1), N(52)], [N(3), N(1), N(60)], [CellValue.Blank, N(1), N(10)]);
        var theirs = Grid("Tasks", [T("id"), T("level"), T("award")], [N(1), N(1), N(30)], [N(1), N(2), N(26)],
            [N(2), N(1), N(80)], [N(3), N(1), N(65)]);
        var alignment = Compare(mine, theirs, baseSheet, new(1, 2, [1, 2]));
        Assert.Equal(new[] { 4, 5 }, alignment.Key!.Duplicate.Mine);
        Assert.Equal(new[] { 7 }, alignment.Key.Empty.Mine);
        Assert.Equal(new[] { 4 }, alignment.Rows.Where(row => row.Issue == "重复主键" && row.Positions.Theirs > 0)
            .Select(row => row.Positions.Theirs));
        var result = new MergeSession(Side.Mine, true).Register(alignment);
        Assert.Empty(result.Conflicts);
        Assert.Equal(new[] { "award", "30", "26", "50", "52", "65", "10" }, Values(result, 3));

        var typed = Compare(Grid("Tasks", [T("id"), T("level"), T("award")], [N(1), N(1), N(25)], [T("1"), N(1), N(26)]),
            Grid("Tasks", [T("id"), T("level"), T("award")], [T("1"), N(1), N(40)], [N(1), N(1), N(25)]),
            rules: new(1, 2, [1, 2]));
        Assert.True(typed.Key!.Unique);
        var changed = Assert.Single(typed.Rows.Where(row => typed.RowChanged(row, Side.Mine, Side.Theirs)));
        Assert.Equal(3, changed.Positions.Mine);
        Assert.Equal(2, changed.Positions.Theirs);
    }

    [Fact]
    public void DistinguishesRepeatedFieldsAndCanPairRenamedFields()
    {
        var mine = Grid("task#任务", [T("编号"), T("小箱"), T("大箱"), T("奖励")],
            [T("id"), T("is_box"), T("is_box"), T("award")], [N(1), N(1), N(0), N(25)]);
        var theirs = Grid("task#任务配置", [T("编号"), T("大箱"), T("小箱"), T("奖励内容")],
            [T("id"), T("is_box"), T("is_box"), T("reward")], [N(1), N(0), N(1), N(30)]);
        var rules = new MatchRules(2, 3, [1], new() { [Side.Theirs] = new() { [4] = 4 } });
        var alignment = Compare(mine, theirs, rules: rules);
        Assert.Equal(new[] { 1, 3, 2, 4 }, alignment.Columns.Select(column => column.Positions.Theirs));
        var row = alignment.Rows.Single(row => !row.IsHeader);
        var changed = Assert.Single(alignment.Columns.Where(column =>
            alignment.Value(Side.Mine, row, column) != alignment.Value(Side.Theirs, row, column)));
        Assert.Equal(4, changed.Id);
        Assert.Equal(2, SheetMatch.Match(new([], [Source(mine)], [Source(theirs)])).Count);
    }

    [Fact]
    public void AutomaticallyMergesIndependentFieldsAndResolvesCellAndRowConflicts()
    {
        var header = new[] { T("id"), T("name"), T("award") };
        var original = Grid("Tasks", header, [N(1), T("旧标题"), N(25)], [N(2), T("任务二"), N(25)], [N(3), T("任务三"), N(25)]);
        var mine = Grid("Tasks", header, [N(1), T("新标题"), N(25)], [N(2), T("任务二"), N(30)]);
        var theirs = Grid("Tasks", header, [N(1), T("旧标题"), N(45)], [N(2), T("任务二"), N(40)], [N(3), T("任务三"), N(65)]);
        var alignment = Compare(mine, theirs, original);
        var session = new MergeSession(Side.Mine, true);
        var result = session.Register(alignment);
        Assert.Equal(2, result.Conflicts.Count);
        var first = alignment.Rows.Single(row => row.Positions.Mine == 2);
        Assert.Equal(T("新标题"), result.Cell(first.Id, 2).Value);
        Assert.Equal(N(45), result.Cell(first.Id, 3).Value);
        var value = result.Conflicts.Keys.Single(target => target.Scope == ChangeScope.Cell);
        var deleted = result.Conflicts.Keys.Single(target => target.Scope == ChangeScope.Row);
        session.Edit(alignment.Match, value.Row, value.Column, N(35));
        session.Take(alignment.Match, deleted, Side.Theirs);
        Assert.Empty(session.Get(alignment.Match)!.Conflicts);
        Assert.Equal(new[] { "award", "45", "35", "65" }, Values(session.Get(alignment.Match)!, 3));
        session.Undo();
        Assert.Single(session.Get(alignment.Match)!.Conflicts);
        session.Undo();
        Assert.Equal(2, session.Get(alignment.Match)!.Conflicts.Count);
    }

    [Fact]
    public void ReplaysLocatedSelectionsAndRetainsTheSessionIfRulesSplitARecord()
    {
        var mine = Grid("Tasks", [T("id"), T("award")], [N(1), N(25)], [N(2), N(45)]);
        var theirs = Grid("Tasks", [T("id"), T("award")], [N(2), N(45)], [N(1), N(30)]);
        var alignment = Compare(mine, theirs);
        var row = alignment.Rows.Single(item => item.Positions.Mine == 2);
        var session = new MergeSession(Side.Mine, false);
        session.Register(alignment);
        session.Take(alignment.Match, new(ChangeScope.Cell, row.Id, 2), Side.Theirs);

        session.Reconfigure(new(alignment.Match, new(1, 2, [1])));
        Assert.Equal(N(30), session.Get(alignment.Match)!.Cell(row.Id, 2).Value);
        var change = Assert.Throws<InvalidOperationException>(() => session.Reconfigure(new(alignment.Match, new(1, 2, []))));
        Assert.Contains("待确认", change.Message);
        Assert.Equal(N(30), session.Get(alignment.Match)!.Cell(row.Id, 2).Value);
        session.Undo();
        Assert.Equal(N(25), session.Get(alignment.Match)!.Cell(row.Id, 2).Value);
    }

    [Fact]
    public void ConflictsWhenBothVersionsAddTheSameKeyAndOnlyOneHasAValue()
    {
        var original = Grid("Tasks", [T("id"), T("award")], [N(1), N(25)]);
        var mine = Grid("Tasks", [T("id"), T("award")], [N(1), N(25)], [N(2), N(30)]);
        var theirs = Grid("Tasks", [T("id"), T("award")], [N(1), N(25)], [N(2), CellValue.Blank]);
        var alignment = Compare(mine, theirs, original);
        var result = new MergeSession(Side.Mine, true).Register(alignment);
        var conflict = Assert.Single(result.Conflicts.Values);
        Assert.Equal(2, conflict.Target.Column);
        Assert.Contains("同键", conflict.Reason);
    }

    private static IEnumerable<string> Values(ResultSheet sheet, int column) =>
        sheet.Rows.Select(row => sheet.Cell(row, column).Value.Data);
    internal static CellValue T(string text) => new(CellKind.Text, text);
    internal static CellValue N(int value) => CellValue.Number(value.ToString(System.Globalization.CultureInfo.InvariantCulture));
    internal static CellValue F(string formula) => new(CellKind.Formula, formula);
    internal static SheetSource Source(SheetData data) => new(data.Name, _ => data);
    private static SheetAlignment Compare(SheetData mine, SheetData theirs, SheetData? original = null, MatchRules? rules = null) =>
        new(new(new(original is null ? null : Source(original), Source(mine), Source(theirs))), rules);

    internal static SheetData Grid(string name, params CellValue[][] rows) => new(name,
        rows.SelectMany((row, rowIndex) => row.Select((value, colIndex) => (Value: value, Position: new Address(rowIndex + 1, colIndex + 1))))
            .Where(item => item.Value.Kind != CellKind.Blank).ToDictionary(item => item.Position, item => item.Value));
}
