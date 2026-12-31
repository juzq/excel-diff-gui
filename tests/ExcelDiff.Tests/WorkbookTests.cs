using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ExcelDiff.Core;
using ExcelDiff.OpenXml;
using SheetData = ExcelDiff.Core.SheetData;
using CellValue = ExcelDiff.Core.CellValue;
using FileVersion = ExcelDiff.OpenXml.FileVersion;
using Xunit;
using static ExcelDiff.Tests.MatchingTests;

namespace ExcelDiff.Tests;

public sealed class WorkbookTests
{
    [Fact]
    public void SavesInsertedRowsAndColumnsAndRewritesCrossSheetReferences()
    {
        using var temp = new WorkArea("结构引用");
        var oldTasks = Grid("任务清单", [T("id"), T("award")], [N(1), N(25)], [N(2), N(40)]);
        var changedTasks = Grid("任务清单", [T("id"), T("name"), T("award")],
            [N(3), T("新增"), N(60)], [N(1), T("原记录"), N(25)], [N(2), T("其他"), N(40)]);
        var summary = Grid("汇总", [F("SUM('任务清单'!$B$2,'任务清单'!B$3,'任务清单'!$A2)+LEN(\"B2\")")]);
        var before = Create(temp.File("底稿.xlsx"), [oldTasks, summary], merge: "A5:B5", definedName: true);
        var after = Create(temp.File("对方 # 修改.xlsx-r22"), [changedTasks, summary]);
        var plan = Session(null, before, after);
        var item = plan.Merge.Results.Single(result => result.Name == "任务清单").Alignment;
        var newColumn = item.Columns.Single(col => col.Positions.Mine == 0);
        var newRow = item.Rows.Single(row => row.Positions.Mine == 0);
        plan.Merge.Take(item.Match, new(ChangeScope.Column, Column: newColumn.Id), Side.Theirs);
        plan.Merge.Take(item.Match, new(ChangeScope.Row, newRow.Id), Side.Theirs);
        var output = temp.File("结构结果.xlsx");
        WorkbookSave.Save(plan.Files, plan.Merge, SaveTarget.Capture(output));

        var result = new WorkbookFile(output);
        Assert.Equal(N(3), result.Sheets[0].Load().Get(2, 1));
        Assert.Equal(T("原记录"), result.Sheets[0].Load().Get(3, 2));
        Assert.Equal(N(25), result.Sheets[0].Load().Get(3, 3));
        Assert.Equal(F("SUM('任务清单'!$C$3,'任务清单'!C$4,'任务清单'!$A3)+LEN(\"B2\")"),
            result.Sheets[1].Load().Get(1, 1));
        using var package = SpreadsheetDocument.Open(output, false);
        Assert.Equal("A6:C6", package.WorkbookPart!.WorksheetParts.First().Worksheet.Descendants<MergeCell>().Single().Reference!.Value);
        Assert.Equal("'任务清单'!$C$3", package.WorkbookPart.Workbook.DefinedNames!.GetFirstChild<DefinedName>()!.Text);
        Validate(package);
    }

    [Fact]
    public void ImportsStyledWorksheetWithFormulasMergesAndText()
    {
        using var temp = new WorkArea("整表迁移");
        var other = Grid("共同", [N(10)]);
        var imported = Grid("跨簿表", [T("合并标题"), CellValue.Blank, F("SUM('共同'!A1,5)")],
            [T("25"), N(25)]);
        var mine = Create(temp.File("底稿.xlsx"), [other], fill: "FFFFCC00");
        var theirs = Create(temp.File("带样式源.xlsx"), [other, imported], styledSheet: 1, fill: "FF39B87F",
            merge: "A1:B1", useSharedString: true);
        var plan = Session(null, mine, theirs);
        var sheet = plan.Merge.Results.Single(result => result.Name == imported.Name).Alignment;
        plan.Merge.Take(sheet.Match, new(ChangeScope.Sheet), Side.Theirs);
        var output = temp.File("导入结果.xlsx");
        WorkbookSave.Save(plan.Files, plan.Merge, SaveTarget.Capture(output));
        var read = new WorkbookFile(output).Sheets.Single(item => item.Name == imported.Name).Load();
        Assert.Equal(T("合并标题"), read.Get(1, 1));
        Assert.Equal(F("SUM('共同'!A1,5)"), read.Get(1, 3));
        Assert.Equal(T("25"), read.Get(2, 1));

        using var package = SpreadsheetDocument.Open(output, false);
        var styled = package.WorkbookPart!.WorksheetParts.Single(part => part.Worksheet.Descendants<MergeCell>().Any());
        Assert.Equal("A1:B1", styled.Worksheet.Descendants<MergeCell>().Single().Reference!.Value);
        var index = (int)styled.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference!.Value == "B2").StyleIndex!.Value;
        var style = package.WorkbookPart.WorkbookStylesPart!.Stylesheet;
        var xf = style.CellFormats!.Elements<CellFormat>().ElementAt(index);
        Assert.Equal("FF39B87F", style.Fills!.Elements<Fill>().ElementAt((int)xf.FillId!.Value)
            .PatternFill!.ForegroundColor!.Rgb!.Value);
        Assert.Equal("0.000", style.NumberingFormats!.Elements<NumberingFormat>()
            .Single(format => format.NumberFormatId!.Value == xf.NumberFormatId!.Value).FormatCode!.Value);
        Validate(package);
    }

    [Fact]
    public void ConsumesSharedFormulasAndPreservesNumericAndTextTypes()
    {
        using var temp = new WorkArea("公式与类型");
        var original = Grid("表", [T("id"), T("award"), T("sum")], [N(1), N(25), F("B2+1")], [N(2), N(20), F("B3+1")]);
        var alternate = Grid("表", [T("id"), T("award"), T("sum")], [N(1), T("25"), F("B2+1")],
            [N(2), N(20), F("1+B3")]);
        var mine = Create(temp.File("共享公式.xlsx"), [original]);
        using (var package = SpreadsheetDocument.Open(mine, true))
        {
            var cells = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
            cells["C2"].CellFormula = new("B2+1") { FormulaType = CellFormulaValues.Shared, SharedIndex = 0, Reference = "C2:C3" };
            cells["C2"].CellValue = new("26");
            cells["C3"].CellFormula = new() { FormulaType = CellFormulaValues.Shared, SharedIndex = 0 };
            cells["C3"].CellValue = new("21");
        }
        var theirs = Create(temp.File("独立公式.xlsx"), [alternate]);
        var plan = Session(null, mine, theirs);
        var alignment = plan.Merge.Results.Single().Alignment;
        Assert.Equal(F("B3+1"), new WorkbookFile(mine).Sheets[0].Load().Get(3, 3));
        var first = alignment.Rows.Single(row => row.Positions.Mine == 2);
        var second = alignment.Rows.Single(row => row.Positions.Mine == 3);
        Assert.Equal(N(25), alignment.Value(Side.Mine, first, alignment.Columns[1]));
        Assert.Equal(T("25"), alignment.Value(Side.Theirs, first, alignment.Columns[1]));
        plan.Merge.Take(alignment.Match, new(ChangeScope.Cell, first.Id, 2), Side.Theirs);
        plan.Merge.Take(alignment.Match, new(ChangeScope.Cell, second.Id, 3), Side.Theirs);
        var output = temp.File("公式类型结果.xlsx");
        WorkbookSave.Save(plan.Files, plan.Merge, SaveTarget.Capture(output));
        var read = new WorkbookFile(output).Sheets[0].Load();
        Assert.Equal(T("25"), read.Get(2, 2));
        Assert.Equal(F("B2+1"), read.Get(2, 3));
        Assert.Equal(F("1+B3"), read.Get(3, 3));
        using var packageOutput = SpreadsheetDocument.Open(output, false);
        Assert.All(packageOutput.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<CellFormula>(),
            formula => Assert.Null(formula.FormulaType));
        Validate(packageOutput);
    }

    [Fact]
    public void KeepsTheDestinationOnConflictLockCancellationAndOutsideChange()
    {
        using var temp = new WorkArea("三方和保存失败");
        var headers = new[] { T("id"), T("name"), T("award") };
        var original = Create(temp.File("任务 # 原版.xlsx"), [Grid("任务", headers, [N(1), T("原名称"), N(25)], [N(2), T("原二"), N(50)])]);
        var mine = Create(temp.File("任务 # 我的.xlsx"), [Grid("任务", headers, [N(1), T("新名称"), N(30)])]);
        var theirs = Create(temp.File("任务 # 对方.xlsx"), [Grid("任务", headers, [N(1), T("原名称"), N(40)], [N(2), T("对方改二"), N(60)])]);
        var output = temp.File("任务 # SVN写回.xlsx");
        File.Copy(mine, output, overwrite: true);
        var initial = FileVersion.Read(output);
        var plan = Session(original, mine, theirs);

        Assert.Throws<InvalidOperationException>(() => WorkbookSave.Save(plan.Files, plan.Merge, new(output, initial)));
        var item = plan.Merge.Results.Single();
        var cell = item.Conflicts.Keys.Single(target => target.Scope == ChangeScope.Cell);
        var row = item.Conflicts.Keys.Single(target => target.Scope == ChangeScope.Row);
        plan.Merge.Edit(item.Alignment.Match, cell.Row, cell.Column, N(35));
        plan.Merge.Take(item.Alignment.Match, row, Side.Theirs);
        using (File.Open(output, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.ThrowsAny<IOException>(() => WorkbookSave.Save(plan.Files, plan.Merge, new(output, initial)));
        Assert.Equal(initial, FileVersion.Read(output));
        using (var cancellation = new CancellationTokenSource())
        {
            cancellation.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() => WorkbookSave.Save(plan.Files, plan.Merge,
                new(output, initial), cancellation.Token));
        }
        Assert.Equal(initial, FileVersion.Read(output));
        var changed = temp.File("外部改动.xlsx");
        File.Copy(theirs, changed, overwrite: true);
        var changedVersion = FileVersion.Read(changed);
        Assert.ThrowsAny<IOException>(() => WorkbookSave.Save(plan.Files, plan.Merge, new(changed, initial)));
        Assert.Equal(changedVersion, FileVersion.Read(changed));

        WorkbookSave.Save(plan.Files, plan.Merge, new(output, initial));
        var sheet = new WorkbookFile(output).Sheets[0].Load();
        Assert.Equal(T("新名称"), sheet.Get(2, 2));
        Assert.Equal(N(35), sheet.Get(2, 3));
        Assert.Equal(T("对方改二"), sheet.Get(3, 2));
        Assert.Empty(Directory.EnumerateFiles(temp.Root, ".exceldiff-*"));
    }

    [Fact]
    public void RealTaskWorkbookChangesOnlyTheAdoptedRewardAndKeepsOtherPackageParts()
    {
        var source = Environment.GetEnvironmentVariable("EXCELDIFF_REAL_MINE");
        var other = Environment.GetEnvironmentVariable("EXCELDIFF_REAL_THEIRS");
        if (source is null || other is null) return;
        using var temp = new WorkArea("真实任务表");
        var mine = temp.File("task#任务 底稿.xlsx");
        var theirs = temp.File("task#任务 对方.xlsx");
        File.Copy(source, mine, overwrite: true);
        File.Copy(other, theirs, overwrite: true);
        var comparison = Session(null, mine, theirs);
        Assert.Equal(10, comparison.Files.Mine!.Sheets.Count);
        Assert.Equal(10, comparison.Files.Theirs!.Sheets.Count);
        var physical = comparison.Merge.Results.Single(result => result.Name == "task#任务");
        Assert.Equal(4, physical.Alignment.Rules.HeaderRows);
        Assert.Equal(new[] { 1 }, physical.Alignment.Key!.Columns);

        // The original has no merged cells. Add a disjoint blank region to the disposable baseline
        // so the narrow edit also verifies preservation of a real workbook containing a merge.
        using (var package = SpreadsheetDocument.Open(mine, true))
        {
            var part = package.WorkbookPart!;
            var id = part.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name!.Value == "task#任务").Id!.Value!;
            var worksheet = ((WorksheetPart)part.GetPartById(id)).Worksheet;
            worksheet.SheetDimension!.Reference = "A1:AB1000";
            worksheet.AddChild(new MergeCells(new MergeCell { Reference = "A1000:B1000" }) { Count = 1 });
            worksheet.Save();
        }
        var desired = T("士兵#手枪兵#20#2");
        var modified = temp.File("修改后的输入.xlsx");
        var make = Session(null, mine, mine);
        var task = make.Merge.Results.Single(result => result.Name == "task#任务").Alignment;
        var row = task.Rows.Single(row => row.Positions.Mine == 5);
        var col = task.Columns.Single(column => column.Positions.Mine == 9);
        make.Merge.Edit(task.Match, row.Id, col.Id, desired);
        WorkbookSave.Save(make.Files, make.Merge, SaveTarget.Capture(modified));

        var plan = Session(null, mine, modified);
        var alignment = plan.Merge.Results.Single(result => result.Name == "task#任务").Alignment;
        row = alignment.Rows.Single(row => row.Positions.Mine == 5);
        col = alignment.Columns.Single(column => column.Positions.Mine == 9);
        plan.Merge.Take(alignment.Match, new(ChangeScope.Cell, row.Id, col.Id), Side.Theirs);
        plan.Merge.Undo();
        plan.Merge.Take(alignment.Match, new(ChangeScope.Cell, row.Id, col.Id), Side.Theirs);
        var output = temp.File("真实任务表结果.xlsx");
        WorkbookSave.Save(plan.Files, plan.Merge, SaveTarget.Capture(output));

        var left = new WorkbookFile(mine).Sheets.Single(sheet => sheet.Name == "task#任务").Load();
        var right = new WorkbookFile(output).Sheets.Single(sheet => sheet.Name == "task#任务").Load();
        var change = Assert.Single(right.Cells.Where(pair => left.Get(pair.Key.Row, pair.Key.Column) != pair.Value));
        Assert.Equal(new Address(5, 9), change.Key);
        Assert.Equal(desired, change.Value);
        Assert.Equal(left.Cells.Count, right.Cells.Count);

        using var before = ZipFile.OpenRead(mine);
        using var after = ZipFile.OpenRead(output);
        var changedEntries = before.Entries.Where(entry =>
            after.GetEntry(entry.FullName) is not { } saved || Hash(entry) != Hash(saved)).Select(entry => entry.FullName).ToArray();
        Assert.All(changedEntries, name => Assert.Contains(name, new[] { "xl/worksheets/sheet1.xml", "xl/workbook.xml" }));
        Assert.Contains("xl/worksheets/sheet1.xml", changedEntries);
        Assert.Equal(CellStyles(before, "xl/worksheets/sheet1.xml").OrderBy(pair => pair.Key),
            CellStyles(after, "xl/worksheets/sheet1.xml").OrderBy(pair => pair.Key));
        using var opened = SpreadsheetDocument.Open(output, false);
        var workbook = opened.WorkbookPart!;
        var taskId = workbook.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name!.Value == "task#任务").Id!.Value!;
        Assert.Equal("A1000:B1000", ((WorksheetPart)workbook.GetPartById(taskId)).Worksheet
            .Descendants<MergeCell>().Single().Reference!.Value);
    }

    [Fact]
    public void SavesColumnAndRowDeletionAndDropsOnlyTheDeletedReferences()
    {
        using var temp = new WorkArea("删除行列");
        var original = Grid("Tasks", [T("id"), T("name"), T("award")], [N(1), T("First"), N(25)], [N(2), T("Second"), N(50)]);
        var revised = Grid("Tasks", [T("id"), T("award")], [N(2), N(50)]);
        var summary = Grid("Total", [F("Tasks!B2"), F("Tasks!C3"), F("SUM(Tasks!C2:C3)")]);
        var mine = Create(temp.File("delete-base.xlsx"), [original, summary]);
        var theirs = Create(temp.File("delete-source.xlsx"), [revised, summary]);
        var plan = Session(null, mine, theirs);
        var task = plan.Merge.Results.Single(result => result.Name == "Tasks").Alignment;
        var row = task.Rows.Single(item => item.Positions.Mine == 2);
        var col = task.Columns.Single(item => item.Positions.Mine == 2);
        plan.Merge.Take(task.Match, new(ChangeScope.Row, row.Id), Side.Theirs);
        plan.Merge.Take(task.Match, new(ChangeScope.Column, Column: col.Id), Side.Theirs);
        var output = temp.File("delete-result.xlsx");
        WorkbookSave.Save(plan.Files, plan.Merge, SaveTarget.Capture(output));
        var result = new WorkbookFile(output);
        Assert.Equal(N(2), result.Sheets[0].Load().Get(2, 1));
        Assert.Equal(N(50), result.Sheets[0].Load().Get(2, 2));
        var formulas = result.Sheets[1].Load();
        Assert.Equal(F("#REF!"), formulas.Get(1, 1));
        Assert.Equal(F("Tasks!B2"), formulas.Get(1, 2));
        Assert.Equal(F("SUM(Tasks!B2:B2)"), formulas.Get(1, 3));
        using var package = SpreadsheetDocument.Open(output, false);
        Validate(package);
    }

    [Fact]
    public void SavesPairedRenamesAndRecordOrderWhilePreservingResultOnlyRows()
    {
        using var temp = new WorkArea("改名和顺序");
        var original = Grid("task#任务", [T("id"), T("award")], [N(1), N(25)], [N(2), N(40)], [N(99), N(99)], [N(3), N(60)]);
        var revised = Grid("task#任务配置", [T("id"), T("reward")], [N(3), N(60)], [N(2), N(40)], [N(1), N(35)]);
        var mineSummary = Grid("汇总", [F("'task#任务'!B2")]);
        var theirSummary = Grid("汇总", [F("'task#任务配置'!B4")]);
        var files = new BySide<WorkbookFile?>(null,
            new(Create(temp.File("rename-base.xlsx"), [original, mineSummary])),
            new(Create(temp.File("rename-source.xlsx"), [revised, theirSummary])));
        var task = new SheetAlignment(new(new(null, files.Mine!.Sheets[0], files.Theirs!.Sheets[0])),
            new(1, 2, [1], new() { [Side.Theirs] = new() { [2] = 2 } }));
        var merge = new MergeSession(Side.Mine, false);
        merge.Register(task);
        merge.Register(new(new(new(null, files.Mine.Sheets[1], files.Theirs.Sheets[1]))));
        merge.Take(task.Match, new(ChangeScope.Name), Side.Theirs);
        merge.Take(task.Match, new(ChangeScope.Column, Column: 2), Side.Theirs);
        merge.Take(task.Match, new(ChangeScope.Order), Side.Theirs);
        var output = temp.File("rename-result.xlsx");
        WorkbookSave.Save(files, merge, SaveTarget.Capture(output));
        var result = new WorkbookFile(output);
        Assert.Equal("task#任务配置", result.Sheets[0].Name);
        var data = result.Sheets[0].Load();
        Assert.Equal(T("reward"), data.Get(1, 2));
        Assert.Equal(new[] { N(3), N(2), N(99), N(1) }, Enumerable.Range(2, 4).Select(row => data.Get(row, 1)));
        Assert.Equal(N(99), data.Get(4, 2));
        Assert.Equal(N(35), data.Get(5, 2));
        Assert.Equal(F("'task#任务配置'!B5"), result.Sheets[1].Load().Get(1, 1));
    }

    [Fact]
    public void CanKeepSavingTheChosenInputAndUndoAgainstItsOriginalContents()
    {
        using var temp = new WorkArea("连续写回底稿");
        var headers = new[] { T("id"), T("award") };
        var left = Create(temp.File("左侧.xlsx"), [Grid("任务", headers, [N(1), N(25)])]);
        var right = Create(temp.File("右侧底稿.xlsx"), [Grid("任务", headers, [N(1), N(40)])]);
        var files = new BySide<WorkbookFile?>(null, new(left), new(right));
        var alignment = new SheetAlignment(new(new(null, files.Mine!.Sheets[0], files.Theirs!.Sheets[0])));
        var merge = new MergeSession(Side.Theirs, false);
        merge.Register(alignment);
        var row = alignment.Rows.Single(row => row.Positions.Theirs == 2);
        var oldLeft = files.Mine.Version;
        var target = new ChangeTarget(ChangeScope.Cell, row.Id, 2);

        merge.Take(alignment.Match, target, Side.Mine);
        WorkbookSave.Save(files, merge, new(right, files.Theirs.Version));
        Assert.Equal(N(25), new WorkbookFile(right).Sheets[0].Load().Get(2, 2));
        Assert.Equal(oldLeft, FileVersion.Read(left));

        merge.Edit(alignment.Match, row.Id, 2, N(35));
        WorkbookSave.Save(files, merge, new(right, files.Theirs.Version));
        Assert.Equal(N(35), new WorkbookFile(right).Sheets[0].Load().Get(2, 2));
        merge.Undo();
        merge.Undo();
        var export = temp.File("副本.xlsx");
        WorkbookSave.Save(files, merge, SaveTarget.Capture(export));
        Assert.Equal(N(40), new WorkbookFile(export).Sheets[0].Load().Get(2, 2));
        Assert.Equal(N(35), new WorkbookFile(right).Sheets[0].Load().Get(2, 2));
        WorkbookSave.Save(files, merge, new(right, files.Theirs.Version));
        Assert.Equal(N(40), new WorkbookFile(right).Sheets[0].Load().Get(2, 2));

        File.Copy(left, right, overwrite: true);
        Assert.ThrowsAny<IOException>(() => WorkbookSave.Save(files, merge, new(right, files.Theirs.Version)));
        Assert.Equal(oldLeft, FileVersion.Read(right));
    }

    [Fact]
    public void StagesAcrossWorkbooksAndSheetsAndTracksTheSavedRevision()
    {
        using var temp = new WorkArea("双向历史");
        var headers = new[] { T("id"), T("award") };
        var left = Create(temp.File("左侧.xlsx"), [Grid("任务", headers, [N(1), N(25)]),
            Grid("奖励", headers, [N(1), N(55)])]);
        var right = Create(temp.File("右侧.xlsx"), [Grid("任务", headers, [N(1), N(40)]),
            Grid("奖励", headers, [N(1), N(60)])]);
        using var history = new WorkbookHistory(new(null, new(left), new(right)));
        var initialLeft = FileVersion.Read(left);
        var initialRight = FileVersion.Read(right);

        StageCell(history, Side.Theirs, "任务", N(35));
        StageCell(history, Side.Mine, "奖励", N(65));
        StageCell(history, Side.Mine, "任务", null);
        Assert.Equal(N(35), ReadCell(history.Files.Mine!, "任务"));
        Assert.Equal(N(65), ReadCell(history.Files.Mine!, "奖励"));
        Assert.Equal(N(35), ReadCell(history.Files.Theirs!, "任务"));
        Assert.Equal(initialLeft, FileVersion.Read(left));
        Assert.Equal(initialRight, FileVersion.Read(right));

        Assert.Equal(Side.Mine, history.Undo());
        Assert.Equal(N(25), ReadCell(history.Files.Mine!, "任务"));
        Assert.Equal(Side.Mine, history.Undo());
        Assert.False(history.IsDirty(Side.Mine));
        Assert.Equal(Side.Theirs, history.Undo());
        Assert.False(history.CanUndo);
        Assert.False(history.HasChanges);
        Assert.Equal(Side.Theirs, history.Redo());
        Assert.Equal(Side.Mine, history.Redo());
        Assert.Equal(Side.Mine, history.Redo());
        Assert.False(history.CanRedo);

        history.Save();
        Assert.False(history.HasChanges);
        Assert.Equal(N(35), ReadCell(new(left), "任务"));
        Assert.Equal(N(65), ReadCell(new(left), "奖励"));
        Assert.Equal(N(35), ReadCell(new(right), "任务"));
        var savedLeft = FileVersion.Read(left);
        Assert.Equal(Side.Mine, history.Undo());
        Assert.True(history.IsDirty(Side.Mine));
        Assert.False(history.IsDirty(Side.Theirs));
        Assert.Equal(savedLeft, FileVersion.Read(left));
        Assert.Equal(Side.Mine, history.Redo());
        Assert.False(history.HasChanges);

        Assert.Equal(Side.Mine, history.Undo());
        Assert.Equal(Side.Mine, history.Undo());
        history.Save();
        Assert.Equal(initialLeft, FileVersion.Read(left));
        Assert.False(history.HasChanges);
        StageCell(history, Side.Theirs, "奖励", F("B2+1"));
        Assert.False(history.CanRedo);
        Assert.Equal(F("B2+1"), ReadCell(history.Files.Theirs!, "奖励"));
        Assert.Equal(N(60), ReadCell(new(right), "奖励"));
    }

    [Fact]
    public void AppliesAndUndoesMultipleSelectionsAsOneChange()
    {
        using var temp = new WorkArea("批量选择");
        var headers = new[] { T("id"), T("first"), T("second") };
        var left = Create(temp.File("左侧.xlsx"), [Grid("任务", headers, [N(1), N(10), N(11)], [N(2), N(20), N(21)])]);
        var right = Create(temp.File("右侧.xlsx"), [Grid("任务", headers, [N(1), N(30), N(31)], [N(2), N(40), N(41)])]);
        var (_, merge) = Session(null, left, right);
        var alignment = merge.Results.Single().Alignment;
        var rows = alignment.Rows.Where(row => row.Positions.Mine > 1).ToArray();
        var valueColumns = alignment.Columns.Where(column => column.Positions.Mine > 1).ToArray();
        var rowTargets = rows.Select(row => new ChangeTarget(ChangeScope.Row, row.Id)).ToArray();
        var columnTargets = valueColumns.Select(column => new ChangeTarget(ChangeScope.Column, Column: column.Id)).ToArray();

        merge.TakeMany(alignment.Match, rowTargets, Side.Theirs);
        merge.Reconfigure(new(alignment.Match));
        Assert.Equal(N(30), merge.Get(alignment.Match)!.Cell(rows[0].Id, valueColumns[0].Id).Value);
        Assert.Equal(N(41), merge.Get(alignment.Match)!.Cell(rows[1].Id, valueColumns[1].Id).Value);
        Assert.Equal(alignment.Match, merge.Undo());
        Assert.False(merge.CanUndo);

        var before = merge.Get(alignment.Match);
        Assert.Throws<KeyNotFoundException>(() => merge.TakeMany(alignment.Match,
            [columnTargets[0], new(ChangeScope.Column, Column: int.MaxValue)], Side.Theirs));
        Assert.Same(before, merge.Get(alignment.Match));
        Assert.False(merge.CanUndo);

        merge.TakeMany(alignment.Match, columnTargets, Side.Theirs);
        Assert.Equal(N(31), merge.Get(alignment.Match)!.Cell(rows[0].Id, valueColumns[1].Id).Value);
        Assert.Equal(N(40), merge.Get(alignment.Match)!.Cell(rows[1].Id, valueColumns[0].Id).Value);
        Assert.Equal(alignment.Match, merge.Undo());
        Assert.False(merge.CanUndo);
    }

    [Fact]
    public void RollsBackBothTargetsOnSaveFailureAndKeepsPendingEdits()
    {
        using var temp = new WorkArea("批量保存失败");
        var sheet = Grid("任务", [T("id"), T("award")], [N(1), N(25)]);
        var left = Create(temp.File("左侧.xlsx"), [sheet]);
        var right = Create(temp.File("右侧.xlsx"), [sheet]);
        var initialLeft = FileVersion.Read(left);
        var initialRight = FileVersion.Read(right);
        using var history = new WorkbookHistory(new(null, new(left), new(right)));
        StageCell(history, Side.Mine, "任务", N(40));
        StageCell(history, Side.Theirs, "任务", N(50));

        // Windows allows preflight reads but denies replacing the second target.
        using (File.Open(right, FileMode.Open, FileAccess.Read, FileShare.Read))
            Assert.ThrowsAny<IOException>(() => history.Save());
        Assert.Equal(initialLeft, FileVersion.Read(left));
        Assert.Equal(initialRight, FileVersion.Read(right));
        Assert.True(history.HasChanges);
        Assert.Equal(N(40), ReadCell(history.Files.Mine!, "任务"));
        Assert.Equal(N(50), ReadCell(history.Files.Theirs!, "任务"));
        Assert.Empty(Directory.GetFiles(temp.Root, ".exceldiff-*"));

        history.Save();
        Assert.False(history.HasChanges);
        Assert.Equal(N(40), ReadCell(new(left), "任务"));
        Assert.Equal(N(50), ReadCell(new(right), "任务"));

        StageCell(history, Side.Mine, "任务", N(60));
        File.Copy(right, left, overwrite: true);
        var external = FileVersion.Read(left);
        Assert.ThrowsAny<IOException>(() => history.Save());
        Assert.Equal(external, FileVersion.Read(left));
        Assert.Equal(N(60), ReadCell(history.Files.Mine!, "任务"));
        Assert.True(history.HasChanges);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PreservesTheInitialVersionOfTheSeparateMergeOutput(bool outputExists)
    {
        using var temp = new WorkArea(outputExists ? "已有合并目标" : "新建合并目标");
        var sheet = Grid("任务", [T("id"), T("award")], [N(1), N(25)]);
        var mine = Create(temp.File("我的版本.xlsx"), [sheet]);
        var theirs = Create(temp.File("对方版本.xlsx"), [sheet]);
        var output = temp.File("结果.xlsx");
        if (outputExists) File.WriteAllText(output, "existing output");
        var baseline = SaveTarget.Capture(output);
        var initialMine = FileVersion.Read(mine);
        using var history = new WorkbookHistory(new(null, new(mine), new(theirs)), baseline);
        StageCell(history, Side.Mine, "任务", N(80));
        Assert.Equal(baseline, SaveTarget.Capture(output));
        history.Save();
        Assert.Equal(N(80), ReadCell(new(output), "任务"));
        Assert.Equal(initialMine, FileVersion.Read(mine));
        Assert.True(history.HasSavedOutput);
        Assert.Equal(Side.Mine, history.Undo());
        Assert.Equal(N(25), ReadCell(history.Files.Mine!, "任务"));
        history.Save();
        Assert.Equal(baseline, SaveTarget.Capture(output));
        Assert.False(history.HasSavedOutput);
        Assert.Equal(Side.Mine, history.Redo());
        Assert.True(history.HasChanges);
        history.Save();
        Assert.Equal(N(80), ReadCell(new(output), "任务"));
    }

    private static CellValue ReadCell(WorkbookFile workbook, string sheetName) =>
        workbook.Sheets.Single(sheet => sheet.Name == sheetName).Load().Get(2, 2);

    private static void StageCell(WorkbookHistory history, Side side, string sheetName, CellValue? value)
    {
        var merge = new MergeSession(side, false);
        foreach (var match in SheetMatch.Match(history.Files.Select<IReadOnlyList<SheetSource>>(file => file?.Sheets ?? [])))
        {
            var alignment = new SheetAlignment(match);
            merge.Register(alignment);
            if (match.Name != sheetName) continue;
            var row = alignment.Rows.Single(item => item.Positions[side] == 2);
            var column = alignment.Columns.Single(item => item.Positions[side] == 2);
            if (value is { } manual) merge.Edit(match, row.Id, column.Id, manual);
            else merge.Take(match, new(ChangeScope.Cell, row.Id, column.Id), side == Side.Mine ? Side.Theirs : Side.Mine);
        }
        Assert.True(history.Apply(merge));
    }

    private static void Validate(SpreadsheetDocument document)
    {
        var validator = new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Office2019);
        Assert.Empty(validator.Validate(document).Select(error => $"{error.Path?.XPath} {error.Description}"));
    }

    private static string Hash(ZipArchiveEntry entry)
    {
        using var stream = entry.Open();
        return Convert.ToHexString(SHA256.HashData(stream));
    }

    private static Dictionary<string, string> CellStyles(ZipArchive zip, string entry)
    {
        using var stream = zip.GetEntry(entry)!.Open();
        return XDocument.Load(stream).Descendants().Where(node => node.Name.LocalName == "c")
            .ToDictionary(node => (string)node.Attribute("r")!, node => (string?)node.Attribute("s") ?? "");
    }

    private static (BySide<WorkbookFile?> Files, MergeSession Merge) Session(string? original, string mine, string theirs)
    {
        var files = new BySide<WorkbookFile?>(original is null ? null : new(original), new(mine), new(theirs));
        var merge = new MergeSession(Side.Mine, original is not null);
        foreach (var pair in SheetMatch.Match(files.Select<IReadOnlyList<SheetSource>>(file => file?.Sheets ?? [])))
            merge.Register(new(pair));
        return (files, merge);
    }

    private static string Create(string destination, SheetData[] sheets, int styledSheet = 0, string? merge = null,
        string fill = "FFFFCC00", bool useSharedString = false, bool definedName = false)
    {
        using var document = SpreadsheetDocument.Create(destination, SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        workbook.Workbook = new(new Sheets());
        if (useSharedString)
        {
            var strings = workbook.AddNewPart<SharedStringTablePart>();
            strings.SharedStringTable = new(new SharedStringItem(new Text("合并标题")));
        }
        var styles = workbook.AddNewPart<WorkbookStylesPart>();
        styles.Stylesheet = new(new NumberingFormats(new NumberingFormat { NumberFormatId = 164, FormatCode = "0.000" }) { Count = 1 },
            new Fonts(new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" })) { Count = 1 },
            new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                new Fill(new PatternFill(new ForegroundColor { Rgb = fill }, new BackgroundColor { Indexed = 64 })
                    { PatternType = PatternValues.Solid })) { Count = 3 },
            new Borders(new Border(new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(), new DiagonalBorder())) { Count = 1 },
            new CellStyleFormats(new CellFormat { FontId = 0, FillId = 0, BorderId = 0, NumberFormatId = 0 }) { Count = 1 },
            new CellFormats(new CellFormat { FontId = 0, FillId = 0, BorderId = 0, NumberFormatId = 0, FormatId = 0 },
                new CellFormat { FontId = 0, FillId = 2, BorderId = 0, NumberFormatId = 164, FormatId = 0,
                    ApplyFill = true, ApplyNumberFormat = true }) { Count = 2 },
            new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });
        for (var index = 0; index < sheets.Length; index++)
        {
            var part = workbook.AddNewPart<WorksheetPart>();
            var source = sheets[index];
            var data = new DocumentFormat.OpenXml.Spreadsheet.SheetData();
            foreach (var group in source.Cells.GroupBy(pair => pair.Key.Row).OrderBy(group => group.Key))
            {
                var row = new Row { RowIndex = (uint)group.Key };
                foreach (var (address, choice) in group.OrderBy(pair => pair.Key.Column))
                {
                    var cell = new Cell { CellReference = address.ToString() };
                    if (index == styledSheet && address == new Address(2, 2)) cell.StyleIndex = 1;
                    if (choice.Kind == CellKind.Formula) cell.CellFormula = new(choice.Data);
                    else if (choice.Kind == CellKind.Text && useSharedString && choice.Data == "合并标题")
                    {
                        cell.DataType = CellValues.SharedString;
                        cell.CellValue = new("0");
                    }
                    else if (choice.Kind == CellKind.Text)
                    {
                        cell.DataType = CellValues.InlineString;
                        cell.InlineString = new(new Text(choice.Data));
                    }
                    else cell.CellValue = new(choice.Data);
                    row.Append(cell);
                }
                data.Append(row);
            }
            part.Worksheet = new(data);
            if (index == styledSheet && merge is not null)
                part.Worksheet.Append(new MergeCells(new MergeCell { Reference = merge }) { Count = 1 });
            workbook.Workbook.Sheets!.Append(new Sheet { Name = source.Name, SheetId = (uint)index + 1, Id = workbook.GetIdOfPart(part) });
        }
        if (definedName)
            workbook.Workbook.Append(new DefinedNames(new DefinedName { Name = "RewardFirst", Text = "'任务清单'!$B$2" }));
        return destination;
    }

    private sealed class WorkArea : IDisposable
    {
        private readonly bool keep;
        public string Root { get; }
        public WorkArea(string name)
        {
            var root = Environment.GetEnvironmentVariable("EXCELDIFF_TEST_ROOT");
            keep = root is not null;
            var project = AppContext.BaseDirectory;
            while (!System.IO.File.Exists(Path.Combine(project, "ExcelDiff.slnx")))
                project = Directory.GetParent(project)?.FullName ?? throw new DirectoryNotFoundException("ExcelDiff.slnx");
            Root = keep ? Path.Combine(root!, name) : Path.Combine(project, "tmp", "tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Root);
        }
        public string File(string name) => Path.Combine(Root, name);
        public void Dispose()
        {
            if (!keep) Directory.Delete(Root, recursive: true);
        }
    }
}
