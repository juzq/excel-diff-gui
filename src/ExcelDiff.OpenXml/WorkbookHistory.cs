using ExcelDiff.Core;

namespace ExcelDiff.OpenXml;

public sealed class WorkbookHistory : IDisposable
{
    private static readonly Side[] EditableSides = [Side.Mine, Side.Theirs];
    private readonly Stack<Edit> undo = [];
    private readonly Stack<Edit> redo = [];
    private readonly BySide<SaveTarget?> targets;
    private BySide<FileVersion?> saved;
    private BySide<Revision?> current;
    private DirectoryInfo? storage;

    public WorkbookHistory(BySide<WorkbookFile?> inputs, SaveTarget? output = null)
    {
        Inputs = inputs;
        var mine = inputs.Mine ?? throw new ArgumentException("缺少左侧工作簿。");
        var theirs = inputs.Theirs ?? throw new ArgumentException("缺少右侧工作簿。");
        targets = new(null, output is null || SamePath(mine.Path, output.Path)
            ? new(mine.Path, mine.Version) : output, new(theirs.Path, theirs.Version));
        saved = targets.Select(target => target?.Expected);
        current = new(null, InitialRevision(Side.Mine, mine), InitialRevision(Side.Theirs, theirs));
    }

    public BySide<WorkbookFile?> Inputs { get; }
    public BySide<WorkbookFile?> Files => new(Inputs.Base, current.Mine!.Workbook, current.Theirs!.Workbook);
    public bool CanUndo => undo.Count > 0;
    public bool CanRedo => redo.Count > 0;
    public bool HasChanges => EditableSides.Any(IsDirty);
    public bool IsDirty(Side side) => current[side]!.Target.Version != saved[side];
    public bool HasSavedChanges(Side side) => saved[side] != targets[side]!.Expected;
    public bool HasSavedOutput => HasSavedChanges(Side.Mine);
    public string TargetPath(Side side) => targets[side]!.Path;

    public bool CanEdit(Side side)
    {
        var other = side == Side.Mine ? Side.Theirs : Side.Mine;
        var path = TargetPath(side);
        return !SamePath(path, TargetPath(other)) && !SamePath(path, Inputs[other]!.Path) &&
            (Inputs.Base is null || !SamePath(path, Inputs.Base.Path));
    }

    public bool Apply(MergeSession merge, CancellationToken token = default)
    {
        var side = merge.Bottom;
        if (!CanEdit(side)) throw new InvalidOperationException("写入目标与其他输入指向同一个文件。");

        var before = current[side]!;
        var afterPath = NewSnapshotPath();
        string? initialSnapshot = null;
        var stored = false;
        try
        {
            WorkbookSave.Save(Files, merge, new(afterPath, null), token);
            var workbook = new WorkbookFile(afterPath, token);
            if (workbook.Version == before.Workbook.Version) return false;

            // Freeze the initial target before it can be replaced by Save.
            if (before.Target is { Path: { } path, Version: { } version } && SamePath(path, TargetPath(side)))
            {
                initialSnapshot = NewSnapshotPath();
                CopyExpected(path, version, initialSnapshot, token);
                var previous = SamePath(path, before.Workbook.Path)
                    ? new WorkbookFile(initialSnapshot, token) : before.Workbook;
                before = new(previous, new(initialSnapshot, version));
            }

            var after = new Revision(workbook, new(afterPath, workbook.Version));
            undo.Push(new(side, before, after));
            current = current.With(side, after);
            stored = true;
            while (redo.TryPop(out var abandoned)) TryDelete(abandoned.After.Workbook.Path);
            return true;
        }
        finally
        {
            if (!stored)
            {
                TryDelete(afterPath);
                TryDelete(initialSnapshot);
            }
        }
    }

    public Side? Undo() => Move(undo, redo, backwards: true);
    public Side? Redo() => Move(redo, undo, backwards: false);

    public void Save(CancellationToken token = default)
    {
        var writes = new List<PreparedWrite>();
        var committed = new Stack<PreparedWrite>();
        try
        {
            foreach (var side in EditableSides.Where(IsDirty))
            {
                var write = new PreparedWrite(TargetPath(side), saved[side], current[side]!.Target);
                writes.Add(write);
                write.Prepare(token);
            }

            foreach (var write in writes) CheckVersion(write.Path, write.Expected, token);
            // Cancellation is safe up to this point. Finish the batch or roll it back once it starts.
            token.ThrowIfCancellationRequested();
            foreach (var write in writes)
            {
                write.Commit();
                committed.Push(write);
            }
            saved = current.Select(revision => revision?.Target.Version);
        }
        catch (Exception error)
        {
            var failures = new List<Exception>();
            while (committed.TryPop(out var write))
            {
                try { write.Rollback(); }
                catch (Exception rollbackError)
                {
                    failures.Add(new IOException($"无法恢复「{write.Path}」。{write.RecoveryDetails}", rollbackError));
                }
            }
            if (failures.Count > 0)
                throw new IOException("保存未能全部完成。" + error.Message + Environment.NewLine +
                    string.Join(Environment.NewLine, failures.Select(failure => failure.Message)),
                    new AggregateException([error, .. failures]));
            throw;
        }
        finally
        {
            foreach (var write in writes) write.Dispose();
        }
    }

    private Revision InitialRevision(Side side, WorkbookFile workbook)
    {
        var target = targets[side]!;
        return new(workbook, new(target.Expected is null ? null : target.Path, target.Expected));
    }

    private Side? Move(Stack<Edit> from, Stack<Edit> to, bool backwards)
    {
        if (!from.TryPop(out var edit)) return null;
        current = current.With(edit.Side, backwards ? edit.Before : edit.After);
        to.Push(edit);
        return edit.Side;
    }

    private static bool SamePath(string left, string right) =>
        string.Equals(left, right, StringComparison.OrdinalIgnoreCase);

    private static void CheckVersion(string path, FileVersion? expected, CancellationToken token = default)
    {
        if (expected is { } version)
        {
            using var stream = OpenExpected(path, version, token);
        }
        else if (File.Exists(path)) throw Changed(path);
    }

    private static FileStream OpenExpected(string path, FileVersion expected, CancellationToken token)
    {
        FileStream stream;
        try { stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete); }
        catch (FileNotFoundException) { throw Changed(path); }
        try
        {
            if (FileVersion.Read(stream, token) != expected) throw Changed(path);
            stream.Position = 0;
            return stream;
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    private static IOException Changed(string path) => new($"文件已被其他程序修改，请检查后重新打开。{path}");

    private static void CopyExpected(string path, FileVersion version, string destination, CancellationToken token)
    {
        using var input = OpenExpected(path, version, token);
        using var output = File.Open(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        input.CopyToAsync(output, token).GetAwaiter().GetResult();
        output.Flush(flushToDisk: true);
    }

    private string NewSnapshotPath()
    {
        storage ??= Directory.CreateTempSubdirectory("ExcelDiff-");
        return Path.Combine(storage.FullName, $"{Guid.NewGuid():N}.xlsx");
    }

    private static void TryDelete(string? path)
    {
        if (path is null) return;
        try { File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    public void Dispose()
    {
        if (storage is null) return;
        try { storage.Delete(recursive: true); }
        catch (DirectoryNotFoundException) { }
        storage = null;
        undo.Clear();
        redo.Clear();
    }

    private sealed record Snapshot(string? Path, FileVersion? Version);
    private sealed record Revision(WorkbookFile Workbook, Snapshot Target);
    private sealed record Edit(Side Side, Revision Before, Revision After);

    private sealed class PreparedWrite(string path, FileVersion? expected, Snapshot revision) : IDisposable
    {
        private readonly string replacement = TemporaryBeside(path);
        private readonly string backup = TemporaryBeside(path);
        private bool preserveBackup;

        public string Path => path;
        public FileVersion? Expected => expected;
        public string RecoveryDetails => expected is null ? "" : $"保存前的备份位于「{backup}」。";

        public void Prepare(CancellationToken token)
        {
            if (expected is { } previous) CopyExpected(path, previous, backup, token);
            if (revision.Version is { } version) CopyExpected(revision.Path!, version, replacement, token);
        }

        public void Commit() => Install(expected, revision.Version is null ? null : replacement);

        public void Rollback()
        {
            preserveBackup = true;
            Install(revision.Version, expected is null ? null : backup);
            preserveBackup = false;
        }

        private void Install(FileVersion? previous, string? next)
        {
            CheckVersion(path, previous);
            try
            {
                if (next is null) File.Delete(path);
                else File.Move(next, path, overwrite: previous is not null);
            }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException)
            {
                throw new IOException($"无法写入「{path}」。请检查文件是否被占用以及是否有写入权限。{error.Message}", error);
            }
        }

        private static string TemporaryBeside(string path) => System.IO.Path.Combine(
            System.IO.Path.GetDirectoryName(path)!, $".exceldiff-{Guid.NewGuid():N}.xlsx");

        public void Dispose()
        {
            TryDelete(replacement);
            if (!preserveBackup) TryDelete(backup);
        }
    }
}
