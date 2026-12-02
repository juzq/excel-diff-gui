using ExcelDiff.Core;

namespace ExcelDiff.OpenXml;

public sealed class WorkbookHistory : IDisposable
{
    private readonly Stack<Edit> undo = [];
    private readonly Stack<Edit> redo = [];
    private DirectoryInfo? storage;

    public bool CanUndo => undo.Count > 0;
    public bool CanRedo => redo.Count > 0;

    public bool HasApplied(string path) => undo.Any(edit =>
        string.Equals(edit.Target, path, StringComparison.OrdinalIgnoreCase));

    public bool Apply(BySide<WorkbookFile?> files, MergeSession merge, SaveTarget target,
        CancellationToken token = default)
    {
        var path = Path.GetFullPath(target.Path);
        var beforePath = target.Expected is null ? null : NewSnapshotPath();
        var afterPath = NewSnapshotPath();
        var stored = false;
        try
        {
            if (target.Expected is { } expected)
            {
                using var input = OpenExpected(path, expected, token);
                CopyToNewFile(input, beforePath!, token);
            }
            WorkbookSave.Save(files, merge, new(afterPath, null), token);
            var after = new Revision(afterPath, FileVersion.Read(afterPath, token));
            var before = new Revision(beforePath, target.Expected);
            if (before.Version == after.Version) return false;
            Replace(path, before.Version, after, token);
            undo.Push(new(merge.Bottom, path, before, after));
            stored = true;
            while (redo.TryPop(out var abandoned)) DeleteAbandoned(abandoned);
            return true;
        }
        finally
        {
            if (!stored)
            {
                if (beforePath is not null) File.Delete(beforePath);
                File.Delete(afterPath);
            }
        }
    }

    public Side? Undo(CancellationToken token = default) => Move(undo, redo, backwards: true, token);
    public Side? Redo(CancellationToken token = default) => Move(redo, undo, backwards: false, token);

    private static Side? Move(Stack<Edit> from, Stack<Edit> to, bool backwards, CancellationToken token)
    {
        if (!from.TryPeek(out var edit)) return null;
        var expected = backwards ? edit.After : edit.Before;
        var revision = backwards ? edit.Before : edit.After;
        Replace(edit.Target, expected.Version, revision, token);
        from.Pop();
        to.Push(edit);
        return edit.Side;
    }

    private static void Replace(string path, FileVersion? expected, Revision revision, CancellationToken token)
    {
        var temporary = Path.Combine(Path.GetDirectoryName(path)!, $".exceldiff-{Guid.NewGuid():N}.xlsx");
        var guard = expected is { } initial ? OpenExpected(path, initial, token) : null;
        try
        {
            if (expected is null && File.Exists(path)) throw Changed(path);
            if (revision.Snapshot is { } snapshot)
            {
                using var input = OpenExpected(snapshot, revision.Version!.Value, token);
                CopyToNewFile(input, temporary, token);
            }
            token.ThrowIfCancellationRequested();
            if (expected is { } current && FileVersion.Read(path, token) != current) throw Changed(path);
            guard?.Dispose();
            guard = null;
            if (revision.Snapshot is null) File.Delete(path);
            else File.Move(temporary, path, overwrite: expected is not null);
        }
        finally
        {
            guard?.Dispose();
            if (File.Exists(temporary)) File.Delete(temporary);
        }
    }

    private static FileStream OpenExpected(string path, FileVersion expected, CancellationToken token)
    {
        var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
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

    private static IOException Changed(string path) => new($"文件已被其他程序修改，请重新打开后再操作。{path}");

    private static void CopyToNewFile(Stream input, string path, CancellationToken token)
    {
        using var output = File.Open(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        input.CopyToAsync(output, token).GetAwaiter().GetResult();
        output.Flush(flushToDisk: true);
    }

    private string NewSnapshotPath()
    {
        storage ??= Directory.CreateTempSubdirectory("ExcelDiff-");
        return Path.Combine(storage.FullName, $"{Guid.NewGuid():N}.xlsx");
    }

    private static void DeleteAbandoned(Edit abandoned)
    {
        foreach (var snapshot in new[] { abandoned.Before.Snapshot, abandoned.After.Snapshot }.OfType<string>())
        {
            try { File.Delete(snapshot); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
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

    private sealed record Revision(string? Snapshot, FileVersion? Version);
    private sealed record Edit(Side Side, string Target, Revision Before, Revision After);
}
