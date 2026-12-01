using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using ExcelDiff.Core;
using static ExcelDiff.OpenXml.WorkbookFile;

namespace ExcelDiff.OpenXml;

public sealed record SaveTarget(string Path, FileVersion? Expected)
{
    public static SaveTarget Capture(string path)
    {
        var fullPath = System.IO.Path.GetFullPath(path);
        return new(fullPath, File.Exists(fullPath) ? FileVersion.Read(fullPath) : null);
    }
}

public static class WorkbookSave
{
    public static void Save(BySide<WorkbookFile?> files, MergeSession session, SaveTarget target,
        CancellationToken token = default)
    {
        var bottom = files[session.Bottom] ?? throw new InvalidOperationException("结果底稿不存在。");
        var targetPath = System.IO.Path.GetFullPath(target.Path);
        var parent = System.IO.Path.GetDirectoryName(targetPath)!;
        if (!Directory.Exists(parent)) throw new DirectoryNotFoundException($"目标目录不存在。{parent}");
        if (session.Results.Any(result => result.Conflicts.Count > 0))
            throw new InvalidOperationException("请解决所有冲突后再保存。");

        var plans = session.Results.Select(result => new SheetPlan(result, session.Bottom)).ToArray();
        var covered = plans.Select(plan => plan.BottomName).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (bottom.Sheets.Any(sheet => !covered.Contains(sheet.Name)))
            throw new InvalidOperationException("保存需要比较全部工作表。");
        var names = bottom.Parts.Values.Where(part => !part.IsWorksheet).Select(part => part.Name)
            .Concat(plans.Where(plan => !plan.Deleted).Select(plan => plan.Name)).ToArray();
        if (names.Length == 0) throw new InvalidDataException("结果必须至少包含一张工作表。");
        if (names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length)
            throw new InvalidDataException("结果含重名的工作表。请检查工作表配对与改名。");

        var temporary = System.IO.Path.Combine(parent, $".exceldiff-{Guid.NewGuid():N}.xlsx");
        var opened = new Dictionary<WorkbookFile, ZipArchive>();
        var inputStreams = new List<FileStream>();
        FileStream? guard = null;
        var ownsTemporary = false;
        try
        {
            if (target.Expected is { } expected)
            {
                guard = File.Open(targetPath, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                if (FileVersion.Read(guard, token) != expected)
                    throw new IOException($"目标在打开后发生变化。{targetPath}");
            }
            else if (File.Exists(targetPath)) throw new IOException($"目标已由其他程序创建。{targetPath}");

            foreach (var file in new[] { files.Base, files.Mine, files.Theirs }.OfType<WorkbookFile>().Distinct())
            {
                var stream = File.Open(file.Path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                inputStreams.Add(stream);
                if (FileVersion.Read(stream, token) != file.Version)
                    throw new IOException($"输入在打开后发生变化，请重新打开。{file.Path}");
                var original = file.OpenOriginal(stream);
                try { opened.Add(file, new(original, ZipArchiveMode.Read, leaveOpen: ReferenceEquals(original, stream))); }
                catch { if (!ReferenceEquals(original, stream)) original.Dispose(); throw; }
            }

            var writer = new PackageWriter(files, opened, session.Bottom, plans, token);
            using (var output = File.Open(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                ownsTemporary = true;
                writer.Write(output);
                output.Flush(flushToDisk: true);
            }
            var writtenVersion = writer.Verify(temporary);
            token.ThrowIfCancellationRequested();
            if (target.Expected is { } final)
            {
                var overwrittenInputs = opened.Keys.Where(file =>
                    string.Equals(file.Path, targetPath, StringComparison.OrdinalIgnoreCase)).ToArray();
                // Alignments and undo history still refer to the original package after an in-place save.
                byte[]? original = null;
                if (overwrittenInputs.Any(file => !file.HasOriginalPackage))
                {
                    guard!.Position = 0;
                    original = new byte[checked((int)guard.Length)];
                    guard.ReadExactly(original);
                }
                if (FileVersion.Read(targetPath, token) != final)
                    throw new IOException($"目标在保存期间发生变化。{targetPath}");
                CloseInputs();
                guard!.Dispose();
                guard = null;
                File.Move(temporary, targetPath, overwrite: true);
                foreach (var file in overwrittenInputs) file.RecordOwnWrite(original, writtenVersion);
            }
            else File.Move(temporary, targetPath);
        }
        finally
        {
            CloseInputs();
            guard?.Dispose();
            if (ownsTemporary && File.Exists(temporary)) File.Delete(temporary);
        }

        void CloseInputs()
        {
            foreach (var archive in opened.Values) archive.Dispose();
            opened.Clear();
            foreach (var stream in inputStreams) stream.Dispose();
            inputStreams.Clear();
        }
    }
}

internal sealed partial class PackageWriter
{
    private static readonly string[] WorkbookOrder = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection",
        "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize",
        "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing",
        "fileRecoveryPr", "webPublishObjects", "extLst"];
    private const string SheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    private const string StylesType = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
    private readonly BySide<WorkbookFile?> files;
    private readonly Dictionary<WorkbookFile, ZipArchive> opened;
    private readonly Side bottomSide;
    private readonly WorkbookFile bottom;
    private readonly ZipArchive baseline;
    private readonly SheetPlan[] plans;
    private readonly CancellationToken token;
    private readonly XDocument workbook;
    private readonly XDocument workbookRels;
    private readonly XDocument types;
    private readonly Styles styles;
    private readonly Dictionary<string, byte[]?> entries = new(StringComparer.Ordinal);
    private readonly Dictionary<(Side Side, string Sheet), WorksheetInput> inputs = [];
    private readonly Dictionary<string, IReadOnlyDictionary<Address, CellValue>> expected = new(StringComparer.Ordinal);
    private readonly bool structural;
    private bool needsCalculation;
    private bool formulasChanged;
    private bool workbookDirty;
    private bool relsDirty;
    private bool typesDirty;
    private int imported;

    public PackageWriter(BySide<WorkbookFile?> files, Dictionary<WorkbookFile, ZipArchive> opened,
        Side bottomSide, SheetPlan[] plans, CancellationToken token)
    {
        this.files = files;
        this.opened = opened;
        this.bottomSide = bottomSide;
        this.plans = plans;
        this.token = token;
        bottom = files[bottomSide]!;
        baseline = opened[bottom];
        workbook = Load(baseline, bottom.WorkbookPart);
        workbookRels = Load(baseline, bottom.WorkbookRelationships);
        types = Load(baseline, "[Content_Types].xml");
        styles = new(bottom, baseline);
        structural = plans.Any(plan => plan.BottomName is not null &&
            (plan.Deleted || plan.CoordinatesChanged || plan.Name != plan.BottomName || plan.Result.LayoutSide != bottomSide));
    }

    private void Prepare()
    {
        if (structural) CheckObjectReferences();
        var root = workbook.Root!;
        var sheets = root.Element(S + "sheets")!;
        var originals = sheets.Elements(S + "sheet").ToDictionary(node => (string)node.Attribute("name")!,
            StringComparer.OrdinalIgnoreCase);
        var originalOrder = sheets.Elements(S + "sheet").ToArray();
        var nextSheetId = originals.Values.Select(node => (uint)node.Attribute("sheetId")!).DefaultIfEmpty().Max();
        var outputParts = new Dictionary<SheetPlan, string>();
        var lost = new HashSet<XElement>();
        foreach (var plan in plans)
        {
            token.ThrowIfCancellationRequested();
            XElement? definition = plan.BottomName is { } name ? originals[name] : null;
            if (plan.Deleted)
            {
                if (definition is null) continue;
                var part = bottom.Parts[plan.BottomName!];
                lost.Add(definition);
                definition.Remove();
                RemoveRelationship(part.Relationship, part.Entry, removePart: true);
                workbookDirty = true;
                continue;
            }

            if (definition is null)
            {
                var part = NewPart("worksheet", ".xml");
                var id = AddRelationship("worksheet", part);
                SetContentType(part, SheetType);
                var source = Input(plan, plan.Result.LayoutSide);
                var sourceWorkbook = Load(source.Archive, source.File.WorkbookPart);
                var sourceSheet = sourceWorkbook.Root!.Element(S + "sheets")!.Elements(S + "sheet")
                    .Single(node => (string?)node.Attribute("name") == source.Part.Name);
                definition = new XElement(S + "sheet", new XAttribute("name", plan.Name),
                    new XAttribute("sheetId", ++nextSheetId), new XAttribute(R + "id", id));
                if (sourceSheet.Attribute("state") is { } state) definition.Add(new XAttribute(state));
                sheets.Add(definition);
                outputParts.Add(plan, part);
                workbookDirty = true;
            }
            else
            {
                if ((string?)definition.Attribute("name") != plan.Name)
                {
                    definition.SetAttributeValue("name", plan.Name);
                    workbookDirty = true;
                }
                outputParts.Add(plan, bottom.Parts[plan.BottomName!].Entry);
            }
        }

        var remaining = sheets.Elements(S + "sheet").ToArray();
        if (remaining.All(node => (string?)node.Attribute("state") is "hidden" or "veryHidden"))
            throw new InvalidDataException("结果必须至少包含一张可见的工作表。");

        if (lost.Count > 0)
        {
            foreach (var view in root.Element(S + "bookViews")?.Elements(S + "workbookView") ?? [])
                foreach (var field in new[] { "activeTab", "firstSheet" })
                {
                    var position = (int?)view.Attribute(field) ?? 0;
                    var old = originalOrder.ElementAtOrDefault(position);
                    var found = old is null ? -1 : Array.IndexOf(remaining, old);
                    view.SetAttributeValue(field, found >= 0 ? found : 0);
                }
        }
        RewriteNames(originalOrder, remaining, outputParts);

        foreach (var (plan, outputPart) in outputParts)
        {
            token.ThrowIfCancellationRequested();
            var source = Input(plan, plan.Result.LayoutSide);
            var importedSheet = source.File != bottom || source.Part.Entry != outputPart;
            if (!structural && !plan.CoordinatesChanged && !importedSheet && plan.Result.Overrides.Count == 0) continue;
            try
            {
                var sheet = WriteSheet(plan, source, importedSheet);
                if (importedSheet)
                {
                    var oldRels = RelationshipsPart(outputPart);
                    if (baseline.GetEntry(oldRels) is not null) entries[oldRels] = null;
                    CopyRelationships(source, outputPart);
                }
                if (!importedSheet && XNode.DeepEquals(sheet, source.Document)) continue;
                SetXml(outputPart, sheet);
                expected.Add(plan.Name, ReadCells(sheet, bottom.SharedStrings(baseline), token));
                needsCalculation = true;
            }
            catch (InvalidDataException ex)
            {
                throw new InvalidDataException($"工作表「{plan.Name}」无法保存。{ex.Message}", ex);
            }
        }

        if (structural || formulasChanged)
        {
            var chain = workbookRels.Root!.Elements(P + "Relationship").FirstOrDefault(rel =>
                ((string?)rel.Attribute("Type"))?.EndsWith("/calcChain", StringComparison.Ordinal) == true);
            if (chain is not null) RemoveRelationship((string)chain.Attribute("Id")!,
                Resolve(bottom.WorkbookPart, (string)chain.Attribute("Target")!), removePart: true);
        }

        if (needsCalculation || workbookDirty || structural)
        {
            var calc = Styles.EnsureElement(root, "calcPr", WorkbookOrder);
            if ((string?)calc.Attribute("fullCalcOnLoad") is not ("1" or "true"))
            {
                calc.SetAttributeValue("fullCalcOnLoad", "1");
                workbookDirty = true;
            }
        }
        if (styles.Changed)
        {
            var part = bottom.StylesPart ?? NewPart("styles", ".xml");
            if (bottom.StylesPart is null)
            {
                AddRelationship("styles", part);
                SetContentType(part, StylesType);
            }
            SetXml(part, styles.Document);
        }
        if (workbookDirty) SetXml(bottom.WorkbookPart, workbook);
        if (relsDirty) SetXml(bottom.WorkbookRelationships, workbookRels);
        if (typesDirty) SetXml("[Content_Types].xml", types);
        if (entries.Count > 0 && baseline.Entries.Any(entry =>
            entry.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException("底稿含数字签名。修改工作簿会使签名失效，请使用未签名的底稿。");
    }

    public void Write(Stream stream)
    {
        Prepare();
        using var target = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);
        foreach (var entry in baseline.Entries)
        {
            token.ThrowIfCancellationRequested();
            if (entries.ContainsKey(entry.FullName)) continue;
            using var source = entry.Open();
            using var destination = target.CreateEntry(entry.FullName).Open();
            source.CopyTo(destination);
        }
        foreach (var (name, bytes) in entries)
        {
            token.ThrowIfCancellationRequested();
            if (bytes is null) continue;
            using var destination = target.CreateEntry(name).Open();
            destination.Write(bytes);
        }
    }

    public FileVersion Verify(string path)
    {
        var result = new WorkbookFile(path, token);
        var planned = plans.Where(plan => !plan.Deleted).Select(plan => plan.Name).ToHashSet(StringComparer.Ordinal);
        if (!planned.SetEquals(result.Sheets.Select(sheet => sheet.Name)))
            throw new InvalidDataException("保存复读时工作表目录与合并结果不一致。");
        foreach (var sheet in result.Sheets)
        {
            if (!expected.TryGetValue(sheet.Name, out var cells)) continue;
            var actual = sheet.Load(token).Cells;
            if (actual.Count != cells.Count || cells.Any(pair => !actual.TryGetValue(pair.Key, out var value) || pair.Value != value))
                throw new InvalidDataException($"保存复读时工作表「{sheet.Name}」的内容与写入计划不一致。");
        }
        using var zip = ZipFile.OpenRead(path);
        foreach (var part in zip.Entries.Where(entry => entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            token.ThrowIfCancellationRequested();
            var split = part.FullName.LastIndexOf("_rels/", StringComparison.Ordinal);
            if (split < 0) continue;
            var owner = part.FullName[..split] + part.FullName[(split + 6)..^5];
            foreach (var relation in Load(zip, part.FullName).Root!.Elements(P + "Relationship"))
            {
                if ((string?)relation.Attribute("TargetMode") == "External") continue;
                var relationshipTarget = Resolve(owner, (string)relation.Attribute("Target")!);
                if (zip.GetEntry(relationshipTarget) is null)
                    throw new InvalidDataException($"保存复读时部件「{owner}」的关系指向缺失的「{relationshipTarget}」。");
            }
        }
        return result.Version;
    }

    private string NewPart(string kind, string extension)
    {
        string part;
        do { part = $"xl/excelDiff/{kind}{++imported}{extension}"; }
        while (baseline.GetEntry(part) is not null || entries.ContainsKey(part));
        return part;
    }

    private string AddRelationship(string type, string entry)
    {
        var relations = workbookRels.Root!;
        var ids = relations.Elements().Select(element => (string?)element.Attribute("Id")).ToHashSet();
        var count = 1;
        while (ids.Contains("rId" + count)) count++;
        var id = "rId" + count;
        relations.Add(new XElement(P + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", R.NamespaceName + "/" + type), new XAttribute("Target", "/" + entry)));
        relsDirty = true;
        return id;
    }

    private void RemoveRelationship(string id, string entry, bool removePart)
    {
        workbookRels.Root!.Elements(P + "Relationship").Single(node => (string?)node.Attribute("Id") == id).Remove();
        relsDirty = true;
        if (!removePart) return;
        entries[entry] = null;
        entries[RelationshipsPart(entry)] = null;
        var relationType = types.Root!.Elements(T + "Override").FirstOrDefault(node =>
            (string?)node.Attribute("PartName") == "/" + entry);
        if (relationType is null) return;
        relationType.Remove();
        typesDirty = true;
    }

    private void SetContentType(string entry, string contentType)
    {
        var partName = "/" + entry;
        var node = types.Root!.Elements(T + "Override").FirstOrDefault(element =>
            (string?)element.Attribute("PartName") == partName);
        if (node is null)
            types.Root!.Add(new XElement(T + "Override", new XAttribute("PartName", partName),
                new XAttribute("ContentType", contentType)));
        else node.SetAttributeValue("ContentType", contentType);
        typesDirty = true;
    }

    private void SetXml(string entry, XDocument document)
    {
        using var stream = new MemoryStream();
        document.Save(stream, SaveOptions.DisableFormatting);
        entries[entry] = stream.ToArray();
    }

    private WorksheetInput Input(SheetPlan plan, Side side)
    {
        var file = files[side] ?? throw new InvalidDataException("工作表来源文件不存在。");
        var name = plan.Result.Alignment.Data[side]?.Name ?? throw new InvalidDataException("源工作表不存在。");
        var key = (side, name);
        if (inputs.TryGetValue(key, out var input)) return input;
        input = new(file, opened[file], file.Parts[name]);
        return inputs[key] = input;
    }

    private sealed class WorksheetInput(WorkbookFile file, ZipArchive archive, SheetPart part)
    {
        private XDocument? document;
        private Dictionary<Address, XElement>? cells;
        public WorkbookFile File { get; } = file;
        public ZipArchive Archive { get; } = archive;
        public SheetPart Part { get; } = part;
        public XDocument Document => document ??= Load(Archive, Part.Entry);
        public Dictionary<Address, XElement> Cells => cells ??= CellElements(Document)
            .ToDictionary(pair => pair.Address, pair => pair.Element);
    }
}
