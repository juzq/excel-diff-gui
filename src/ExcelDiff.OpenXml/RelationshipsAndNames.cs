using System.Text.RegularExpressions;
using System.Xml.Linq;
using ExcelDiff.Core;
using static ExcelDiff.OpenXml.WorkbookFile;

namespace ExcelDiff.OpenXml;

internal sealed partial class PackageWriter
{
    private static readonly HashSet<string> PortableRelationships = new(StringComparer.Ordinal)
    {
        "hyperlink", "drawing", "image", "comments", "vmlDrawing"
    };

    private readonly Dictionary<WorkbookFile, XDocument> sourceWorkbooks = [];
    private readonly Dictionary<(WorkbookFile File, string Sheet), (int Index, XElement[] Names)> localNames = [];

    private XDocument SourceWorkbook(WorksheetInput source)
    {
        if (sourceWorkbooks.TryGetValue(source.File, out var document)) return document;
        return sourceWorkbooks[source.File] = Load(source.Archive, source.File.WorkbookPart);
    }

    private void ValidateDateSystem(WorksheetInput source)
    {
        bool Uses1904(XDocument doc) => (bool?)doc.Root!.Element(S + "workbookPr")?.Attribute("date1904") == true;
        if (Uses1904(workbook) != Uses1904(SourceWorkbook(source)))
            throw new InvalidDataException("源与底稿采用不同的日期基准，无法保留日期含义。");
    }

    private (int Index, XElement[] Names) LocalNames(WorksheetInput source)
    {
        var key = (source.File, source.Part.Name);
        if (localNames.TryGetValue(key, out var existing)) return existing;
        var root = SourceWorkbook(source).Root!;
        var index = Array.FindIndex(root.Element(S + "sheets")!.Elements(S + "sheet").ToArray(), node =>
            (string?)node.Attribute("name") == source.Part.Name);
        return localNames[key] = (index, root.Element(S + "definedNames")?.Elements(S + "definedName")
            .Where(node => (int?)node.Attribute("localSheetId") == index).ToArray() ?? []);
    }

    private void RewriteNames(XElement[] originalOrder, XElement[] remaining, Dictionary<SheetPlan, string> outputParts)
    {
        var root = workbook.Root!;
        var names = root.Element(S + "definedNames");
        foreach (var node in names?.Elements(S + "definedName").ToArray() ?? [])
        {
            token.ThrowIfCancellationRequested();
            SheetPlan? context = null;
            if ((int?)node.Attribute("localSheetId") is { } index)
            {
                var active = originalOrder.ElementAtOrDefault(index);
                var newIndex = active is null ? -1 : Array.IndexOf(remaining, active);
                context = active is null ? null : plans.FirstOrDefault(plan => plan.BottomName is not null &&
                    bottom.Parts[plan.BottomName].Relationship == (string?)active.Attribute(R + "id"));
                if (newIndex < 0 || context is not null && context.Result.LayoutSide != bottomSide)
                {
                    node.Remove();
                    workbookDirty = true;
                    continue;
                }
                if (index != newIndex)
                {
                    node.SetAttributeValue("localSheetId", newIndex);
                    workbookDirty = true;
                }
            }
            if (!structural) continue;
            var label = (string?)node.Attribute("name");
            var rewritten = plans[0].Rewrite(node.Value, bottomSide, context, plans, crossWorkbook: false, label ?? "定义名称");
            if (rewritten != node.Value)
            {
                node.Value = rewritten;
                workbookDirty = true;
            }
        }
        foreach (var (plan, _) in outputParts.Where(pair => pair.Key.Result.LayoutSide != bottomSide))
        {
            var source = Input(plan, plan.Result.LayoutSide);
            var importedNames = LocalNames(source).Names;
            if (importedNames.Length == 0) continue;
            var position = Array.FindIndex(remaining, node => (string?)node.Attribute("name") == plan.Name);
            names ??= Styles.EnsureElement(root, "definedNames", WorkbookOrder);
            foreach (var original in importedNames)
            {
                var copy = new XElement(original);
                copy.SetAttributeValue("localSheetId", position);
                var label = (string?)copy.Attribute("name") ?? "定义名称";
                ValidateNameDependencies(copy.Value, source, label);
                copy.Value = plan.Rewrite(copy.Value, plan.Result.LayoutSide, plan, plans, source.File != bottom, label);
                names.Add(copy);
            }
            workbookDirty = true;
        }
        if (names is { HasElements: false }) { names.Remove(); workbookDirty = true; }
    }

    private void ValidateNameDependencies(string formula, WorksheetInput source, string location)
    {
        var sourceNames = SourceWorkbook(source).Root!.Element(S + "definedNames");
        if (sourceNames is null) return;
        var global = workbook.Root!.Element(S + "definedNames")?.Elements(S + "definedName")
            .Where(name => name.Attribute("localSheetId") is null).ToLookup(name => (string?)name.Attribute("name"),
                StringComparer.OrdinalIgnoreCase);
        var withoutStrings = Regex.Replace(formula, "\"(?:[^\"]|\"\")*\"", "\"\"");
        bool Uses(string name) => Regex.IsMatch(withoutStrings,
            @"(?<![\p{L}\p{N}_.])" + Regex.Escape(name) + @"(?![\p{L}\p{N}_.])", RegexOptions.IgnoreCase);
        foreach (var entry in sourceNames.Elements(S + "definedName"))
        {
            var name = (string)entry.Attribute("name")!;
            if (name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) || !Uses(name)) continue;
            if (entry.Attribute("localSheetId") is null &&
                global?[name].Any(existing => existing.Value == entry.Value) == true) continue;
            if ((int?)entry.Attribute("localSheetId") == LocalNames(source).Index &&
                plans.Any(plan => !plan.Deleted && plan.Result.LayoutSide != bottomSide &&
                    plan.Result.Alignment.Data[plan.Result.LayoutSide]?.Name == source.Part.Name &&
                    files[plan.Result.LayoutSide] == source.File)) continue;
            throw new InvalidDataException($"「{location}」引用源工作簿的定义名称「{name}」，目标中缺少等价定义。");
        }
    }

    private void CheckObjectReferences()
    {
        foreach (var part in types.Root!.Elements(T + "Override"))
        {
            var type = (string)part.Attribute("ContentType")!;
            if (!type.EndsWith(".chart+xml", StringComparison.Ordinal) &&
                !type.EndsWith(".pivotCacheDefinition+xml", StringComparison.Ordinal) &&
                !type.EndsWith(".table+xml", StringComparison.Ordinal)) continue;
            token.ThrowIfCancellationRequested();
            var path = ((string)part.Attribute("PartName")!).TrimStart('/');
            var document = Load(baseline, path);
            foreach (var formula in document.Descendants().Where(node =>
                node.Name.LocalName is "f" or "calculatedColumnFormula" or "totalsRowFormula"))
                if (plans[0].Rewrite(formula.Value, bottomSide, null, plans, crossWorkbook: false, path) != formula.Value)
                    throw new InvalidDataException($"结构操作会改变对象「{path}」的公式引用。");
            foreach (var source in document.Descendants(S + "worksheetSource"))
                if (plans.Any(plan => plan.BottomName is not null &&
                    string.Equals(plan.BottomName, (string?)source.Attribute("sheet"), StringComparison.OrdinalIgnoreCase) &&
                    (plan.Deleted || plan.CoordinatesChanged || plan.Name != plan.BottomName || plan.Result.LayoutSide != bottomSide)))
                    throw new InvalidDataException($"结构操作会影响数据透视表「{path}」的源工作表「{(string?)source.Attribute("sheet")}」。");
        }
    }

    private void CopyRelationships(WorksheetInput source, string output)
    {
        var copies = new Dictionary<string, string>(StringComparer.Ordinal) { [source.Part.Entry] = output };
        XDocument? sourceTypes = null;
        void Recurse(string from, string to)
        {
            token.ThrowIfCancellationRequested();
            var relsEntry = RelationshipsPart(from);
            if (source.Archive.GetEntry(relsEntry) is null) return;
            var relationships = Load(source.Archive, relsEntry);
            foreach (var relation in relationships.Root!.Elements(P + "Relationship"))
            {
                var type = ((string)relation.Attribute("Type")!).Split('/')[^1];
                if (!PortableRelationships.Contains(type))
                    throw new InvalidDataException($"整表采纳涉及暂不能迁移的关联对象「{type}」。");
                if ((string?)relation.Attribute("TargetMode") == "External") continue;
                var path = Resolve(from, (string)relation.Attribute("Target")!);
                if (!copies.TryGetValue(path, out var target))
                {
                    var extension = System.IO.Path.GetExtension(path);
                    copies[path] = target = NewPart(type, extension);
                    using var stream = (source.Archive.GetEntry(path) ??
                        throw new InvalidDataException($"源工作表引用了缺失的「{path}」。")).Open();
                    using var content = new MemoryStream();
                    stream.CopyTo(content);
                    entries[target] = content.ToArray();
                    sourceTypes ??= Load(source.Archive, "[Content_Types].xml");
                    var contentType = sourceTypes.Root!.Elements(T + "Override")
                        .FirstOrDefault(node => (string?)node.Attribute("PartName") == "/" + path) ??
                        sourceTypes.Root!.Elements(T + "Default").FirstOrDefault(node =>
                            string.Equals((string?)node.Attribute("Extension"), extension.TrimStart('.'), StringComparison.OrdinalIgnoreCase));
                    SetContentType(target, (string?)contentType?.Attribute("ContentType") ??
                        throw new InvalidDataException($"源部件「{path}」缺少内容类型。"));
                    Recurse(path, target);
                }
                relation.SetAttributeValue("Target", "/" + target);
            }
            SetXml(RelationshipsPart(to), relationships);
        }
        Recurse(source.Part.Entry, output);
    }
}
