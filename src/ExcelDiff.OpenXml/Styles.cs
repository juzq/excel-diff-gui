using System.IO.Compression;
using System.Xml.Linq;
using static ExcelDiff.OpenXml.WorkbookFile;

namespace ExcelDiff.OpenXml;

internal sealed class Styles
{
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private readonly XDocument destination;
    private readonly XmlStyles target;
    private readonly Dictionary<(WorkbookFile, string, int), int> indices = [];
    private readonly Dictionary<WorkbookFile, XmlStyles> foreign = [];
    public bool Changed { get; private set; }
    public XDocument Document => destination;

    public Styles(WorkbookFile file, ZipArchive zip)
    {
        destination = file.StylesPart is { } part ? Load(zip, part) : Defaults();
        target = new(destination.Root!, Theme(file, zip));
    }

    public void Transfer(XElement element, string attribute, WorkbookFile file, ZipArchive zip, string group = "cellXfs",
        bool explicitDefault = false)
    {
        if (!foreign.TryGetValue(file, out var source))
        {
            var root = file.StylesPart is { } part ? Load(zip, part).Root! : Defaults().Root!;
            source = new(root, Theme(file, zip));
            foreign.Add(file, source);
        }
        var id = (int?)element.Attribute(attribute);
        if (id is null && !explicitDefault) return;
        var mapped = Import(file, source, group, id ?? 0);
        if (id is not null || mapped != 0) element.SetAttributeValue(attribute, mapped);
    }

    private int Import(WorkbookFile file, XmlStyles source, string group, int id)
    {
        if (group == "numFmts" && id < 164) return id;
        if (indices.TryGetValue((file, group, id), out var existing)) return existing;
        var sourceGroup = source.Root.Element(S + group);
        var item = group == "numFmts" ? sourceGroup?.Elements().FirstOrDefault(format => (int?)format.Attribute("numFmtId") == id)
            : sourceGroup?.Elements().ElementAtOrDefault(id);
        if (item is null) throw new InvalidDataException($"源工作簿样式 {group}[{id}] 不存在。");
        var copy = Clean(item);
        if (group is "cellXfs" or "cellStyleXfs")
        {
            foreach (var (attribute, collection) in new[] { ("fontId", "fonts"), ("fillId", "fills"),
                ("borderId", "borders"), ("numFmtId", "numFmts"), ("xfId", "cellStyleXfs") })
                if ((int?)copy.Attribute(attribute) is { } value)
                    copy.SetAttributeValue(attribute, Import(file, source, collection, value));
        }
        if (group == "dxfs" && copy.Descendants(S + "numFmt").Any(format => (int?)format.Attribute("numFmtId") >= 164))
            throw new InvalidDataException("条件格式包含自定义差异数字格式，无法安全跨工作簿迁移。");

        foreach (var node in copy.DescendantsAndSelf())
        {
            if ((int?)node.Attribute("theme") is { } theme && !XNode.DeepEquals(source.Theme, target.Theme))
            {
                node.SetAttributeValue("theme", null);
                node.SetAttributeValue("rgb", source.ThemeColor(theme));
            }
            if ((int?)node.Attribute("indexed") is { } indexed && indexed < 64 &&
                !XNode.DeepEquals(source.Indexed, target.Indexed))
            {
                var color = (string?)source.Indexed?.Elements().ElementAtOrDefault(indexed)?.Attribute("rgb");
                if (color is null) throw new InvalidDataException($"源工作簿索引颜色 {indexed} 无法映射。");
                node.SetAttributeValue("indexed", null);
                node.SetAttributeValue("rgb", color);
            }
        }
        if (group == "fonts" && !XNode.DeepEquals(source.Theme, target.Theme))
        {
            var scheme = copy.Element(S + "scheme");
            if ((string?)scheme?.Attribute("val") is "major" or "minor")
            {
                var font = source.Theme?.Descendants(A + ((string)scheme!.Attribute("val")! + "Font"))
                    .Elements(A + "latin").FirstOrDefault()?.Attribute("typeface")?.Value;
                if (!string.IsNullOrEmpty(font)) copy.Element(S + "name")?.SetAttributeValue("val", font);
                scheme!.Remove();
            }
        }

        var targetGroup = Ensure(group);
        int assigned;
        if (group == "numFmts")
        {
            var formats = targetGroup.Elements().ToArray();
            var match = formats.FirstOrDefault(format => (string?)format.Attribute("formatCode") == (string?)copy.Attribute("formatCode"));
            if (match is not null) assigned = (int)match.Attribute("numFmtId")!;
            else
            {
                assigned = formats.Select(format => (int)format.Attribute("numFmtId")!).DefaultIfEmpty(163).Max() + 1;
                copy.SetAttributeValue("numFmtId", assigned);
                Append(targetGroup, copy);
            }
        }
        else
        {
            var items = targetGroup.Elements().ToArray();
            assigned = Array.FindIndex(items, item => XNode.DeepEquals(Clean(item), copy));
            if (assigned < 0)
            {
                assigned = items.Length;
                Append(targetGroup, copy);
            }
        }
        indices[(file, group, id)] = assigned;
        return assigned;
    }

    private void Append(XElement collection, XElement value)
    {
        collection.Add(value);
        collection.SetAttributeValue("count", collection.Elements().Count());
        Changed = true;
    }

    private XElement Ensure(string group)
    {
        var order = new[] { "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs",
            "cellStyles", "dxfs", "tableStyles", "colors", "extLst" };
        return EnsureElement(destination.Root!, group, order);
    }

    internal static XElement EnsureElement(XElement parent, string name, string[] order)
    {
        if (parent.Element(S + name) is { } existing) return existing;
        var node = new XElement(S + name);
        var index = Array.IndexOf(order, name);
        var next = parent.Elements().FirstOrDefault(element => Array.IndexOf(order, element.Name.LocalName) > index);
        if (next is null) parent.Add(node);
        else next.AddBeforeSelf(node);
        return node;
    }

    private static XElement Clean(XElement element) => new(element.Name, element.Attributes()
        .Where(attribute => !attribute.IsNamespaceDeclaration).OrderBy(attribute => attribute.Name.ToString()),
        element.HasElements ? element.Elements().Select(Clean) : element.Value);

    private static XDocument? Theme(WorkbookFile file, ZipArchive zip) =>
        file.ThemePart is { } part ? Load(zip, part) : null;

    private sealed record XmlStyles(XElement Root, XDocument? Theme)
    {
        public XElement? Indexed => Root.Element(S + "colors")?.Element(S + "indexedColors");

        public string ThemeColor(int index)
        {
            string[] names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
                "accent6", "hlink", "folHlink"];
            if (index < 0 || index >= names.Length) throw new InvalidDataException($"无效的主题颜色 {index}。");
            var node = Theme?.Descendants(A + "clrScheme").FirstOrDefault()?.Element(A + names[index])?.Elements().FirstOrDefault();
            var rgb = (string?)node?.Attribute("lastClr") ?? (string?)node?.Attribute("val");
            if (rgb is not { Length: 6 }) throw new InvalidDataException($"源主题颜色 {index} 无法解析。");
            return "FF" + rgb;
        }
    }

    private static XDocument Defaults() => XDocument.Parse("""
        <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
          <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
          <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
          <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
          <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
          <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
        </styleSheet>
        """);
}
