using System.Xml.Linq;
using ExcelDiff.Core;
using static ExcelDiff.OpenXml.WorkbookFile;

namespace ExcelDiff.OpenXml;

internal sealed partial class PackageWriter
{
    private XDocument WriteSheet(SheetPlan plan, WorksheetInput source, bool importedSheet)
    {
        var doc = new XDocument(source.Document);
        var root = doc.Root!;
        var data = root.Element(S + "sheetData")!;
        var result = plan.Result;
        var layout = result.LayoutSide;
        var layoutCells = result.Layout!.Cells;
        var coordinateChange = plan.CoordinatesChanged;
        var foreign = source.File != bottom;
        var sourceCells = CellElements(doc).ToArray();
        var rowNodes = new Dictionary<int, XElement>();
        var rowNumber = 0;
        foreach (var row in data.Elements(S + "row"))
        {
            rowNumber = (int?)row.Attribute("r") ?? rowNumber + 1;
            rowNodes.Add(rowNumber, row);
        }
        var overrides = result.Overrides.Where(pair => plan.Rows.Output.ContainsKey(pair.Key.Row) &&
            plan.Columns.Output.ContainsKey(pair.Key.Column)).ToDictionary(pair =>
            new Address(plan.Rows.Output[pair.Key.Row], plan.Columns.Output[pair.Key.Column]), pair => pair);
        var affectedShared = sourceCells.Where(pair =>
            overrides.ContainsKey(pair.Address) && (string?)pair.Element.Element(S + "f")?.Attribute("t") == "shared")
            .Select(pair => (string)pair.Element.Element(S + "f")!.Attribute("si")!).ToHashSet();

        foreach (var (address, node) in sourceCells)
        {
            var formula = node.Element(S + "f");
            var type = (string?)formula?.Attribute("t");
            if (type is "array" or "dataTable")
            {
                var reference = (string?)formula!.Attribute("ref") ?? address.ToString();
                if (coordinateChange || importedSheet || overrides.Keys.Any(target => IsInside(target, reference)))
                    throw new InvalidDataException($"区域 {reference} 含数组公式或数据表。");
            }
            if ((node.Attribute("cm") is not null || node.Attribute("vm") is not null) &&
                (importedSheet || coordinateChange || overrides.ContainsKey(address)))
                throw new InvalidDataException($"单元格 {address} 含工作簿级元数据。");
        }

        if (coordinateChange)
            RewriteSheetRanges(plan, source, root);
        if (foreign)
        {
            ValidateDateSystem(source);
            foreach (var column in root.Element(S + "cols")?.Elements(S + "col") ?? [])
                styles.Transfer(column, "style", source.File, source.Archive);
            foreach (var row in rowNodes.Values) styles.Transfer(row, "s", source.File, source.Archive);
            foreach (var node in root.Descendants().Where(node => node.Attribute("dxfId") is not null))
                styles.Transfer(node, "dxfId", source.File, source.Archive, "dxfs");
        }

        var outputRows = new Dictionary<int, XElement>();
        foreach (var (oldRow, node) in rowNodes)
        {
            var newRow = plan.Rows.Map(layout, oldRow);
            if (newRow <= 0) { node.Remove(); continue; }
            if (!outputRows.TryAdd(newRow, node))
                throw new InvalidDataException($"行 {oldRow} 映射到已占用的行 {newRow}。");
            if (oldRow != newRow) node.SetAttributeValue("r", newRow);
            if (coordinateChange) node.Attribute("spans")?.Remove();
        }
        var outputCells = new Dictionary<Address, XElement>();
        foreach (var (address, cell) in sourceCells)
        {
            token.ThrowIfCancellationRequested();
            var row = plan.Rows.Map(layout, address.Row);
            var col = plan.Columns.Map(layout, address.Column);
            if (row <= 0 || col <= 0)
            {
                if (cell.Parent is not null) cell.Remove();
                continue;
            }
            var target = new Address(row, col);
            if (!outputCells.TryAdd(target, cell))
                throw new InvalidDataException($"单元格 {address} 映射到已占用的位置 {target}。");
            if (address != target || coordinateChange) cell.SetAttributeValue("r", target.ToString());
            if (foreign)
            {
                styles.Transfer(cell, "s", source.File, source.Archive, explicitDefault: true);
                TransferSharedText(cell, source);
            }

            if (cell.Element(S + "f") is not { } formula || overrides.ContainsKey(target)) continue;
            var original = layoutCells.GetValueOrDefault(address, CellValue.Blank);
            var expand = (string?)formula.Attribute("t") == "shared" &&
                (structural || coordinateChange || importedSheet ||
                    affectedShared.Contains((string)formula.Attribute("si")!));
            var text = original.Data;
            if (structural || coordinateChange || importedSheet)
                text = RewriteFormula(text, plan, layout, address, foreign);
            if (text != original.Data || expand)
            {
                if (expand) formula.RemoveAttributes();
                formula.Value = text;
                cell.Element(S + "v")?.Remove();
                formulasChanged = true;
            }
        }

        foreach (var (address, item) in overrides)
        {
            token.ThrowIfCancellationRequested();
            var ((rowId, colId), choice) = (item.Key, item.Value);
            var row = result.Alignment.RowsById[rowId];
            var column = result.Alignment.ColumnsById[colId];
            var baseAddress = new Address(row.Positions[layout], column.Positions[layout]);
            var oldValue = result.Alignment.Value(layout, row, column);
            var newValue = choice.Value;
            var sourceSide = choice.Source;
            WorksheetInput? changeSource = null;
            XElement? changeCell = null;
            if (sourceSide is { } selectedSide)
            {
                changeSource = Input(plan, selectedSide);
                var position = new Address(row.Positions[selectedSide], column.Positions[selectedSide]);
                changeSource.Cells.TryGetValue(position, out changeCell);
                if (newValue.Kind == CellKind.Formula)
                {
                    var sourceFormula = changeCell?.Element(S + "f");
                    if ((string?)sourceFormula?.Attribute("t") is "array" or "dataTable" ||
                        changeCell?.Attribute("cm") is not null || changeCell?.Attribute("vm") is not null)
                        throw new InvalidDataException($"单元格 {position} 的源公式依赖数组、数据表或工作簿级元数据。");
                    if (oldValue != newValue || coordinateChange || structural || foreign)
                        newValue = new(CellKind.Formula, RewriteFormula(newValue.Data, plan, selectedSide,
                            position, changeSource.File != bottom));
                }
            }
            var collapsedShared = outputCells.TryGetValue(address, out var existing) &&
                (string?)existing.Element(S + "f")?.Attribute("t") == "shared" && affectedShared.Count > 0;
            if (!coordinateChange && !structural && !foreign && baseAddress == address &&
                oldValue == newValue && !collapsedShared) continue;
            if (existing is null)
            {
                if (newValue.Kind == CellKind.Blank && changeCell is null) continue;
                if (!outputRows.TryGetValue(address.Row, out var rowNode))
                {
                    rowNode = new XElement(S + "row", new XAttribute("r", address.Row));
                    outputRows.Add(address.Row, rowNode);
                    data.Add(rowNode);
                }
                existing = new XElement(S + "c", new XAttribute("r", address.ToString()));
                if ((baseAddress.Row == 0 || baseAddress.Column == 0) && changeCell is not null)
                {
                    if (changeCell.Attribute("s") is { } style) existing.Add(new XAttribute(style));
                    if (changeSource!.File != bottom)
                        styles.Transfer(existing, "s", changeSource.File, changeSource.Archive, explicitDefault: true);
                }
                if (rowNode.Element(S + "extLst") is { } extension) extension.AddBeforeSelf(existing);
                else rowNode.Add(existing);
                outputCells.Add(address, existing);
            }
            if (existing.Element(S + "f") is not null || newValue.Kind == CellKind.Formula) formulasChanged = true;
            SetCell(existing, newValue);
        }

        if (coordinateChange || outputRows.Keys.SequenceEqual(outputRows.Keys.Order()) == false)
        {
            foreach (var row in outputRows.OrderBy(pair => pair.Key).Select(pair => pair.Value))
            {
                row.Remove();
                data.Add(row);
            }
        }
        foreach (var row in outputRows.Values)
        {
            var cells = row.Elements(S + "c").ToArray();
            var addresses = cells.Select((cell, index) => ((string?)cell.Attribute("r") is { } raw
                ? Address.Parse(raw).Column : index + 1, cell)).ToArray();
            if (addresses.Select(item => item.Item1).SequenceEqual(addresses.Select(item => item.Item1).Order())) continue;
            foreach (var (_, cell) in addresses.OrderBy(item => item.Item1))
            {
                cell.Remove();
                if (row.Element(S + "extLst") is { } extension) extension.AddBeforeSelf(cell);
                else row.Add(cell);
            }
        }

        if ((coordinateChange || overrides.Keys.Any(address => !source.Cells.ContainsKey(address))) &&
            root.Element(S + "dimension") is { } dimension)
        {
            var last = outputCells.Count == 0 ? new Address(1, 1) :
                new Address(outputCells.Keys.Max(p => p.Row), outputCells.Keys.Max(p => p.Column));
            dimension.SetAttributeValue("ref", last == new Address(1, 1) ? "A1" : "A1:" + last);
        }
        if (structural || importedSheet)
            foreach (var formula in root.Descendants().Where(node => node.Name.Namespace == S &&
                node.Name.LocalName is "formula" or "formula1" or "formula2"))
                formula.Value = RewriteFormula(formula.Value, plan, layout, null, foreign);
        return doc;
    }

    private static bool IsInside(Address point, string area)
    {
        var bounds = area.Split(':').Select(Address.Parse).ToArray();
        var first = bounds[0];
        var last = bounds[^1];
        return point.Row >= first.Row && point.Row <= last.Row && point.Column >= first.Column && point.Column <= last.Column;
    }

    private string RewriteFormula(string value, SheetPlan plan, Side side, Address? origin, bool foreign)
    {
        var location = origin is null ? plan.Result.Alignment.Data[side]!.Name :
            $"{plan.Result.Alignment.Data[side]!.Name}!{origin}";
        if (foreign) ValidateNameDependencies(value, Input(plan, side), location);
        if (structural && value.Contains("INDIRECT(", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException($"公式 {location} 含 INDIRECT 动态地址。");
        return plan.Rewrite(value, side, plan, plans, foreign, location);
    }

    private static void SetCell(XElement node, CellValue value)
    {
        node.Elements().Where(child => child.Name == S + "f" || child.Name == S + "v" || child.Name == S + "is").Remove();
        node.SetAttributeValue("t", value.Kind switch
        {
            CellKind.Text => "inlineStr", CellKind.Boolean => "b", CellKind.Error => "e", CellKind.Date => "d", _ => null
        });
        XElement? content = value.Kind switch
        {
            CellKind.Blank => null,
            CellKind.Text => new(S + "is", new XElement(S + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value.Data)),
            CellKind.Formula => new(S + "f", value.Data),
            _ => new(S + "v", value.Data)
        };
        if (content is not null) node.AddFirst(content);
    }

    private static void TransferSharedText(XElement cell, WorksheetInput input)
    {
        if ((string?)cell.Attribute("t") != "s" || (int?)cell.Element(S + "v") is not { } index) return;
        var shared = input.File.SharedStrings(input.Archive)[index];
        cell.Element(S + "v")!.Remove();
        cell.SetAttributeValue("t", "inlineStr");
        cell.AddFirst(new XElement(S + "is", shared.Nodes()));
    }

    private void RewriteSheetRanges(SheetPlan plan, WorksheetInput input, XElement root)
    {
        if (root.Elements().FirstOrDefault(node => node.Name.Namespace != S ||
            node.Name.LocalName is "drawing" or "legacyDrawing" or "legacyDrawingHF" or "tableParts" or "pivotTableParts" or
                "controls" or "oleObjects" or "extLst" or "customSheetViews" or "rowBreaks" or "colBreaks" or "smartTags") is { } complex)
            throw new InvalidDataException($"结构操作涉及暂不能重定位的对象「{complex.Name.LocalName}」。");

        var side = plan.Result.LayoutSide;
        string? MapRange(string reference)
        {
            var chunks = reference.Split(':');
            var first = Address.Parse(chunks[0]);
            var last = chunks.Length == 1 ? first : Address.Parse(chunks[1]);
            var (startRow, endRow) = plan.Rows.MapRange(side, first.Row, last.Row);
            var (startColumn, endColumn) = plan.Columns.MapRange(side, first.Column, last.Column);
            if (startRow < 0 || startColumn < 0) return null;
            var start = new Address(startRow, startColumn);
            var end = new Address(endRow, endColumn);
            return start == end ? start.ToString() : start + ":" + end;
        }

        if (root.Element(S + "autoFilter") is { } filter && (string?)filter.Attribute("ref") is { } oldRange &&
            MapRange(oldRange) is { } newRange)
        {
            var oldStart = Address.Parse(oldRange.Split(':')[0]).Column;
            var newStart = Address.Parse(newRange.Split(':')[0]).Column;
            foreach (var field in filter.Elements(S + "filterColumn").ToArray())
            {
                var mapped = plan.Columns.Map(side, oldStart + (int)field.Attribute("colId")!);
                if (mapped < newStart) field.Remove();
                else field.SetAttributeValue("colId", mapped - newStart);
            }
        }
        foreach (var pane in root.Descendants(S + "pane").Where(node =>
            (string?)node.Attribute("state") is "frozen" or "frozenSplit"))
        {
            foreach (var (name, axis) in new[] { ("xSplit", plan.Columns), ("ySplit", plan.Rows) })
            {
                if (!axis.Changed || (double?)pane.Attribute(name) is not { } value || value <= 0) continue;
                var (_, last) = axis.MapRange(side, 1, (int)value);
                pane.SetAttributeValue(name, Math.Max(0, last));
            }
        }

        foreach (var node in root.Descendants().Where(node => node.Name.Namespace == S &&
            node.Name.LocalName is "mergeCell" or "autoFilter" or "sortState" or "sortCondition" or "hyperlink" or
                "selection" or "dataValidation" or "conditionalFormatting" or "protectedRange" or "pane" or "ignoredError").ToArray())
        {
            foreach (var attribute in node.Attributes().Where(attr =>
                attr.Name.LocalName is "ref" or "sqref" or "activeCell" or "topLeftCell").ToArray())
            {
                var mapped = attribute.Value.Split(' ', StringSplitOptions.RemoveEmptyEntries)
                    .Select(MapRange).OfType<string>().ToArray();
                if (mapped.Length == 0)
                {
                    if (node.Name.LocalName is "pane" or "selection") attribute.Remove();
                    else { node.Remove(); break; }
                }
                else
                {
                    if (node.Name.LocalName == "mergeCell" && !mapped[0].Contains(':')) { node.Remove(); break; }
                    attribute.Value = string.Join(" ", mapped);
                }
            }
        }
        foreach (var group in root.Elements().Where(node => node.Name.Namespace == S &&
            node.Name.LocalName is "mergeCells" or "dataValidations" or "hyperlinks" or "protectedRanges" or "ignoredErrors").ToArray())
        {
            if (!group.HasElements) group.Remove();
            else if (group.Attribute("count") is { } count) count.SetValue(group.Elements().Count());
        }

        var columns = root.Element(S + "cols");
        if (columns is not null && plan.Columns.Changed)
        {
            foreach (var entry in columns.Elements(S + "col").ToArray())
            {
                var (first, last) = plan.Columns.MapRange(side, (int)entry.Attribute("min")!, (int)entry.Attribute("max")!);
                if (first < 0) entry.Remove();
                else
                {
                    entry.SetAttributeValue("min", first);
                    entry.SetAttributeValue("max", last);
                }
            }
            var ordered = columns.Elements(S + "col").OrderBy(node => (int)node.Attribute("min")!).ToList();
            columns.ReplaceNodes(ordered);
            if (!columns.HasElements) columns.Remove();
        }

        if (input.Archive.GetEntry(RelationshipsPart(input.Part.Entry)) is not null)
        {
            var rels = Load(input.Archive, RelationshipsPart(input.Part.Entry));
            var relation = rels.Root!.Elements(P + "Relationship").FirstOrDefault(node =>
                ((string?)node.Attribute("Type"))?.EndsWith("/hyperlink", StringComparison.Ordinal) != true);
            if (relation is not null)
                throw new InvalidDataException($"结构操作涉及关联对象「{(string?)relation.Attribute("Type")}」。");
        }
    }
}
