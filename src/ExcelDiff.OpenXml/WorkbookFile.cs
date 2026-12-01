using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using ExcelDiff.Core;

namespace ExcelDiff.OpenXml;

public sealed class WorkbookFile
{
    internal static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static readonly XNamespace P = "http://schemas.openxmlformats.org/package/2006/relationships";
    internal static readonly XNamespace T = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string XlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

    public string Path { get; }
    public FileVersion Version { get; private set; }
    public IReadOnlyList<SheetSource> Sheets { get; }
    internal string WorkbookPart { get; }
    internal string WorkbookRelationships => RelationshipsPart(WorkbookPart);
    internal string? StylesPart { get; }
    internal string? StringsPart { get; }
    internal string? ThemePart { get; }
    internal IReadOnlyDictionary<string, SheetPart> Parts { get; }

    private IReadOnlyList<XElement>? shared;
    private byte[]? originalPackage;

    internal bool HasOriginalPackage => originalPackage is not null;

    internal Stream OpenOriginal(FileStream current)
    {
        if (originalPackage is { } original) return new MemoryStream(original, writable: false);
        current.Position = 0;
        return current;
    }

    internal void RecordOwnWrite(byte[]? original, FileVersion version)
    {
        originalPackage ??= original;
        Version = version;
    }

    public WorkbookFile(string path, CancellationToken token = default)
    {
        Path = System.IO.Path.GetFullPath(path);
        using var stream = OpenRead(Path);
        Version = FileVersion.Read(stream, token);
        using (var package = SpreadsheetDocument.Open(stream, false))
        {
            if (package.WorkbookPart?.ContentType != XlsxType)
                throw new InvalidDataException($"仅支持 .xlsx 工作簿。{Path}");
            WorkbookPart = package.WorkbookPart.Uri.OriginalString.TrimStart('/');
        }
        stream.Position = 0;
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var workbook = Load(zip, WorkbookPart);
        if (workbook.Root?.Name != S + "workbook")
            throw new InvalidDataException("此工作簿使用严格版 Open XML。请在 Excel 中另存为普通 .xlsx。");
        var refs = Load(zip, WorkbookRelationships).Root!.Elements(P + "Relationship")
            .ToDictionary(rel => (string)rel.Attribute("Id")!, StringComparer.Ordinal);
        string? FindPart(string type) => refs.Values.FirstOrDefault(rel => ((string?)rel.Attribute("Type"))?.EndsWith("/" + type, StringComparison.Ordinal) == true)
            is { } found ? Resolve(WorkbookPart, (string)found.Attribute("Target")!) : null;
        StylesPart = FindPart("styles");
        StringsPart = FindPart("sharedStrings");
        ThemePart = FindPart("theme");

        var parts = new Dictionary<string, SheetPart>(StringComparer.OrdinalIgnoreCase);
        var sources = new List<SheetSource>();
        foreach (var node in workbook.Root.Element(S + "sheets")?.Elements(S + "sheet") ?? [])
        {
            token.ThrowIfCancellationRequested();
            var name = (string)node.Attribute("name")!;
            var id = (string)node.Attribute(R + "id")!;
            if (!refs.TryGetValue(id, out var rel)) throw new InvalidDataException($"工作表「{name}」缺少部件关系。");
            var part = new SheetPart(name, id, Resolve(WorkbookPart, (string)rel.Attribute("Target")!),
                ((string?)rel.Attribute("Type"))?.EndsWith("/worksheet", StringComparison.Ordinal) == true);
            if (zip.GetEntry(part.Entry) is null) throw new InvalidDataException($"工作表「{name}」的部件不存在。");
            parts.Add(name, part);
            if (part.IsWorksheet) sources.Add(new(name, ct => ReadSheet(part, ct)));
        }
        Parts = parts;
        Sheets = sources;
    }

    private SheetData ReadSheet(SheetPart part, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        using var stream = OpenRead(Path);
        if (FileVersion.Read(stream, token) != Version)
            throw new IOException($"输入在打开后发生变化，请重新打开。{Path}");
        using var zip = new ZipArchive(OpenOriginal(stream), ZipArchiveMode.Read);
        var cells = ReadCells(Load(zip, part.Entry), SharedStrings(zip), token);
        return new(part.Name, cells);
    }

    internal IReadOnlyList<XElement> SharedStrings(ZipArchive archive) => shared ??=
        StringsPart is { } path ? Load(archive, path).Root!.Elements(S + "si").ToArray() : [];

    internal static IReadOnlyDictionary<Address, CellValue> ReadCells(XDocument sheet, IReadOnlyList<XElement> strings,
        CancellationToken token)
    {
        var cells = new Dictionary<Address, CellValue>();
        var shared = new Dictionary<string, (Address Address, string Formula)>();
        var deferred = new List<(Address Address, string Id)>();
        foreach (var (address, element) in CellElements(sheet))
        {
            token.ThrowIfCancellationRequested();
            if (element.Element(S + "f") is { } formula)
            {
                if ((string?)formula.Attribute("t") == "shared")
                {
                    var id = (string?)formula.Attribute("si") ??
                        throw new InvalidDataException($"共享公式 {address} 缺少标识。");
                    if (formula.Value.Length > 0) shared.Add(id, (address, formula.Value));
                    else { deferred.Add((address, id)); continue; }
                }
                cells.Add(address, new(CellKind.Formula, formula.Value));
                continue;
            }

            var type = (string?)element.Attribute("t");
            var value = element.Element(S + "v")?.Value;
            CellValue cell = type switch
            {
                "s" when value is not null => new(CellKind.Text, CellText(strings[int.Parse(value, CultureInfo.InvariantCulture)])),
                "inlineStr" when element.Element(S + "is") is { } inline => new(CellKind.Text, CellText(inline)),
                "str" when value is not null => new(CellKind.Text, value),
                "b" when value is not null => new(CellKind.Boolean, value is "1" or "true" ? "1" : "0"),
                "e" when value is not null => new(CellKind.Error, value),
                "d" when value is not null => new(CellKind.Date, value),
                null or "n" when !string.IsNullOrEmpty(value) => CellValue.Number(value),
                _ => CellValue.Blank
            };
            if (cell.Kind != CellKind.Blank) cells.Add(address, cell);
        }
        foreach (var (address, id) in deferred)
        {
            if (!shared.TryGetValue(id, out var master))
                throw new InvalidDataException($"共享公式 {address} 缺少主公式 {id}。");
            cells.Add(address, new(CellKind.Formula, FormulaReferences.Translate(master.Formula,
                address.Row - master.Address.Row, address.Column - master.Address.Column)));
        }
        return cells;
    }

    internal static IEnumerable<(Address Address, XElement Element)> CellElements(XDocument sheet)
    {
        var row = 0;
        foreach (var rowNode in sheet.Root?.Element(S + "sheetData")?.Elements(S + "row") ?? [])
        {
            row = (int?)rowNode.Attribute("r") ?? row + 1;
            var column = 0;
            foreach (var cell in rowNode.Elements(S + "c"))
            {
                var address = (string?)cell.Attribute("r") is { } reference ? Address.Parse(reference) : new(row, column + 1);
                column = address.Column;
                yield return (address, cell);
            }
        }
    }

    internal static string CellText(XElement element) =>
        string.Concat(element.Elements(S + "t").Concat(element.Elements(S + "r").Elements(S + "t")).Select(text => text.Value));

    internal static FileStream OpenRead(string path) => File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    internal static XDocument Load(ZipArchive zip, string entry)
    {
        using var stream = (zip.GetEntry(entry) ?? throw new InvalidDataException($"工作簿缺少部件 {entry}。")).Open();
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    internal static string RelationshipsPart(string entry)
    {
        var split = entry.LastIndexOf('/') + 1;
        return entry[..split] + "_rels/" + entry[split..] + ".rels";
    }

    internal static string Resolve(string owner, string target) => Uri.UnescapeDataString(
        new Uri(new Uri("https://xlsx.invalid/" + owner), target).AbsolutePath.TrimStart('/'));

    internal sealed record SheetPart(string Name, string Relationship, string Entry, bool IsWorksheet);
}

public readonly record struct FileVersion(long Length, string Hash)
{
    public static FileVersion Read(string path, CancellationToken token = default)
    {
        using var stream = WorkbookFile.OpenRead(path);
        return Read(stream, token);
    }

    internal static FileVersion Read(Stream stream, CancellationToken token)
    {
        using var digest = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[128 * 1024];
        long bytes = 0;
        int count;
        while ((count = stream.Read(buffer)) > 0)
        {
            token.ThrowIfCancellationRequested();
            digest.AppendData(buffer, 0, count);
            bytes += count;
        }
        token.ThrowIfCancellationRequested();
        return new(bytes, Convert.ToHexString(digest.GetHashAndReset()));
    }
}
