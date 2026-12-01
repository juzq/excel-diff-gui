using System.Globalization;
using System.Text.RegularExpressions;
using ExcelDiff.Core;

namespace ExcelDiff.OpenXml;

internal static partial class FormulaReferences
{
    private const string Sheet = @"(?:(?<sheet>'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.\\]*)!)?";
    private const string Cell = @"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}";
    private const string ColumnRange = @"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}";
    private const string RowRange = @"\$?[1-9][0-9]{0,6}:\$?[1-9][0-9]{0,6}";

    [GeneratedRegex("\"(?:[^\"]|\"\")*\"|\\[[^\\]]*\\]|" +
        @"(?<![\p{L}\p{N}_.\[\]!])" + Sheet + @"(?<area>" + Cell + "(?::" + Cell + ")?|" +
        ColumnRange + "|" + RowRange + @")(?![\p{L}\p{N}_.\[\]!])(?!\s*\()",
        RegexOptions.CultureInvariant)]
    private static partial Regex Tokens();

    [GeneratedRegex(@"^(?<absCol>\$?)(?<col>[A-Za-z]{1,3})?(?<absRow>\$?)(?<row>[1-9][0-9]{0,6})?$",
        RegexOptions.CultureInvariant)]
    private static partial Regex PointPattern();

    [GeneratedRegex(@"\[[^]]+\][^!()'+*/\s]*!|'[^']*\[[^]]+\][^']*'!|(?:'[^']+:[^']+'|[\p{L}\p{N}_.]+:[\p{L}\p{N}_.]+)!", RegexOptions.CultureInvariant)]
    private static partial Regex ExternalOrThreeDimensional();

    public static bool HasOpaqueReference(string formula) => ExternalOrThreeDimensional().IsMatch(
        Regex.Replace(formula, "\"(?:[^\"]|\"\")*\"", "\"\""));

    internal readonly record struct Point(int Column, int Row, bool AbsoluteColumn, bool AbsoluteRow)
    {
        public bool Valid => Column is >= 0 and <= Address.MaxColumn && Row is >= 0 and <= Address.MaxRow;
        public override string ToString() => (Column == 0 ? "" : (AbsoluteColumn ? "$" : "") + Address.Letters(Column)) +
            (Row == 0 ? "" : (AbsoluteRow ? "$" : "") + Row.ToString(CultureInfo.InvariantCulture));
    }

    internal sealed record Area(string? Sheet, Point Start, Point? End);
    internal sealed record Rewrite(string? Sheet, Point? Start, Point? End);

    public static string Translate(string formula, int rows, int columns) => Transform(formula, area =>
    {
        Point? Move(Point point)
        {
            var col = point.Column == 0 || point.AbsoluteColumn ? point.Column : point.Column + columns;
            var row = point.Row == 0 || point.AbsoluteRow ? point.Row : point.Row + rows;
            return point with { Column = col, Row = row } is { Valid: true } moved &&
                (point.Row == 0 || row > 0) && (point.Column == 0 || col > 0) ? moved : null;
        }
        var from = Move(area.Start);
        var to = area.End is { } end ? Move(end) : null;
        return new(area.Sheet, area.End is not null && to is null ? null : from, to);
    }, preserveOpaque: true);

    public static string Transform(string formula, Func<Area, Rewrite?> convert, bool preserveOpaque = false)
    {
        return Tokens().Replace(formula, match =>
        {
            var address = match.Groups["area"];
            if (!address.Success) return match.Value;
            var parts = address.Value.Split(':');
            var start = Read(parts[0]);
            Point? end = parts.Length == 2 ? Read(parts[1]) : null;
            if (!start.Valid || end is { Valid: false }) return match.Value;
            var raw = match.Groups["sheet"].Value;
            var sheet = raw.Length == 0 ? null : raw.StartsWith('\'') ? raw[1..^1].Replace("''", "'") : raw;
            if (preserveOpaque && (sheet?.Contains('[') == true || sheet?.Contains(':') == true))
            {
                var shifted = convert(new(null, start, end));
                return shifted?.Start is { } opaqueStart ? raw + "!" + opaqueStart +
                    (shifted.End is { } opaqueEnd ? ":" + opaqueEnd : "") : "#REF!";
            }
            var output = convert(new(sheet, start, end));
            if (output is null || (output.Sheet == sheet && output.Start == start && output.End == end)) return match.Value;
            if (output.Start is null) return "#REF!";
            var prefix = output.Sheet == sheet && raw.Length > 0 ? raw + "!" :
                output.Sheet is null ? "" : "'" + output.Sheet.Replace("'", "''") + "'!";
            return prefix + output.Start + (output.End is { } last ? ":" + last : "");
        });
    }

    private static Point Read(string input)
    {
        var parts = PointPattern().Match(input);
        var col = parts.Groups["col"];
        var row = parts.Groups["row"];
        // For an entire-row address, the first dollar may have been captured as absCol.
        return new(col.Success ? Address.ColumnNumber(col.ValueSpan) : 0,
            row.Success ? int.Parse(row.ValueSpan, CultureInfo.InvariantCulture) : 0,
            col.Success && parts.Groups["absCol"].Length > 0,
            row.Success && (parts.Groups["absRow"].Length > 0 || !col.Success && parts.Groups["absCol"].Length > 0));
    }
}
