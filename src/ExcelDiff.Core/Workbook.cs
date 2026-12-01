using System.Globalization;

namespace ExcelDiff.Core;

public enum Side { Base, Mine, Theirs }
public enum CellKind { Blank, Text, Number, Boolean, Error, Date, Formula }

public readonly record struct CellValue(CellKind Kind, string Data)
{
    public static CellValue Blank => new(CellKind.Blank, "");
    public string Display => Kind == CellKind.Formula ? "=" + Data : Data ?? "";
    public string TypeName => Kind switch
    {
        CellKind.Text => "文本", CellKind.Number => "数值", CellKind.Boolean => "布尔",
        CellKind.Error => "错误", CellKind.Date => "日期", CellKind.Formula => "公式", _ => "空白"
    };

    public static CellValue Number(string xml) =>
        double.TryParse(xml, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
            ? new(CellKind.Number, number.ToString("R", CultureInfo.InvariantCulture))
            : throw new InvalidDataException($"无效的 Excel 数值 {xml}。");

    public static CellValue ParseEdit(string text)
    {
        if (text.Length == 0) return Blank;
        if (text[0] == '\'') return new(CellKind.Text, text[1..]);
        if (text[0] == '=') return text.Length > 1 ? new(CellKind.Formula, text[1..])
            : throw new FormatException("请输入等号后的公式。");
        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return new(CellKind.Boolean, "1");
        if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return new(CellKind.Boolean, "0");
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
            double.IsFinite(number)) return Number(text);
        return new(CellKind.Text, text);
    }

    public string EditText => Kind switch
    {
        CellKind.Text => "'" + Data, CellKind.Boolean => Data == "1" ? "TRUE" : "FALSE", _ => Display
    };
}

public readonly record struct Address(int Row, int Column)
{
    public const int MaxRow = 1048576;
    public const int MaxColumn = 16384;

    public static string Letters(int column)
    {
        var name = "";
        for (; column > 0; column = (column - 1) / 26)
            name = (char)('A' + (column - 1) % 26) + name;
        return name;
    }

    public static int ColumnNumber(ReadOnlySpan<char> letters)
    {
        var number = 0;
        foreach (var letter in letters) number = number * 26 + char.ToUpperInvariant(letter) - 'A' + 1;
        return number;
    }

    public static Address Parse(string address)
    {
        var split = 0;
        while (split < address.Length && char.IsAsciiLetter(address[split])) split++;
        var column = split is > 0 and <= 3 ? ColumnNumber(address.AsSpan(0, split)) : 0;
        if (column is < 1 or > MaxColumn || !int.TryParse(address.AsSpan(split), out var row) ||
            row is < 1 or > MaxRow) throw new InvalidDataException($"无效的单元格地址 {address}。");
        return new(row, column);
    }

    public override string ToString() => Letters(Column) + Row.ToString(CultureInfo.InvariantCulture);
}

public sealed class SheetData(string name, IReadOnlyDictionary<Address, CellValue> cells)
{
    public string Name { get; } = name;
    public IReadOnlyDictionary<Address, CellValue> Cells { get; } = cells;
    public int LastRow { get; } = cells.Keys.Select(p => p.Row).DefaultIfEmpty().Max();
    public int LastColumn { get; } = cells.Keys.Select(p => p.Column).DefaultIfEmpty().Max();
    public CellValue Get(int row, int column) => row <= 0 || column <= 0 ? CellValue.Blank
        : Cells.GetValueOrDefault(new(row, column), CellValue.Blank);
}

public sealed class SheetSource(string name, Func<CancellationToken, SheetData> load)
{
    private SheetData? data;
    public string Name { get; } = name;
    public SheetData Load(CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        return Volatile.Read(ref data) ?? Interlocked.CompareExchange(ref data, load(token), null) ?? data!;
    }
}

public readonly record struct BySide<T>(T Base, T Mine, T Theirs)
{
    public T this[Side side] => side switch { Side.Base => Base, Side.Mine => Mine, _ => Theirs };
    public BySide<T> With(Side side, T value) => side switch
    {
        Side.Base => this with { Base = value }, Side.Mine => this with { Mine = value }, _ => this with { Theirs = value }
    };
    public BySide<U> Select<U>(Func<T, U> map) => new(map(Base), map(Mine), map(Theirs));
}

public sealed record SheetMatch(BySide<SheetSource?> Sources)
{
    public string Name => Sources.Mine?.Name ?? Sources.Theirs?.Name ?? Sources.Base!.Name;
    public string Label => string.Join(" ↔ ", new[] { Sources.Mine?.Name, Sources.Theirs?.Name, Sources.Base?.Name }
        .OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase));

    public static List<SheetMatch> Match(BySide<IReadOnlyList<SheetSource>> sheets)
    {
        var matches = new List<SheetMatch>();
        foreach (var side in new[] { Side.Mine, Side.Theirs, Side.Base })
            foreach (var sheet in sheets[side])
            {
                var index = matches.FindIndex(match => string.Equals(match.Name, sheet.Name, StringComparison.OrdinalIgnoreCase));
                if (index < 0) matches.Add(new(new BySide<SheetSource?>().With(side, sheet)));
                else matches[index] = new(matches[index].Sources.With(side, sheet));
            }
        return matches;
    }
}
