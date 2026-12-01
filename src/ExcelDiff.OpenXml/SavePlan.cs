using ExcelDiff.Core;

namespace ExcelDiff.OpenXml;

internal sealed class SheetPlan
{
    public ResultSheet Result { get; }
    public string Name => Result.Name;
    public bool Deleted => !Result.Present;
    public string? BottomName { get; }
    public Axis Rows { get; }
    public Axis Columns { get; }
    public bool CoordinatesChanged => Rows.Changed || Columns.Changed;

    public SheetPlan(ResultSheet result, Side bottom)
    {
        Result = result;
        BottomName = result.Alignment.Data[bottom]?.Name;
        Rows = Axis.Create(result.Rows, result.Alignment.Rows,
            row => row.Id, (row, side) => row.Positions[side], result.LayoutSide, Address.MaxRow, Deleted);
        Columns = Axis.Create(result.Columns, result.Alignment.Columns,
            col => col.Id, (col, side) => col.Positions[side], result.LayoutSide, Address.MaxColumn, Deleted);
    }

    public string Rewrite(string formula, Side source, SheetPlan? context, IReadOnlyList<SheetPlan> sheets,
        bool crossWorkbook, string origin)
    {
        try
        {
            if (FormulaReferences.HasOpaqueReference(formula))
                throw new InvalidDataException("含外部工作簿或跨多张表的引用");
            return FormulaReferences.Transform(formula, area =>
            {
                var referent = area.Sheet is null ? context : sheets.FirstOrDefault(plan =>
                    string.Equals(plan.Result.Alignment.Data[source]?.Name, area.Sheet, StringComparison.OrdinalIgnoreCase));
                if (referent is null && area.Sheet is not null && crossWorkbook)
                    throw new InvalidDataException($"目标工作簿缺少引用的工作表「{area.Sheet}」");
                if (referent is null) return null;
                if (referent.Deleted) return new(area.Sheet, null, null);

                var start = area.Start;
                var end = area.End ?? start;
                var (col, lastCol) = referent.Columns.MapRange(source, start.Column, end.Column);
                var (row, lastRow) = referent.Rows.MapRange(source, start.Row, end.Row);
                if (col < 0 || row < 0)
                {
                    if (crossWorkbook)
                        throw new InvalidDataException($"结果工作表「{referent.Name}」缺少源公式引用的记录或字段");
                    return new(area.Sheet, null, null);
                }
                return new(area.Sheet is null ? null : referent.Name,
                    start with { Column = col, Row = row },
                    area.End is null ? null : end with { Column = lastCol, Row = lastRow });
            });
        }
        catch (InvalidDataException error)
        {
            throw new InvalidDataException($"「{origin}」的公式无法安全转换。{error.Message}。", error);
        }
    }

    internal sealed class Axis
    {
        private static readonly Side[] Sides = [Side.Base, Side.Mine, Side.Theirs];
        private readonly BySide<SortedList<int, int>> mapping;
        private readonly Side layout;
        private readonly int limit;
        public IReadOnlyDictionary<int, int> Output { get; }
        public bool Changed { get; }

        public static Axis Create<T>(IReadOnlyList<int> included, IReadOnlyList<T> source,
            Func<T, int> id, Func<T, Side, int> position, Side layout, int limit, bool deleted) =>
            new(included, source.Select(item => (id(item), new BySide<int>(
                position(item, Side.Base), position(item, Side.Mine), position(item, Side.Theirs)))).ToArray(),
                layout, limit, deleted);

        private Axis(IReadOnlyList<int> included, (int Id, BySide<int> Positions)[] source,
            Side layout, int limit, bool deleted)
        {
            this.layout = layout;
            this.limit = limit;
            var ordered = source.Where(item => item.Positions[layout] > 0).OrderBy(item => item.Positions[layout]).ToArray();
            var gaps = new Dictionary<int, int>();
            var previous = 0;
            foreach (var item in ordered)
            {
                var index = item.Positions[layout];
                gaps[item.Id] = index - previous - 1;
                previous = index;
            }
            var output = new Dictionary<int, int>();
            var resultIndex = 0;
            foreach (var id in deleted ? [] : included)
            {
                resultIndex += 1 + gaps.GetValueOrDefault(id);
                if (resultIndex > limit) throw new InvalidDataException("合并结果超出 Excel 的行列上限。");
                output.Add(id, resultIndex);
            }
            Output = output;
            Changed = deleted || !included.SequenceEqual(ordered.Select(item => item.Id));
            mapping = new([], [], []);
            foreach (var item in source)
                foreach (var side in Sides)
                    if (item.Positions[side] > 0)
                        mapping[side].Add(item.Positions[side], output.GetValueOrDefault(item.Id, -1));
        }

        public int Map(Side side, int position)
        {
            if (position == 0) return 0;
            var points = mapping[side];
            if (points.TryGetValue(position, out var exact)) return exact;
            if (side == layout && !Changed) return position;

            var insertion = LowerBound(points.Keys, position);
            if (side == layout && insertion < points.Count && points.Values[insertion] > 0)
                return Math.Max(1, points.Values[insertion] - (points.Keys[insertion] - position));

            var lower = insertion - 1;
            for (; lower >= 0; lower--)
            {
                var target = points.Values[lower];
                if (target <= 0) continue;
                return Math.Min(limit, target + position - points.Keys[lower]);
            }
            for (var upper = insertion; upper < points.Count; upper++)
            {
                var target = points.Values[upper];
                if (target <= 0) continue;
                return Math.Max(1, target - (points.Keys[upper] - position));
            }
            return position;
        }

        public (int, int) MapRange(Side side, int first, int last)
        {
            if (first == last) return (Map(side, first), Map(side, last));
            var points = mapping[side];
            var reversed = first > last;
            var min = Math.Min(first, last);
            var max = Math.Max(first, last);
            var begin = LowerBound(points.Keys, min);
            var segments = new List<(int Start, int End)>();
            var edge = min;
            for (var index = begin; index < points.Count && points.Keys[index] <= max; index++)
            {
                var position = points.Keys[index];
                if (position > edge) segments.Add((Map(side, edge), Map(side, position - 1)));
                var target = points.Values[index];
                if (target > 0) segments.Add((target, target));
                edge = position + 1;
            }
            if (edge <= max) segments.Add((Map(side, edge), Map(side, max)));
            if (segments.Count == 0) return (-1, -1);
            // Excel ranges expand across inserted areas and shrink over deleted areas. When a
            // reorder moves unrelated original points inside the resulting rectangle, retaining
            // that rectangle would silently change its members.
            var low = segments.Min(segment => Math.Min(segment.Start, segment.End));
            var high = segments.Max(segment => Math.Max(segment.Start, segment.End));
            if (points.Any(point => (point.Key < min || point.Key > max) &&
                point.Value >= low && point.Value <= high))
                throw new InvalidDataException("重新排序使区域引用变为不连续");
            return reversed ? (high, low) : (low, high);
        }

        private static int LowerBound(IList<int> keys, int position)
        {
            var left = 0;
            var right = keys.Count;
            while (left < right)
            {
                var middle = (left + right) / 2;
                if (keys[middle] < position) left = middle + 1;
                else right = middle;
            }
            return left;
        }
    }
}
