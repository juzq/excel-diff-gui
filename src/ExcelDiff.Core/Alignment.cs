namespace ExcelDiff.Core;

public sealed record MatchRules(int HeaderRows, int DataStart, int[]? KeyColumns = null,
    Dictionary<Side, Dictionary<int, int>>? ColumnPairs = null);

public sealed record ColumnMatch(int Id, BySide<int> Positions, BySide<string> Labels)
{
    public string Label => new[] { Labels.Mine, Labels.Theirs, Labels.Base }
        .FirstOrDefault(label => !string.IsNullOrEmpty(label)) ?? "";
}

public sealed record RowMatch(int Id, BySide<int> Positions, bool IsHeader, string? Issue = null);
public sealed record KeyCandidate(int[] Columns, BySide<int[]> Empty, BySide<int[]> Duplicate, bool Automatic = true)
{
    public bool Unique => new[] { Empty.Base, Empty.Mine, Empty.Theirs, Duplicate.Base, Duplicate.Mine, Duplicate.Theirs }
        .All(rows => rows.Length == 0);
}

public sealed class SheetAlignment
{
    private static readonly Side[] Sides = [Side.Base, Side.Mine, Side.Theirs];

    public SheetMatch Match { get; }
    public BySide<SheetData?> Data { get; }
    public MatchRules Rules { get; }
    public IReadOnlyList<ColumnMatch> Columns { get; }
    public IReadOnlyList<RowMatch> Rows { get; }
    public IReadOnlyList<KeyCandidate> Candidates { get; }
    public KeyCandidate? Key { get; }
    public bool UsesContentAlignment => Rules.KeyColumns is null && Key is null &&
        Data.Base is null && Data.Mine is not null && Data.Theirs is not null;
    public IReadOnlySet<int> Moved { get; }
    public IReadOnlyDictionary<int, RowMatch> RowsById { get; }
    public IReadOnlyDictionary<int, ColumnMatch> ColumnsById { get; }

    public SheetAlignment(SheetMatch match, MatchRules? rules = null, CancellationToken token = default)
    {
        Match = match;
        Data = match.Sources.Select(source => source?.Load(token));
        var detected = DetectHeaders(Data.Mine ?? Data.Theirs ?? Data.Base!);
        Rules = rules ?? new(detected, detected + 1);
        if (Rules.HeaderRows < 0 || Rules.HeaderRows >= Address.MaxRow ||
            Rules.DataStart <= Rules.HeaderRows || Rules.DataStart > Address.MaxRow)
            throw new ArgumentException("数据起始行必须大于表头行数，并且位于 Excel 行号范围内。");

        Columns = MatchColumns();
        ColumnsById = Columns.ToDictionary(column => column.Id);
        var dataRows = Data.Select(sheet => sheet?.Cells.Keys.Select(address => address.Row)
            .Where(row => row >= Rules.DataStart).Distinct().Order().ToArray() ?? []);
        Candidates = SuggestKeys(dataRows, token);
        if (Rules.KeyColumns is { Length: > 0 } selected)
        {
            if (selected.Distinct().Count() != selected.Length ||
                selected.Any(id => !ColumnsById.TryGetValue(id, out var column) || !AvailableOnEverySide(column)))
                throw new ArgumentException("每个主键列都必须在参与比较的工作表中有对应列。");
            Key = EvaluateKey(selected, dataRows, token);
        }
        else if (Rules.KeyColumns is null)
            Key = Candidates.FirstOrDefault(candidate => candidate.Automatic && candidate.Unique) ??
                Candidates.FirstOrDefault(candidate => candidate.Automatic &&
                    IsPrimaryField(ColumnsById[candidate.Columns[0]].Label));

        Rows = MatchRows(dataRows, token);
        RowsById = Rows.ToDictionary(row => row.Id);
        Moved = MovedRows(Side.Mine, Side.Theirs);
    }

    public CellValue Value(Side side, RowMatch row, ColumnMatch column) =>
        Data[side]?.Get(row.Positions[side], column.Positions[side]) ?? CellValue.Blank;

    public bool ColumnChanged(ColumnMatch column, Side from, Side to) =>
        (column.Positions[from] > 0) != (column.Positions[to] > 0) ||
        Rows.Any(row => Value(from, row, column) != Value(to, row, column));

    public bool RowChanged(RowMatch row, Side from, Side to)
    {
        if ((row.Positions[from] > 0) != (row.Positions[to] > 0)) return true;
        foreach (var column in Columns)
            if (Value(from, row, column) != Value(to, row, column)) return true;
        return false;
    }

    public bool SheetStructureChanged(Side from, Side to) => Data[from]?.Name != Data[to]?.Name ||
        Columns.Any(column => (column.Positions[from] > 0) != (column.Positions[to] > 0));

    public bool ContentChanged(Side from, Side to) =>
        SheetStructureChanged(from, to) || Rows.Any(row => RowChanged(row, from, to));

    public IReadOnlySet<int> MovedRows(Side from, Side to)
    {
        var common = Rows.Where(row => !row.IsHeader && row.Issue is null &&
            row.Positions[from] > 0 && row.Positions[to] > 0).OrderBy(row => row.Positions[from]).ToArray();
        return OrderChanges.Moved(common, row => row.Positions[to]).Select(row => row.Id).ToHashSet();
    }

    private static int DetectHeaders(SheetData sheet)
    {
        if (sheet.LastRow == 0) return 0;
        var rows = sheet.Cells.GroupBy(pair => pair.Key.Row).OrderBy(group => group.Key).Take(20).ToArray();
        var fields = rows.FirstOrDefault(row => row.Any(pair =>
            pair.Value.Kind == CellKind.Text && IsIdentifier(pair.Value.Data) &&
            pair.Value.Data.Equals("id", StringComparison.OrdinalIgnoreCase)));
        if (fields is null) return rows[0].Key == 1 && rows[0].All(pair => pair.Value.Kind == CellKind.Text) &&
            rows.Length > 1 && rows.Skip(1).Any(row => row.Any(pair => pair.Value.Kind != CellKind.Text)) ? 1 : 0;
        var idColumns = fields.Where(pair => pair.Value.Data.Equals("id", StringComparison.OrdinalIgnoreCase))
            .Select(pair => pair.Key.Column).ToHashSet();
        var firstData = rows.FirstOrDefault(row => row.Key > fields.Key && row.Any(pair =>
            idColumns.Contains(pair.Key.Column) && pair.Value.Kind is CellKind.Number or CellKind.Boolean));
        return firstData is not null && firstData.Key <= fields.Key + 5 ? firstData.Key - 1 : fields.Key;
    }

    private static bool IsPrimaryField(string label) => label.Split(" / ").FirstOrDefault(IsIdentifier)?.ToLowerInvariant()
        is "id" or "key" or "sid";

    private static bool IsIdentifier(string value) => value.Length > 0 &&
        (char.IsAsciiLetter(value[0]) || value[0] == '_') &&
        value.All(ch => char.IsAsciiLetterOrDigit(ch) || ch == '_');

    private string Header(Side side, int row, int column) => Data[side]?.Get(row, column).Display.Trim() ?? "";

    private bool AvailableOnEverySide(ColumnMatch column) =>
        Sides.All(side => Data[side] is null || column.Positions[side] > 0);

    private List<ColumnMatch> MatchColumns()
    {
        var anchor = Data.Base is not null ? Side.Base : Data.Mine is not null ? Side.Mine : Side.Theirs;
        var slots = new List<ColumnMatch>();
        var headerRows = Data.Select(sheet => sheet?.Cells.Keys.Select(cell => cell.Row)
            .Where(row => row <= Rules.HeaderRows).Distinct().Order().ToArray() ?? []);

        string[] Tokens(Side side, int col) => headerRows[side].Select(row => Header(side, row, col))
            .Where(value => value.Length > 0).ToArray();
        string Field(Side side, int col) => Tokens(side, col).FirstOrDefault(IsIdentifier) ??
            Tokens(side, col).FirstOrDefault() ?? "";
        string Label(Side side, int col) => string.Join(" / ", Tokens(side, col));
        void Add(Side side, int col) => slots.Add(new(slots.Count + 1,
            new BySide<int>().With(side, col), new BySide<string>("", "", "").With(side, Label(side, col))));

        foreach (var side in new[] { anchor }.Concat(Sides.Where(side => side != anchor)))
        {
            var count = Data[side]?.LastColumn ?? 0;
            if (count == 0) continue;
            if (side == anchor)
            {
                for (var col = 1; col <= count; col++) Add(side, col);
                continue;
            }

            var pending = Enumerable.Range(1, count).ToHashSet();
            var existing = slots.Count;
            void Assign(int index, int col)
            {
                var slot = slots[index];
                if (slot.Positions[side] > 0 || !pending.Remove(col))
                    throw new ArgumentException("人工列配对中包含重复或不存在的源列。");
                slots[index] = slot with
                {
                    Positions = slot.Positions.With(side, col),
                    Labels = slot.Labels.With(side, Label(side, col))
                };
            }

            if (Rules.ColumnPairs?.GetValueOrDefault(side) is { } pairs)
                foreach (var (anchorColumn, sourceColumn) in pairs)
                {
                    if (anchorColumn <= 0 || anchorColumn > (Data[anchor]?.LastColumn ?? 0))
                        throw new ArgumentException("人工配对的基准列不存在。");
                    Assign(anchorColumn - 1, sourceColumn);
                }

            void MatchUnique(Func<Side, int, string> identity)
            {
                var unmatched = Enumerable.Range(0, existing).Where(index => slots[index].Positions[side] == 0)
                    .Select(index =>
                    {
                        var position = slots[index].Positions;
                        var reference = position[anchor] > 0 ? anchor : Sides.First(candidate => position[candidate] > 0);
                        return (Index: index, Key: identity(reference, position[reference]));
                    })
                    .Where(item => item.Key.Length > 0).GroupBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                    .Where(group => group.Count() == 1).ToDictionary(group => group.Key, group => group.First().Index,
                        StringComparer.OrdinalIgnoreCase);
                var matches = pending.Select(col => (Column: col, Key: identity(side, col)))
                    .GroupBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                    .Where(group => group.Count() == 1 && unmatched.ContainsKey(group.Key)).ToArray();
                foreach (var group in matches) Assign(unmatched[group.Key], group.First().Column);
            }

            MatchUnique(Label);
            MatchUnique(Field);
            foreach (var col in pending.Order().ToArray())
            {
                if (col <= existing && slots[col - 1].Positions[side] == 0 &&
                    slots[col - 1].Positions[anchor] == col && Label(side, col).Length == 0 &&
                    Label(anchor, col).Length == 0) Assign(col - 1, col);
            }
            foreach (var col in pending.Order()) Add(side, col);
        }
        return slots;
    }

    private KeyCandidate[] SuggestKeys(BySide<int[]> dataRows, CancellationToken token)
    {
        if (Rules.HeaderRows == 0 || !Sides.Any(side => dataRows[side].Length > 0)) return [];
        var available = Columns.Where(AvailableOnEverySide).ToArray();
        int Priority(ColumnMatch col)
        {
            var field = col.Label.Split(" / ").FirstOrDefault(IsIdentifier)?.ToLowerInvariant();
            return field switch
            {
                "id" or "key" or "sid" => 0,
                "level" or "lv" or "type" => 1,
                _ when field?.EndsWith("id", StringComparison.Ordinal) == true => 1,
                _ => 2
            };
        }
        var preferred = available.Where(col => Priority(col) < 2)
            .OrderBy(Priority).ThenBy(col => col.Id).Take(8).ToArray();
        var results = preferred.Select(col => EvaluateKey([col.Id], dataRows, token)).ToList();
        if (preferred.Length > 1 && results.All(result => !result.Unique))
            for (var first = 0; first < preferred.Length; first++)
                for (var second = first + 1; second < preferred.Length; second++)
                    results.Add(EvaluateKey([preferred[first].Id, preferred[second].Id], dataRows, token));
        if (results.All(result => !result.Unique))
            foreach (var column in available.Where(col => Priority(col) == 2 && col.Label.Length > 0).Take(8))
                results.Add(EvaluateKey([column.Id], dataRows, token) with { Automatic = false });
        return results.ToArray();
    }

    private RecordKey<CellValue>? RowKey(Side side, int row, int[] columns)
    {
        var values = columns.Select(id => Data[side]!.Get(row, ColumnsById[id].Positions[side])).ToArray();
        return values.Any(value => value.Kind == CellKind.Blank ||
            (value.Kind == CellKind.Text && string.IsNullOrWhiteSpace(value.Data))) ? null : new(values);
    }

    private KeyCandidate EvaluateKey(int[] columns, BySide<int[]> rows, CancellationToken token)
    {
        var empty = new BySide<int[]>([], [], []);
        var duplicate = empty;
        foreach (var side in Sides)
        {
            var missing = new List<int>();
            var keys = new Dictionary<RecordKey<CellValue>, List<int>>();
            foreach (var row in rows[side])
            {
                token.ThrowIfCancellationRequested();
                var key = RowKey(side, row, columns);
                if (key is null) { missing.Add(row); continue; }
                if (!keys.TryGetValue(key, out var list)) keys[key] = list = [];
                list.Add(row);
            }
            empty = empty.With(side, missing.ToArray());
            duplicate = duplicate.With(side, keys.Values.Where(list => list.Count > 1).SelectMany(list => list).Order().ToArray());
        }
        return new(columns, empty, duplicate);
    }

    private IReadOnlyList<RowMatch> MatchRows(BySide<int[]> rows, CancellationToken token)
    {
        var matches = new List<RowMatch>();
        var start = Rules.DataStart;
        var headerEnd = Sides.Select(side => Math.Min(start - 1, Data[side]?.LastRow ?? 0)).Max();
        for (var row = 1; row <= headerEnd; row++)
        {
            token.ThrowIfCancellationRequested();
            matches.Add(new(matches.Count + 1, Data.Select(sheet => row <= sheet?.LastRow ? row : 0), true));
        }

        if (UsesContentAlignment)
        {
            MatchRowsByContent(rows.Mine, rows.Theirs, matches, token);
            return matches;
        }

        var byKey = new Dictionary<RecordKey<CellValue>, int>();
        var byPosition = new Dictionary<int, int>();
        var unsafeKeys = new HashSet<RecordKey<CellValue>>();
        if (Key is { } selected)
            foreach (var side in Sides)
                foreach (var row in selected.Duplicate[side])
                    unsafeKeys.Add(RowKey(side, row, selected.Columns)!);
        foreach (var side in new[] { Side.Mine, Side.Theirs, Side.Base })
            foreach (var row in rows[side])
            {
                token.ThrowIfCancellationRequested();
                if (Key is null)
                {
                    if (byPosition.TryAdd(row, matches.Count)) matches.Add(new(matches.Count + 1, new BySide<int>().With(side, row), false));
                    else Assign(byPosition[row], side, row);
                    continue;
                }

                var key = RowKey(side, row, Key.Columns);
                var issue = key is null ? "空主键" : unsafeKeys.Contains(key) ? "重复主键" : null;
                if (issue is not null || byKey.TryAdd(key!, matches.Count))
                    matches.Add(new(matches.Count + 1, new BySide<int>().With(side, row), false, issue));
                else Assign(byKey[key!], side, row);
            }
        var ordered = matches.Where(match => match.IsHeader || match.Positions.Mine > 0).ToList();
        var insertAfter = new Dictionary<int, List<RowMatch>>();
        var preceding = 0;
        foreach (var match in matches.Where(match => !match.IsHeader && match.Positions.Theirs > 0)
            .OrderBy(match => match.Positions.Theirs))
        {
            if (match.Positions.Mine > 0) { preceding = match.Id; continue; }
            if (!insertAfter.TryGetValue(preceding, out var list)) insertAfter[preceding] = list = [];
            list.Add(match);
        }

        var review = new List<RowMatch>(matches.Count);
        review.AddRange(ordered.Where(match => match.IsHeader));
        if (insertAfter.TryGetValue(0, out var leading)) review.AddRange(leading);
        foreach (var match in ordered.Where(match => !match.IsHeader))
        {
            review.Add(match);
            if (insertAfter.TryGetValue(match.Id, out var added)) review.AddRange(added);
        }
        review.AddRange(matches.Where(match => !match.IsHeader && match.Positions.Mine == 0 && match.Positions.Theirs == 0));
        return review;

        void Assign(int index, Side side, int row)
        {
            var match = matches[index];
            matches[index] = match with { Positions = match.Positions.With(side, row) };
        }
    }

    private void MatchRowsByContent(int[] mine, int[] theirs, List<RowMatch> matches, CancellationToken token)
    {
        var shared = Columns.Where(column => column.Positions.Mine > 0 && column.Positions.Theirs > 0).ToArray();
        var mineKeys = RowContents(Side.Mine, mine, shared, token);
        var theirKeys = RowContents(Side.Theirs, theirs, shared, token);
        var uniqueMine = UniquePositions(mineKeys, token);
        var uniqueTheirs = UniquePositions(theirKeys, token);
        var candidates = new List<(int Mine, int Theirs)>();
        for (var index = 0; index < mine.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            if (mineKeys[index] is { } key && uniqueMine[key] == index &&
                uniqueTheirs.TryGetValue(key, out var other) && other >= 0)
                candidates.Add((index, other));
        }
        // Keep the longest set of unique matches that preserves the row order on both sides.
        var outOfOrder = OrderChanges.Moved(candidates, pair => pair.Theirs).ToHashSet();
        var anchors = candidates.Where(pair => !outOfOrder.Contains(pair)).Append((Mine: mine.Length, Theirs: theirs.Length));

        var left = 0;
        var right = 0;
        var offset = 0;
        foreach (var anchor in anchors)
        {
            // Equal rows next to an anchor can also be paired when their contents are repeated elsewhere.
            while (left < anchor.Mine && right < anchor.Theirs && SameContent(left, right))
                AddEqual();
            var leftEnd = anchor.Mine;
            var rightEnd = anchor.Theirs;
            while (left < leftEnd && right < rightEnd && SameContent(leftEnd - 1, rightEnd - 1))
            {
                leftEnd--;
                rightEnd--;
            }

            // Compare unmatched rows by their physical positions relative to the preceding equal row.
            while (left < leftEnd || right < rightEnd)
            {
                var leftPosition = left < leftEnd ? mine[left] + offset : int.MaxValue;
                var rightPosition = right < rightEnd ? theirs[right] : int.MaxValue;
                Add(leftPosition <= rightPosition ? mine[left++] : 0,
                    rightPosition <= leftPosition ? theirs[right++] : 0);
            }
            while (left < anchor.Mine) AddEqual();
            if (left < mine.Length) AddEqual();
        }

        bool SameContent(int mineIndex, int theirIndex)
        {
            token.ThrowIfCancellationRequested();
            return mineKeys[mineIndex] is { } key && key.Equals(theirKeys[theirIndex]);
        }

        void AddEqual()
        {
            offset = theirs[right] - mine[left];
            Add(mine[left++], theirs[right++]);
        }

        void Add(int mineRow, int theirRow)
        {
            token.ThrowIfCancellationRequested();
            matches.Add(new(matches.Count + 1, new(0, mineRow, theirRow), false));
        }
    }

    private RecordKey<(int Column, CellValue Value)>?[] RowContents(Side side, int[] rows, ColumnMatch[] shared,
        CancellationToken token)
    {
        var columns = shared.ToDictionary(column => column.Positions[side], column => column.Id);
        var entries = new Dictionary<int, List<(int Column, CellValue Value)>>();
        foreach (var (address, value) in Data[side]!.Cells)
        {
            token.ThrowIfCancellationRequested();
            if (address.Row < Rules.DataStart || value.Kind == CellKind.Blank ||
                !columns.TryGetValue(address.Column, out var column)) continue;
            if (!entries.TryGetValue(address.Row, out var cells)) entries[address.Row] = cells = [];
            cells.Add((column, value));
        }
        return rows.Select(row => entries.TryGetValue(row, out var cells)
            ? new RecordKey<(int Column, CellValue Value)>(cells.OrderBy(cell => cell.Column).ToArray()) : null).ToArray();
    }

    private static Dictionary<RecordKey<T>, int> UniquePositions<T>(RecordKey<T>?[] keys, CancellationToken token)
        where T : IEquatable<T>
    {
        var positions = new Dictionary<RecordKey<T>, int>();
        for (var index = 0; index < keys.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            if (keys[index] is { } key && !positions.TryAdd(key, index)) positions[key] = -1;
        }
        return positions;
    }

    private sealed class RecordKey<T>(T[] values) : IEquatable<RecordKey<T>> where T : IEquatable<T>
    {
        private T[] Values { get; } = values;
        public bool Equals(RecordKey<T>? other) => other is not null && Values.AsSpan().SequenceEqual(other.Values);
        public override bool Equals(object? obj) => obj is RecordKey<T> other && Equals(other);
        public override int GetHashCode()
        {
            var hash = new HashCode();
            foreach (var value in Values) hash.Add(value);
            return hash.ToHashCode();
        }
    }
}

public static class OrderChanges
{
    public static IEnumerable<T> Moved<T>(IReadOnlyList<T> ordered, Func<T, int> otherPosition)
    {
        var tails = new int[ordered.Count];
        var previous = new int[ordered.Count];
        var length = 0;
        for (var index = 0; index < ordered.Count; index++)
        {
            var left = 0;
            var right = length;
            var position = otherPosition(ordered[index]);
            while (left < right)
            {
                var middle = (left + right) / 2;
                if (otherPosition(ordered[tails[middle]]) < position) left = middle + 1;
                else right = middle;
            }
            previous[index] = left > 0 ? tails[left - 1] : -1;
            tails[left] = index;
            if (left == length) length++;
        }
        var stable = new HashSet<int>();
        for (var index = length == 0 ? -1 : tails[length - 1]; index >= 0; index = previous[index]) stable.Add(index);
        return ordered.Where((_, index) => !stable.Contains(index));
    }
}
