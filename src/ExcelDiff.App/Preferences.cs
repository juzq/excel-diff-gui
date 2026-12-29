using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using ExcelDiff.Core;
using ExcelDiff.OpenXml;

namespace ExcelDiff.App;

internal sealed class Preferences
{
    private readonly string directory = Environment.GetEnvironmentVariable("EXCELDIFF_SETTINGS_DIR") ??
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelDiff", "matching");

    public AppearanceMode GetAppearance() => Read<string>(AppearancePath) switch
    {
        nameof(AppearanceMode.Light) => AppearanceMode.Light,
        nameof(AppearanceMode.Dark) => AppearanceMode.Dark,
        _ => AppearanceMode.System
    };

    public void SaveAppearance(AppearanceMode mode) => Write(AppearancePath, mode.ToString());

    public MatchRules? Get(BySide<WorkbookFile?> files, SheetMatch sheet, CancellationToken token)
    {
        var rule = Read<StoredRule>(RulePath(files, sheet));
        return rule is not null && rule.HeaderFingerprint == Fingerprint(sheet, rule.Rules.HeaderRows, token)
            ? rule.Rules : null;
    }

    public void Put(BySide<WorkbookFile?> files, SheetMatch sheet, MatchRules rules) =>
        Write(RulePath(files, sheet), new StoredRule(Fingerprint(sheet, rules.HeaderRows, default), rules));

    public List<SheetMatch> MatchSheets(BySide<WorkbookFile?> files, BySide<WorkbookFile?> inputs)
    {
        var sources = files.Select<IReadOnlyList<SheetSource>>(file => file?.Sheets ?? []);
        var matches = SheetMatch.Match(sources);
        var saved = Read<BySide<string?>[]>(SheetPath(inputs));
        if (saved is null) return matches;
        foreach (var names in saved)
        {
            SheetSource? Find(Side side) => sources[side].FirstOrDefault(source =>
                string.Equals(source.Name, names[side], StringComparison.OrdinalIgnoreCase));
            var grouping = new BySide<SheetSource?>(Find(Side.Base), Find(Side.Mine), Find(Side.Theirs));
            if (new[] { Side.Base, Side.Mine, Side.Theirs }.Any(side => names[side] is not null && grouping[side] is null)) continue;
            matches = Pair(matches, grouping);
        }
        return matches;
    }

    public void SaveSheets(BySide<WorkbookFile?> files, IEnumerable<SheetMatch> matches) =>
        Write(SheetPath(files), matches.Where(match => new[] { match.Sources.Base, match.Sources.Mine, match.Sources.Theirs }
            .OfType<SheetSource>().Select(source => source.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() > 1)
            .Select(match => match.Sources.Select(source => source?.Name)).ToArray());

    public static List<SheetMatch> Pair(IReadOnlyList<SheetMatch> existing, BySide<SheetSource?> pair)
    {
        var members = new[] { pair.Base, pair.Mine, pair.Theirs }.OfType<SheetSource>().ToHashSet();
        var results = new List<SheetMatch>();
        var added = false;
        foreach (var match in existing)
        {
            var original = match.Sources;
            var other = original.Select(source => source is not null && members.Contains(source) ? null : source);
            if (other == original) { results.Add(match); continue; }
            if (!added)
            {
                results.Add(new(pair));
                added = true;
            }
            if (other.Base is not null || other.Mine is not null || other.Theirs is not null)
                results.Add(new(other));
        }
        return results;
    }

    private T? Read<T>(string path) where T : class
    {
        try { return File.Exists(path) ? JsonSerializer.Deserialize<T>(File.ReadAllText(path)) : null; }
        catch (Exception error) when (error is IOException or JsonException or UnauthorizedAccessException) { return null; }
    }

    private void Write<T>(string path, T value)
    {
        Directory.CreateDirectory(directory);
        var temporary = Path.Combine(directory, $"{Guid.NewGuid():N}.tmp");
        try
        {
            File.WriteAllText(temporary, JsonSerializer.Serialize(value));
            File.Move(temporary, path, overwrite: true);
        }
        finally
        {
            if (File.Exists(temporary)) File.Delete(temporary);
        }
    }

    private string AppearancePath => Path.Combine(directory, "appearance.json");
    private string RulePath(BySide<WorkbookFile?> files, SheetMatch match) => Path.Combine(directory,
        "rule-" + Hash(new { Files = WorkbookKey(files), Sheets = match.Sources.Select(source => source?.Name.ToUpperInvariant()) }) + ".json");
    private string SheetPath(BySide<WorkbookFile?> files) => Path.Combine(directory, "sheets-" + Hash(WorkbookKey(files)) + ".json");
    private static BySide<string?> WorkbookKey(BySide<WorkbookFile?> files) =>
        files.Select(file => file is null ? null : LogicalName(file.Path).ToUpperInvariant());

    internal static string LogicalName(string input)
    {
        var name = Path.GetFileName(input);
        var xlsx = name.IndexOf(".xlsx", StringComparison.OrdinalIgnoreCase);
        if (xlsx >= 0) name = name[..xlsx];
        else name = Path.GetFileNameWithoutExtension(name);
        return Regex.Replace(name, @"(?:[-._ ](?:rev|r)\d+|\s*\(\d+\)|[-._](?:working|base|mine|theirs))+$",
            "", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    private static string Fingerprint(SheetMatch sheet, int headers, CancellationToken token)
    {
        var data = sheet.Sources.Select(source => source?.Load(token));
        return Hash(data.Select(source => source?.Cells.Where(cell => cell.Key.Row <= headers)
            .OrderBy(cell => cell.Key.Row).ThenBy(cell => cell.Key.Column)
            .Select(cell => new { cell.Key.Row, cell.Key.Column, cell.Value.Kind, cell.Value.Data }).ToArray()));
    }

    private static string Hash<T>(T payload) => Convert.ToHexString(SHA256.HashData(
        Encoding.UTF8.GetBytes(JsonSerializer.Serialize(payload))));

    private sealed record StoredRule(string HeaderFingerprint, MatchRules Rules);
}
