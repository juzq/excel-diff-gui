using System.Windows;
using System.Windows.Controls;
using ExcelDiff.Core;

namespace ExcelDiff.App;

internal static class Dialogs
{
    internal enum UnsavedChoice { Save, Discard, Cancel }

    internal static UnsavedChoice ConfirmUnsaved(Window owner, string action, IReadOnlyList<string>? temporaryPaths = null)
    {
        var warn = temporaryPaths is { Count: > 0 };
        var dialog = warn ? TemporaryFilesDialog(owner, "疑似临时文件 · 有未保存的改动", temporaryPaths!) :
            new Form(owner, "有未保存的改动", 460, 225);
        dialog.Hint($"请选择保存或放弃当前改动后{action}。");
        var choice = UnsavedChoice.Cancel;
        var discard = new Button { Content = "放弃改动", Padding = new(12, 5, 12, 5), Margin = new(0, 0, 8, 0) };
        discard.Click += (_, _) =>
        {
            choice = UnsavedChoice.Discard;
            dialog.DialogResult = false;
        };
        dialog.Finish(warn ? "继续保存" : "保存", () => choice = UnsavedChoice.Save, discard, defaultToCancel: warn);
        dialog.ShowDialog();
        return choice;
    }

    internal static bool ConfirmTemporaryFiles(Window owner, IReadOnlyList<string> paths, string proceed)
    {
        var dialog = TemporaryFilesDialog(owner, "疑似临时文件", paths);
        dialog.Finish(proceed, () => { }, defaultToCancel: true);
        return dialog.ShowDialog() == true;
    }

    private static Form TemporaryFilesDialog(Window owner, string title, IReadOnlyList<string> paths)
    {
        var dialog = new Form(owner, title, 560, 300);
        dialog.Hint("以下文件位于 Windows 临时目录，疑似是临时文件，随时可能被系统或来源程序清理。即使保存，改动也可能丢失。");
        foreach (var path in paths) dialog.Hint(path);
        return dialog;
    }

    internal static CellValue? EditCell(Window owner, string location, CellValue original)
    {
        var dialog = new Form(owner, "修改单元格", 560, 285);
        dialog.Hint(location);
        var editor = new TextBox
        {
            Text = original.EditText,
            AcceptsReturn = true, TextWrapping = TextWrapping.Wrap,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            MinHeight = 82, Padding = new(7)
        };
        dialog.Fields.Children.Add(editor);
        dialog.Hint("以 = 开头输入公式，以英文单引号开头保留为文本。清空内容可将单元格设为空白。");
        dialog.ContentRendered += (_, _) =>
        {
            editor.Focus();
            editor.SelectAll();
        };
        CellValue value = original;
        dialog.Finish("应用", () =>
        {
            if (editor.Text != original.EditText) value = CellValue.ParseEdit(editor.Text);
        });
        return dialog.ShowDialog() == true ? value : null;
    }

    internal static BySide<SheetSource?>? PairSheets(Window owner, IReadOnlyList<SheetMatch> matches, SheetMatch? current,
        bool threeWay)
    {
        var dialog = new Form(owner, "手工配对工作表", 600, threeWay ? 335 : 285);
        dialog.Hint("为改名的工作表选择对应版本。只选择一个版本可解除该工作表的现有配对。");
        var sources = new BySide<ComboBox?>();
        foreach (var side in threeWay ? new[] { Side.Base, Side.Mine, Side.Theirs } : [Side.Mine, Side.Theirs])
        {
            var available = matches.Select(match => match.Sources[side]).OfType<SheetSource>().ToArray();
            var choices = new[] { new SheetOption(null) }.Concat(available.Select(source => new SheetOption(source))).ToArray();
            var picker = dialog.Pick(Role(side, threeWay), choices);
            picker.SelectedIndex = Array.IndexOf(available, current?.Sources[side]) + 1;
            sources = sources.With(side, picker);
        }
        BySide<SheetSource?> result = default;
        dialog.Finish("应用配对", () =>
        {
            result = sources.Select(picker => (picker?.SelectedItem as SheetOption)?.Source);
            if (result.Base is null && result.Mine is null && result.Theirs is null)
                throw new ArgumentException("请选择至少一个版本的工作表。");
        });
        return dialog.ShowDialog() == true ? result : null;
    }

    internal static MatchRules? Match(Window owner, SheetAlignment sheet)
    {
        var dialog = new Form(owner, "表头、主键与列配对", 760, 690);
        var rules = sheet.Rules;
        var anchor = sheet.Data.Base is not null ? Side.Base : sheet.Data.Mine is not null ? Side.Mine : Side.Theirs;
        var threeWay = sheet.Data.Base is not null;
        var header = dialog.Text("表头行数", rules.HeaderRows.ToString());
        var start = dialog.Text("数据起始行", rules.DataStart.ToString());
        var mode = dialog.Pick("主键模式", new[] { "自动建议", "指定主键列", "按 Excel 行号" });
        mode.SelectedIndex = rules.KeyColumns is null ? 0 : rules.KeyColumns.Length > 0 ? 1 : 2;
        var keys = dialog.Text("主键列", rules.KeyColumns is { Length: > 0 }
            ? string.Join(", ", rules.KeyColumns.Select(Address.Letters)) : "");
        keys.ToolTip = "输入基准侧列字母。联合主键示例 A, B。";
        keys.IsEnabled = mode.SelectedIndex == 1;
        mode.SelectionChanged += (_, _) => keys.IsEnabled = mode.SelectedIndex == 1;
        dialog.Hint($"列字母以「{Role(anchor, threeWay)}」为基准。联合主键示例 A, B。");
        var names = new[] { Side.Base, Side.Mine, Side.Theirs }.Where(side => sheet.Data[side] is not null).ToArray();
        var candidates = sheet.Candidates.Append(sheet.Key).OfType<KeyCandidate>().DistinctBy(key =>
            string.Join(",", key.Columns)).ToArray();
        if (candidates.Length > 0)
        {
            var evidence = candidates.Select(candidate =>
            {
                var columns = string.Join(" + ", candidate.Columns.Select(id =>
                    $"{Address.Letters(sheet.ColumnsById[id].Positions[anchor])} {sheet.ColumnsById[id].Label}"));
                return columns + "  ·  " + (candidate.Unique ? candidate.Automatic ? "各版本唯一" : "各版本唯一，可手动选用" : string.Join("；", names.Select(side =>
                    $"{Role(side, threeWay)} 空键 {Rows(candidate.Empty[side])}，重复 {Rows(candidate.Duplicate[side])}")));
            }).ToArray();
            var picker = dialog.Pick("主键候选", new[] { "选择一个候选可填入主键列" }.Concat(evidence).ToArray());
            picker.SelectionChanged += (_, _) =>
            {
                if (picker.SelectedIndex <= 0) return;
                mode.SelectedIndex = 1;
                keys.Text = string.Join(", ", candidates[picker.SelectedIndex - 1].Columns.Select(Address.Letters));
            };
        }
        var controls = new Dictionary<Side, TextBox>();
        foreach (var side in names.Where(side => side != anchor))
        {
            var pairs = rules.ColumnPairs?.GetValueOrDefault(side);
            controls.Add(side, dialog.Text($"{Role(side, threeWay)}列配对", pairs is null ? "" :
                string.Join(", ", pairs.Select(pair => Address.Letters(pair.Key) + "=" + Address.Letters(pair.Value)))));
        }
        dialog.Hint("人工配对示例 B=D, F=E。等号左侧为基准列，右侧为该版本列。清空即恢复自动匹配。");
        var list = new TextBox
        {
            IsReadOnly = true, AcceptsReturn = true, TextWrapping = TextWrapping.NoWrap, MinHeight = 160, MaxHeight = 235,
            FontFamily = new("Consolas, Microsoft YaHei UI"), VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto, Margin = new(0, 6, 0, 0),
            Text = string.Join(Environment.NewLine, sheet.Columns.Select(column => string.Join("   |   ", names.Select(side =>
                $"{Role(side, threeWay)} {Address.Letters(column.Positions[side]),-3} " +
                (column.Positions[side] == 0 ? "缺少" : column.Labels[side])))))
        };
        dialog.Fields.Children.Add(list);
        MatchRules? result = null;
        dialog.Finish("应用匹配规则", () =>
        {
            if (!int.TryParse(header.Text, out var headerRows) || !int.TryParse(start.Text, out var dataStart) ||
                headerRows < 0 || dataStart <= headerRows || dataStart > Address.MaxRow)
                throw new ArgumentException("请输入有效的表头行数和数据起始行号。");
            int[]? key = mode.SelectedIndex switch
            {
                0 => null, 1 => Pieces(keys.Text).Select(ColumnNumber).ToArray(), _ => []
            };
            if (mode.SelectedIndex == 1 && key?.Length == 0) throw new ArgumentException("请输入至少一个主键列。");
            var mappings = new Dictionary<Side, Dictionary<int, int>>();
            foreach (var (side, input) in controls)
            {
                var values = new Dictionary<int, int>();
                foreach (var expression in Pieces(input.Text))
                {
                    var parts = expression.Split('=', StringSplitOptions.TrimEntries);
                    if (parts.Length != 2 || !values.TryAdd(ColumnNumber(parts[0]), ColumnNumber(parts[1])))
                        throw new ArgumentException($"无法读取列配对「{expression}」。示例 B=D。");
                }
                if (values.Count > 0) mappings.Add(side, values);
            }
            result = new(headerRows, dataStart, key, mappings);
        });
        return dialog.ShowDialog() == true ? result : null;
    }

    private static string Role(Side side, bool threeWay) => side switch
    {
        Side.Base => "共同原版", Side.Mine => threeWay ? "我的版本" : "左侧", _ => threeWay ? "对方版本" : "右侧"
    };

    private static string[] Pieces(string text) => text.Split([',', '，', '\r', '\n'],
        StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    private static int ColumnNumber(string letters)
    {
        if (letters.Length is < 1 or > 3 || !letters.All(char.IsAsciiLetter) ||
            Address.ColumnNumber(letters) is var number && number > Address.MaxColumn)
            throw new ArgumentException($"列字母「{letters}」超出 Excel 范围。");
        return Address.ColumnNumber(letters);
    }

    private static string Rows(int[] rows) => rows.Length == 0 ? "无" : string.Join(", ", rows.Take(12)) +
        (rows.Length > 12 ? $"… 共 {rows.Length} 行" : "");

    private sealed record SheetOption(SheetSource? Source)
    {
        public override string ToString() => Source?.Name ?? "缺少";
    }

    private sealed class Form : Window
    {
        private readonly DockPanel container = new() { Margin = new(18) };

        public StackPanel Fields { get; } = new();

        public Form(Window owner, string title, int width, int height)
        {
            Owner = owner;
            Title = title;
            Width = width;
            Height = height;
            MaxHeight = SystemParameters.WorkArea.Height - 20;
            MinWidth = 430;
            MinHeight = 200;
            WindowStartupLocation = WindowStartupLocation.CenterOwner;
            Appearance.PrepareWindow(this);
            SetResourceReference(BackgroundProperty, "WindowBackground");
            SetResourceReference(ForegroundProperty, "Text");
            FontFamily = owner.FontFamily;
            FontSize = 13;
            ShowInTaskbar = false;
            Content = container;
        }

        public void Add(string title, UIElement editor)
        {
            var line = new DockPanel { Margin = new(0, 3, 0, 5) };
            var label = new TextBlock { Text = title, Width = 130, VerticalAlignment = VerticalAlignment.Center };
            DockPanel.SetDock(label, Dock.Left);
            line.Children.Add(label);
            line.Children.Add(editor);
            Fields.Children.Add(line);
        }

        public TextBox Text(string title, string value)
        {
            var box = new TextBox { Text = value, Padding = new(5), VerticalContentAlignment = VerticalAlignment.Center };
            Add(title, box);
            return box;
        }

        public ComboBox Pick<T>(string title, IReadOnlyList<T> choices)
        {
            var box = new ComboBox { ItemsSource = choices, SelectedIndex = 0, MinHeight = 28, MaxDropDownHeight = 340 };
            Add(title, box);
            return box;
        }

        public void Hint(string text)
        {
            var hint = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, Margin = new(0, 5, 0, 8) };
            hint.SetResourceReference(TextBlock.ForegroundProperty, "Muted");
            Fields.Children.Add(hint);
        }

        public void Finish(string done, Action action, Button? secondary = null, bool defaultToCancel = false)
        {
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new(0, 12, 0, 0) };
            DockPanel.SetDock(buttons, Dock.Bottom);
            var cancel = new Button
            {
                Content = "取消", IsCancel = true, IsDefault = defaultToCancel,
                Padding = new(12, 5, 12, 5), Margin = new(0, 0, 8, 0)
            };
            var accept = new Button
            {
                Content = done, IsDefault = !defaultToCancel, Padding = new(14, 5, 14, 5)
            };
            accept.SetResourceReference(BackgroundProperty, "Accent");
            accept.SetResourceReference(ForegroundProperty, "PrimaryText");
            accept.Click += (_, _) =>
            {
                try { action(); DialogResult = true; }
                catch (Exception error) when (error is ArgumentException or FormatException)
                {
                    MessageBox.Show(this, error.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            };
            buttons.Children.Add(cancel);
            if (secondary is not null) buttons.Children.Add(secondary);
            buttons.Children.Add(accept);
            container.Children.Add(buttons);
            container.Children.Add(new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = Fields });
        }
    }
}
