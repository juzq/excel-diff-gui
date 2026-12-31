using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using ExcelDiff.Core;

namespace ExcelDiff.App;

public partial class MainWindow
{
    private static readonly DependencyProperty SelectedHeadersProperty = DependencyProperty.Register(
        "SelectedHeaders", typeof(IReadOnlySet<ChangeTarget>), typeof(MainWindow));

    private IReadOnlySet<ChangeTarget>? SelectedHeaders =>
        (IReadOnlySet<ChangeTarget>?)GetValue(SelectedHeadersProperty);

    private ChangeTarget? headerAnchor;
    private Style? selectedRowHeaderStyle;
    private Style? selectedColumnHeaderStyle;

    private void ClearHeaderSelection()
    {
        headerAnchor = null;
        ClearValue(SelectedHeadersProperty);
    }

    private void OnSelectHeader(object sender, MouseButtonEventArgs e)
    {
        if (work is not null || sender is not DataGrid grid || e.OriginalSource is not DependencyObject clicked ||
            GetChangeTarget(clicked) is not { } target) return;
        if (target.Scope is not (ChangeScope.Row or ChangeScope.Column))
        {
            if (SelectedHeaders is not null)
            {
                ResetSelection();
                UpdateSelection();
            }
            return;
        }

        SelectHeader(grid, target, Keyboard.Modifiers);
        e.Handled = true;
    }

    private void SelectHeader(DataGrid grid, ChangeTarget target, ModifierKeys modifiers)
    {
        var control = modifiers.HasFlag(ModifierKeys.Control);
        var selected = control && headerAnchor?.Scope == target.Scope && SelectedHeaders is { } previous
            ? new HashSet<ChangeTarget>(previous) : [];
        if (modifiers.HasFlag(ModifierKeys.Shift) && headerAnchor is { } anchor && anchor.Scope == target.Scope)
        {
            ChangeTarget[] visible = target.Scope == ChangeScope.Row
                ? grid.Items.OfType<GridRow>().Select(row => new ChangeTarget(ChangeScope.Row, row.Row.Id)).ToArray()
                : grid.Columns.OfType<ComparisonColumn>().Where(column => column.ColumnId > 0 &&
                    column.Visibility == Visibility.Visible).OrderBy(column => column.DisplayIndex)
                    .Select(column => new ChangeTarget(ChangeScope.Column, Column: column.ColumnId)).ToArray();
            var start = Array.IndexOf(visible, anchor);
            var end = Array.IndexOf(visible, target);
            if (start >= 0 && end >= 0)
            {
                for (var index = Math.Min(start, end); index <= Math.Max(start, end); index++)
                    selected.Add(visible[index]);
            }
            else
            {
                headerAnchor = target;
                selected.Add(target);
            }
        }
        else
        {
            headerAnchor = target;
            if (!selected.Remove(target)) selected.Add(target);
        }

        SetValue(SelectedHeadersProperty, selected);
        var active = selected.Contains(target) ? target : selected.FirstOrDefault();
        selectedRow = active.Row;
        selectedColumn = active.Column;
        selectedTarget = selected.Count > 0 ? active : null;
        syncingCells = true;
        try
        {
            foreach (var pane in Grids)
            {
                pane.CurrentCell = default;
                pane.SelectedCells.Clear();
            }
        }
        finally { syncingCells = false; }
        UpdateSelection();
    }

    private DataTrigger HeaderSelectionTrigger(ChangeScope scope, string idPath)
    {
        var binding = new MultiBinding { Converter = new HeaderSelectionConverter(scope) };
        binding.Bindings.Add(new Binding { Source = this, Path = new PropertyPath(SelectedHeadersProperty) });
        binding.Bindings.Add(new Binding(idPath) { RelativeSource = RelativeSource.Self });
        return new DataTrigger
        {
            Binding = binding,
            Value = true,
            Setters =
            {
                new Setter(Control.BorderBrushProperty, new DynamicResourceExtension("Accent")),
                new Setter(Control.BorderThicknessProperty, new Thickness(2))
            }
        };
    }

    private sealed class HeaderSelectionConverter(ChangeScope scope) : IMultiValueConverter
    {
        public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture) =>
            values[0] is IReadOnlySet<ChangeTarget> selected && values[1] is int id &&
            selected.Contains(scope == ChangeScope.Row ? new(scope, Row: id) : new(scope, Column: id));

        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) =>
            throw new NotSupportedException();
    }
}
