using ExcelSeqEditor.Core;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;

[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("ExcelSeqEditor.Tests")]

namespace ExcelSeqEditor;

public partial class MainWindow
{
    const string MethodFormat = "ExcelSeqEditor.Method";
    const string StepFormat = "ExcelSeqEditor.Step";
    sealed record PaletteItem(string Name, string Category, string Hint);
    ListCollectionView? methodView;
    Point press;
    string? pressedMethod;
    Step? pressedStep, movingStep;
    Point stepPress;
    DropLine? marker;
    long lastScroll;

    void BuildPalette()
    {
        var items = new List<PaletteItem>();
        foreach (var m in catalog.ByName.Values)
            items.Add(new(m.Name, m.Category, (m.Description + "\n" + m.Example()).Trim()));
        foreach (var name in Plan.Projects.SelectMany(p => p.Steps).Select(s => s.Method)
            .Where(t => !string.IsNullOrWhiteSpace(t) && !catalog.ByName.ContainsKey(t)).Distinct().Order())
            items.Add(new(name, "未定义（原文）", "序列中存在此步骤，可在 Method 管理中添加定义"));
        methodView = new ListCollectionView(items);
        methodView.GroupDescriptions.Add(new PropertyGroupDescription(nameof(PaletteItem.Category)));
        Palette.ItemsSource = methodView;
        ApplyFilter();
    }
    void ApplyFilter()
    {
        if (methodView == null) return;
        string query = FilterMethods.Text.Trim();
        methodView.Filter = value => value is PaletteItem item &&
            (item.Name.Contains(query, StringComparison.OrdinalIgnoreCase) || item.Category.Contains(query, StringComparison.OrdinalIgnoreCase));
        Palette.SelectedIndex = query.Length > 0 && methodView.Count > 0 ? 0 : -1;
        if (Palette.SelectedItem != null) Palette.ScrollIntoView(Palette.SelectedItem);
    }
    void FilterChanged(object sender, TextChangedEventArgs e) => ApplyFilter();
    void ClearFilter(object sender, RoutedEventArgs e) => FilterMethods.Clear();

    void InsertKey(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter || Palette.SelectedItem is not PaletteItem item) return;
        e.Handled = true;
        InsertMethod(item.Name, Steps.SelectedIndex + 1);
    }
    void PaletteDown(object sender, MouseButtonEventArgs e)
    {
        pressedMethod = null;
        if (e.OriginalSource is not DependencyObject source ||
            ItemsControl.ContainerFromElement(Palette, source) is not ListBoxItem { DataContext: PaletteItem item }) return;
        if (e.ClickCount == 2)
        {
            e.Handled = true;
            InsertMethod(item.Name, Steps.SelectedIndex + 1);
            return;
        }
        press = e.GetPosition(Palette);
        pressedMethod = item.Name;
    }
    void PaletteMove(object sender, MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed) { pressedMethod = null; return; }
        if (pressedMethod == null) return;
        var distance = e.GetPosition(Palette) - press;
        if (Math.Abs(distance.X) < SystemParameters.MinimumHorizontalDragDistance &&
            Math.Abs(distance.Y) < SystemParameters.MinimumVerticalDragDistance) return;
        var data = new DataObject(MethodFormat, pressedMethod);
        pressedMethod = null;
        try { DragDrop.DoDragDrop(Palette, data, DragDropEffects.Copy); }
        finally { HideMarker(); }
    }

    internal static Step? DragSource(DependencyObject? element)
    {
        while (element is Visual)
        {
            if (element is ButtonBase or ScrollBar or DataGridColumnHeader) return null;
            if (element is DataGridCell cell)
                return cell.Column.DisplayIndex == 1 ? null : cell.DataContext as Step;
            element = VisualTreeHelper.GetParent(element);
        }
        return null;
    }

    void StepDown(object sender, MouseButtonEventArgs e)
    {
        pressedStep = e.ClickCount == 1 ? DragSource(e.OriginalSource as DependencyObject) : null;
        stepPress = e.GetPosition(Steps);
    }

    void StepUp(object sender, MouseButtonEventArgs e) => pressedStep = null;

    void StepMove(object sender, MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed) { pressedStep = null; return; }
        if (pressedStep is not { } source || Steps.Items.Count < 2 || Steps.SelectedItem != source) return;
        if (Math.Abs(e.GetPosition(Steps).Y - stepPress.Y) < SystemParameters.MinimumVerticalDragDistance) return;
        e.Handled = true;
        pressedStep = null;
        if (Steps.IsMouseCaptureWithin) Mouse.Capture(null);
        movingStep = source;
        try
        {
            var data = new DataObject(StepFormat, source.Id.ToString());
            DragDrop.DoDragDrop(Steps, data, DragDropEffects.Move);
        }
        finally
        {
            movingStep = null;
            HideMarker();
        }
    }

    internal void InsertMethod(string name, int index)
    {
        if (project == null || methodView == null ||
            !methodView.SourceCollection.Cast<PaletteItem>().Any(i => i.Name == name)) return;
        var added = new Step();
        added.Cells[1] = added.Cells[2] = name;
        added.Cells[7] = catalog.ByName.GetValueOrDefault(name)?.Example() ?? "";
        index = Math.Clamp(index, 0, project.Steps.Count);
        project.Steps.Insert(index, added);
        Changed();
        BindProjects(project, index);
        Settings.SelectedIndex = name == "NumTest" ? 1 : 0;
        Status.Text = $"已在 {project.Sheet} 第 {index + 1} 步插入 {name}，请确认参数。";
    }

    // The hit test is based on visible row geometry, independent of Excel Index and scrolling.
    internal (int index, double y) InsertionAt(Point point)
    {
        if (point.Y < Steps.ColumnHeaderHeight || point.Y >= Steps.ActualHeight || point.X < 0 || point.X >= Steps.ActualWidth)
            return (-1, 0);
        if (Steps.Items.Count == 0) return (0, Steps.ColumnHeaderHeight + 1);
        var presenter = Descendant<DataGridRowsPresenter>(Steps);
        if (presenter == null) return (-1, 0);
        double bottom = 0;
        int last = -1;
        // Only inspect realized rows. Cells, checkboxes and text all share the same hit area.
        foreach (var row in presenter.Children.OfType<DataGridRow>())
        {
            double top = row.TranslatePoint(new Point(), Steps).Y;
            int index = row.GetIndex();
            if (index < 0 || row.ActualHeight <= 0 || top + row.ActualHeight <= Steps.ColumnHeaderHeight) continue;
            if (index > last) { last = index; bottom = top + row.ActualHeight; }
            if (point.Y < top || point.Y >= top + row.ActualHeight) continue;
            bool after = point.Y >= top + row.ActualHeight / 2;
            return (index + (after ? 1 : 0), after ? top + row.ActualHeight : top);
        }
        if (last == Steps.Items.Count - 1 && point.Y >= bottom) return (Steps.Items.Count, bottom);
        return (-1, 0);
    }
    static T? Descendant<T>(DependencyObject root) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is T found) return found;
            if (Descendant<T>(child) is T nested) return nested;
        }
        return null;
    }
    DragDropEffects DropEffect(IDataObject data)
    {
        if (movingStep != null && data.GetData(StepFormat) is string id && id == movingStep.Id.ToString())
            return DragDropEffects.Move;
        return data.GetDataPresent(MethodFormat) ? DragDropEffects.Copy : DragDropEffects.None;
    }

    void StepsOver(object sender, DragEventArgs e)
    {
        var effect = DropEffect(e.Data);
        if (effect == DragDropEffects.None) return;
        e.Handled = true;
        var point = e.GetPosition(Steps);
        if (Environment.TickCount64 - lastScroll > 140 &&
            (point.Y < Steps.ColumnHeaderHeight + 14 || point.Y > Steps.ActualHeight - 26))
        {
            var scroll = Descendant<ScrollViewer>(Steps);
            if (point.Y < Steps.ColumnHeaderHeight + 14) scroll?.LineUp(); else scroll?.LineDown();
            lastScroll = Environment.TickCount64;
            Steps.UpdateLayout();
        }
        var (index, y) = InsertionAt(point);
        if (index < 0 || effect == DragDropEffects.Move && !stepList.CanMoveTo(movingStep!, index))
        {
            e.Effects = DragDropEffects.None;
            HideMarker();
            return;
        }
        e.Effects = effect;
        if (marker == null && AdornerLayer.GetAdornerLayer(Steps) is AdornerLayer layer)
        {
            marker = new DropLine(Steps);
            layer.Add(marker);
        }
        if (marker != null) { marker.Y = y; marker.InvalidateVisual(); }
    }
    void StepsLeave(object sender, DragEventArgs e) => HideMarker();
    void HideMarker()
    {
        if (marker == null) return;
        AdornerLayer.GetAdornerLayer(Steps)?.Remove(marker);
        marker = null;
    }
    void StepsDrop(object sender, DragEventArgs e)
    {
        var effect = DropEffect(e.Data);
        if (effect == DragDropEffects.None) return;
        e.Handled = true;
        HideMarker();
        var (index, _) = InsertionAt(e.GetPosition(Steps));
        e.Effects = DragDropEffects.None;
        if (index < 0) return;
        if (effect == DragDropEffects.Move && movingStep is { } source)
        {
            int previous = source.Position;
            if (!stepList.MoveTo(source, index)) return;
            e.Effects = DragDropEffects.Move;
            Status.Text = $"已将“{source.Name}”从第 {previous} 步移动到第 {source.Position} 步，尚未保存。";
        }
        else if (e.Data.GetData(MethodFormat) is string name)
        {
            InsertMethod(name, index);
            e.Effects = DragDropEffects.Copy;
        }
    }
    sealed class DropLine : Adorner
    {
        public double Y { get; set; }
        public DropLine(UIElement target) : base(target) { IsHitTestVisible = false; }
        protected override void OnRender(DrawingContext dc)
        {
            var pen = new Pen(Brushes.DodgerBlue, 3);
            dc.DrawLine(pen, new Point(4, Y), new Point(ActualWidth - 4, Y));
            dc.DrawEllipse(pen.Brush, null, new Point(5, Y), 4, 4);
        }
    }
}
