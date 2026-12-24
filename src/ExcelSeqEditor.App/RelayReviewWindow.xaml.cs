using ExcelSeqEditor.Core;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace ExcelSeqEditor;

public partial class RelayReviewWindow : Window
{
    readonly IReadOnlyList<Project> projects;
    readonly RelayMap map;
    RelayReview? report;
    bool choosing = true;
    internal RelayClosure? Target { get; private set; }

    internal RelayReviewWindow(IReadOnlyList<Project> projects, IEnumerable<Project> selected, RelayMap map)
    {
        InitializeComponent();
        this.projects = projects;
        this.map = map;
        Width = Math.Min(Width, SystemParameters.WorkArea.Width);
        Height = Math.Min(Height, SystemParameters.WorkArea.Height);
        Sheets.ItemsSource = projects;
        SelectSheets(selected);
    }

    void SelectSheets(IEnumerable<Project> selection)
    {
        choosing = true;
        Sheets.UnselectAll();
        foreach (var project in selection) Sheets.SelectedItems.Add(project);
        choosing = false;
        Analyze();
    }
    void Choose(object sender, RoutedEventArgs e) => SelectSheets(((Button)sender).Tag switch
    {
        "all" => projects,
        "enabled" => projects.Where(p => p.Enabled),
        _ => []
    });
    void SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (!choosing) Analyze();
    }
    void PreviewChanged(object sender, RoutedEventArgs e)
    {
        if (!choosing) Analyze();
    }
    void Analyze()
    {
        var selected = Sheets.SelectedItems.Cast<Project>().ToHashSet();
        SelectionTitle.Text = $"工作表    {selected.Count} / {projects.Count}";
        var ordered = projects.Where(selected.Contains).ToArray();
        ExecutionOrder.Text = "执行顺序：" + string.Join("  →  ", ordered.Select(p => p.Sheet));
        ExecutionOrder.ToolTip = ExecutionOrder.Text;
        ExecutionOrder.Visibility = ordered.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        report = RelayReview.Analyze(ordered, map, IgnoreAllOff.IsChecked == true);
        var notes = new List<string>(report.Warnings);
        bool needsReview = report.SequenceEnd.Any(h => h.Mapping != "");
        MapColumn.Visibility = needsReview ? Visibility.Visible : Visibility.Collapsed;
        NoteColumn.Visibility = report.SequenceEnd.Any(h => h.Comment != "") ? Visibility.Visible : Visibility.Collapsed;
        if (needsReview)
            notes.Add("部分通道未映射、停用或为 NC。请在“工具 → 继电器工站管理”中核对。");
        Warnings.Text = string.Join(Environment.NewLine, notes);
        WarningPanel.Visibility = notes.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
        Filter();
    }
    void FilterChanged(object sender, RoutedEventArgs e) => Filter();
    void Filter()
    {
        if (report == null) return;
        var rows = report.SequenceEnd;
        string query = Query.Text.Trim();
        var visible = rows.Where(h => query == "" ||
            $"{h.Sheet} {h.StepName} {h.Station} {h.Module} {h.Address} {h.Signal} {h.Description} {h.Comment} {h.Mapping}"
            .Contains(query, StringComparison.OrdinalIgnoreCase)).ToList();
        Results.ItemsSource = visible;
        string mode = IgnoreAllOff.IsChecked == true ? $"模拟移除 {report.AllOffCount} 条 DOOFF All（未修改工作簿）" :
            report.LastAllOff != null ? $"最后全断：{report.LastAllOff}" : "按当前步骤推算";
        string count = report.Warnings.Count == 0 ? "最终闭合" : "可确认闭合";
        Summary.Text = $"{mode}    ·    {count} {rows.Count} 路" +
            (query == "" ? "" : $"    ·    搜索匹配 {visible.Count} 路");
        Empty.Text = Sheets.SelectedItems.Count == 0 ? "请在左侧勾选工作表" :
            rows.Count > 0 ? "没有匹配的记录" :
            report.Warnings.Count > 0 ? "没有可确认仍闭合的通道，请核对下方异常步骤" :
            report.LastAllOff != null ? "最后一次全断后，没有通道保持置 1" : "所选步骤执行后，没有通道保持置 1";
        Empty.Visibility = visible.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
    }
    void Locate(object sender, MouseButtonEventArgs e)
    {
        if (e.OriginalSource is not DependencyObject source ||
            ItemsControl.ContainerFromElement(Results, source) is not DataGridRow { Item: RelayClosure row }) return;
        Target = row;
        DialogResult = true;
    }
}
