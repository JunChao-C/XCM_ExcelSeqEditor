using ExcelSeqEditor.Core;
using Microsoft.Win32;
using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace ExcelSeqEditor;

public partial class MainWindow
{
    void ManageMethods(object sender, RoutedEventArgs e) => Try(() =>
    {
        var manager = new MethodManager(store, catalog, book?.PathName) { Owner = this };
        if (manager.ShowDialog() == true) ApplyCatalog(manager.Result);
    });

    internal void ApplyCatalog(MethodCatalog updated)
    {
        catalog = updated;
        if (book != null)
        {
            FilterMethods.Clear();
            BuildPalette();
            editingRaw = false;
            Check();
            ShowEditor();
        }
        Status.Text = $"已应用 {catalog.ByName.Count} 种 Method。配置保存在 {store.FileName}";
        Status.ToolTip = store.FileName;
    }
}

public partial class MethodManager : Window
{
    readonly MethodStore store;
    readonly string? openWorkbook;
    readonly List<MethodDefinition> methods;
    readonly string start;
    readonly DispatcherTimer previewTimer = new() { Interval = TimeSpan.FromMilliseconds(170) };
    internal MethodCatalog Result { get; private set; }
    MethodDefinition? Current => List.SelectedItem as MethodDefinition;

    internal MethodManager(MethodStore storage, MethodCatalog initial, string? workbook)
    {
        InitializeComponent();
        Width = Math.Min(Width, SystemParameters.WorkArea.Width);
        Height = Math.Min(Height, SystemParameters.WorkArea.Height);
        store = storage;
        openWorkbook = workbook;
        Result = initial;
        start = initial.Json();
        methods = initial.ByName.Values.Select(MethodCatalog.Clone).ToList();
        Location.ToolTip = Location.Text = "本地配置    " + store.FileName;
        List.ItemsSource = methods;
        List.SelectedIndex = 0;
        previewTimer.Tick += (_, _) => UpdatePreview();
        void RefreshSoon(object? sender, RoutedEventArgs args)
        {
            if (args.OriginalSource == Preview) return;
            previewTimer.Stop();
            previewTimer.Start();
        }
        Form.AddHandler(TextBox.TextChangedEvent, new TextChangedEventHandler(RefreshSoon), true);
        Form.AddHandler(System.Windows.Controls.Primitives.Selector.SelectionChangedEvent, new SelectionChangedEventHandler(RefreshSoon), true);
        Form.AddHandler(CheckBox.CheckedEvent, new RoutedEventHandler(RefreshSoon), true);
        Form.AddHandler(CheckBox.UncheckedEvent, new RoutedEventHandler(RefreshSoon), true);
        Closed += (_, _) => previewTimer.Stop();
    }
    void Commit()
    {
        Fields.CommitEdit(DataGridEditingUnit.Cell, true);
        Fields.CommitEdit(DataGridEditingUnit.Row, true);
    }
    void UpdatePreview()
    {
        previewTimer.Stop();
        Preview.Foreground = System.Windows.Media.Brushes.DarkSlateGray;
        if (Current is not { } method) { Preview.Text = ""; return; }
        try
        {
            method.Validate();
            var raw = method.Example();
            Preview.Text = raw == "" ? "（空）" : raw;
        }
        catch (InvalidDataException ex)
        {
            Preview.Foreground = System.Windows.Media.Brushes.Firebrick;
            Preview.Text = ex.Message;
        }
    }
    void SelectMethod(object sender, SelectionChangedEventArgs e)
    {
        Form.DataContext = Current;
        Form.IsEnabled = Current != null;
        CountLabel.Text = $"Method   /   {methods.Count}";
        UpdatePreview();
    }
    void RefreshList(object sender, RoutedEventArgs e)
    {
        if (Current != null) List.Items.Refresh();
    }
    void Select(MethodDefinition? item)
    {
        List.Items.Refresh();
        List.SelectedItem = item;
        if (item != null) List.ScrollIntoView(item);
        CountLabel.Text = $"Method   /   {methods.Count}";
        UpdatePreview();
    }
    void ChangeList(object sender, RoutedEventArgs e)
    {
        Commit();
        var action = (string)((Button)sender).Tag;
        var current = Current;
        if (action == "delete")
        {
            if (current == null) return;
            if (MessageBox.Show(this, $"从配置中删除 {current.Name}？现有序列中的同名步骤仍按原文保留。", "删除定义",
               MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
            int index = List.SelectedIndex;
            methods.Remove(current);
            Select(methods.Count == 0 ? null : methods[Math.Min(index, methods.Count - 1)]);
            return;
        }
        var added = action == "copy" && current != null ? MethodCatalog.Clone(current) :
            new MethodDefinition { Name = "NewMethod", Parameters = [new()] };
        string basis = added.Name;
        int number = 1;
        while (methods.Any(m => m.Name.Equals(added.Name, StringComparison.OrdinalIgnoreCase))) added.Name = basis + "_" + number++;
        methods.Add(added);
        Select(added);
    }
    void ChangeParameter(object sender, RoutedEventArgs e)
    {
        if (Current is not { } current) return;
        Commit();
        var list = current.Parameters;
        int i = Fields.SelectedIndex;
        string action = (string)((Button)sender).Tag;
        if (action == "add")
        {
            int n = 1;
            while (list.Any(x => x.Key == "Param" + n)) n++;
            list.Add(new() { Key = "Param" + n });
            i = list.Count - 1;
        }
        else if (i < 0) return;
        else if (action == "delete") list.RemoveAt(i);
        else
        {
            int j = i + (action == "up" ? -1 : 1);
            if (j < 0 || j >= list.Count) return;
            (list[i], list[j]) = (list[j], list[i]);
            i = j;
        }
        Fields.Items.Refresh();
        Fields.SelectedIndex = Math.Min(i, list.Count - 1);
        if (Fields.SelectedItem != null) Fields.ScrollIntoView(Fields.SelectedItem);
        UpdatePreview();
    }
    void Perform(Action action)
    {
        try { Commit(); action(); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "配置未写入", MessageBoxButton.OK, MessageBoxImage.Warning); }
    }
    internal void SaveDraft()
    {
        Commit();
        var updated = new MethodCatalog(methods);
        store.Save(updated);
        Result = updated;
    }
    void Apply(object sender, RoutedEventArgs e) => Perform(() => { SaveDraft(); DialogResult = true; });
    void ConfirmExit(object? sender, CancelEventArgs e)
    {
        Commit();
        if (DialogResult != true && MethodCatalog.Serialize(methods) != start)
            e.Cancel = MessageBox.Show(this, "关闭后将放弃未应用的 Method 修改，确认关闭？", "尚未保存",
                MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes;
    }
    void Export(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var catalog = new MethodCatalog(methods);
        var dlg = new SaveFileDialog { Title = "导出当前定义", Filter = "JSON 配置|*.json|Excel 方法表|*.xlsx", FileName = "Methods", AddExtension = true };
        if (dlg.ShowDialog(this) != true) return;
        if (dlg.FileName.Equals(store.FileName, StringComparison.OrdinalIgnoreCase) ||
           dlg.FileName.Equals(openWorkbook, StringComparison.OrdinalIgnoreCase))
            throw new IOException("请选择新的导出路径，避免覆盖正在使用的配置或序列表。");
        MethodExchange.Export(catalog, dlg.FileName);
        Location.Text = "已导出    " + dlg.FileName;
    });
    internal List<MethodDefinition> ReadDraft(string file)
    {
        var imported = Path.GetExtension(file).Equals(".json", StringComparison.OrdinalIgnoreCase)
            ? MethodCatalog.FromJson(File.ReadAllText(file)).ByName.Values.ToList()
            : MethodExchange.ReadExcel(file, methods);
        if (imported.Count == 0) throw new InvalidDataException("没有可导入的 Method");
        var duplicate = imported.GroupBy(m => m.Name, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
        if (duplicate != null) throw new InvalidDataException($"导入文件中存在重名方法 {duplicate.Key}，请每种 Method 只保留一行。");
        return imported;
    }
    internal void MergeDraft(IEnumerable<MethodDefinition> selected)
    {
        var rows = selected.ToList();
        foreach (var m in rows)
        {
            int i = methods.FindIndex(old => old.Name.Equals(m.Name, StringComparison.OrdinalIgnoreCase));
            if (i < 0) methods.Add(m);
            else methods[i] = m;
        }
        Select(rows.FirstOrDefault() ?? Current);
        Location.Text = $"已将 {rows.Count} 项加入草稿，请核对后点击“保存并应用”。";
    }

    void Import(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var dlg = new OpenFileDialog { Title = "选择 Method 定义", Filter = "Excel / JSON|*.xlsx;*.json" };
        if (dlg.ShowDialog(this) != true) return;
        var imported = ReadDraft(dlg.FileName);
        var root = new DockPanel { Margin = new Thickness(16) };
        var dialog = new Window
        {
            Title = "导入预览",
            Owner = this,
            Width = Math.Min(915, ActualWidth),
            Height = Math.Min(610, ActualHeight),
            Content = root,
            WindowStartupLocation = WindowStartupLocation.CenterOwner
        };
        var info = new TextBlock { Text = "默认勾选新增项。勾选同名项将替换定义，已有步骤的参数保持原文。请核对参数类型和默认值，点击“保存并应用”后才写入本地。", TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 12) };
        DockPanel.SetDock(info, Dock.Top); root.Children.Add(info);
        var commands = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 12, 0, 0) };
        DockPanel.SetDock(commands, Dock.Bottom); root.Children.Add(commands);
        var panel = new StackPanel();
        var scroll = new ScrollViewer { Content = panel, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto };
        root.Children.Add(scroll);
        var checks = new List<(CheckBox Box, MethodDefinition Definition, bool Exists)>();
        foreach (var row in imported)
        {
            bool exists = methods.Any(old => old.Name.Equals(row.Name, StringComparison.OrdinalIgnoreCase));
            string hint = string.Join("   ", row.Parameters.Select(p => p.Key + " (" + p.Type + ")"));
            var details = new StackPanel();
            details.Children.Add(new TextBlock { Text = $"{(exists ? "替换" : "新增")}    {row.Name}     /     {row.Category}      {hint}", FontWeight = FontWeights.SemiBold });
            string preview;
            try
            {
                row.Validate();
                preview = row.Example();
            }
            catch (InvalidDataException ex) { preview = "需在草稿中修正：" + ex.Message; }
            details.Children.Add(new TextBlock { Text = preview == "" ? "（空）" : preview, Foreground = System.Windows.Media.Brushes.DarkSlateGray, Margin = new Thickness(0, 3, 0, 3) });
            var box = new CheckBox { IsChecked = !exists, Content = details, ToolTip = row.Description, Padding = new Thickness(4) };
            panel.Children.Add(box);
            checks.Add((box, row, exists));
        }
        var selectNew = new Button { Content = "仅选新增" };
        var selectAll = new Button { Content = "全选（含替换）" };
        var ok = new Button { Content = "导入到草稿", Style = (Style)FindResource("Primary") };
        var cancel = new Button { Content = "取消", IsCancel = true };
        selectNew.Click += (_, _) => checks.ForEach(c => c.Box.IsChecked = !c.Exists);
        selectAll.Click += (_, _) => checks.ForEach(c => c.Box.IsChecked = true);
        ok.Click += (_, _) => dialog.DialogResult = true;
        foreach (var button in new[] { selectNew, selectAll, ok, cancel }) commands.Children.Add(button);
        if (dialog.ShowDialog() == true) MergeDraft(checks.Where(c => c.Box.IsChecked == true).Select(c => c.Definition));
    });
}
