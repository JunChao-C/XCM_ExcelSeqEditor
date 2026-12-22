using ExcelSeqEditor.Core;
using Microsoft.Win32;
using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;

namespace ExcelSeqEditor;

public partial class MainWindow
{
    void ManageRelays(object sender, RoutedEventArgs e) => Try(() =>
    {
        var manager = new RelayManager(relayStore, relayStore.Load()) { Owner = this };
        if (manager.ShowDialog() != true) return;
        relays = manager.Result;
        if (book != null) { Check(); ShowEditor(); }
        Status.Text = $"继电器映射已更新，共 {relays.Pins.Count} 个通道。序列参数保持原文。";
        var module = catalog.ByName.GetValueOrDefault("DOWrite")?.Parameters.FirstOrDefault(p => p.Key == "Module");
        if (module?.Type == "Enum")
        {
            var missing = relays.Pins.Select(p => p.Module).Except(module.Choices()).ToArray();
            if (missing.Length > 0)
                MessageBox.Show(this, $"已保存映射。{string.Join("、", missing)} 尚未列入 DOWrite 的 Module 选项。请先确认 TestStand 支持，再到“工具 → Method 管理”添加对应卡号。", "新增 DO 卡");
        }
    });
}

public partial class RelayManager : Window
{
    readonly RelayStore store;
    readonly RelayManagerViewModel vm;
    internal RelayMap Result { get; private set; }
    sealed record Group(string? Station, string? Card);
    Group Current => (Groups.SelectedItem as TreeViewItem)?.Tag as Group ?? new(null, null);

    internal RelayManager(RelayStore store, RelayMap initial)
    {
        InitializeComponent();
        this.store = store;
        Result = initial;
        DataContext = vm = new(initial);
        StateColumn.ItemsSource = new[] { "正常", "停用", "NC" };
        Reload();
    }

    void Reload(string? station = null, string? module = null)
    {
        Groups.Items.Clear();
        TreeViewItem Node(string label, Group key) => new()
        {
            Header = label, Tag = key, IsExpanded = true, Padding = new Thickness(5, 4, 5, 4)
        };
        var selected = Node($"全部通道   {vm.Pins.Count}", new(null, null));
        Groups.Items.Add(selected);
        foreach (var group in vm.Pins.GroupBy(p => p.Station))
        {
            var parent = Node(group.Key, new(group.Key, null));
            Groups.Items.Add(parent);
            if (station == group.Key) selected = parent;
            foreach (var card in group.GroupBy(p => p.Module).OrderBy(c => c.Key.Length).ThenBy(c => c.Key))
            {
                var child = Node($"{card.Key}    ({card.Count()})", new(group.Key, card.Key));
                parent.Items.Add(child);
                if (module == card.Key) selected = child;
            }
        }
        Query.Clear();
        selected.IsSelected = true;
        selected.BringIntoView();
        Info.Text = $"{vm.Pins.Select(p => p.Station).Distinct().Count()} 个工站   ·   {vm.Pins.Select(p => p.Module).Distinct().Count()} 张 DO 卡   ·   {vm.Pins.Count} 个通道";
        Filter();
    }

    void Filter()
    {
        var group = Current;
        var rows = vm.Filter(group.Station, group.Card, Query.Text).ToList();
        Heading.Text = $"{group.Station ?? "全部工站"}   {group.Card}   ·   {rows.Count} 个通道";
        Pins.ItemsSource = rows;
        Empty.Text = vm.Pins.Count == 0 ? "请导入继电器 Excel，或新建工站和 DO 卡" : "未找到匹配的通道";
        Empty.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
    }
    void GroupChanged(object sender, RoutedPropertyChangedEventArgs<object> e) => Filter();
    void FilterChanged(object sender, TextChangedEventArgs e) => Filter();
    void Perform(Action action)
    {
        try
        {
            if (!Pins.CommitEdit(DataGridEditingUnit.Cell, true) || !Pins.CommitEdit(DataGridEditingUnit.Row, true))
                throw new InvalidDataException("请修正当前单元格。");
            action();
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "继电器配置", MessageBoxButton.OK, MessageBoxImage.Warning); }
    }

    bool Dialog(string title, FrameworkElement content, string button, Action confirm, int width = 430)
    {
        var panel = new DockPanel { Margin = new Thickness(16) };
        var window = new Window { Title = title, Owner = this, WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = panel, Width = width, SizeToContent = SizeToContent.Height, ResizeMode = ResizeMode.NoResize };
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        var ok = new Button { Content = button, Style = (Style)FindResource("Primary"), IsDefault = true };
        buttons.Children.Add(ok);
        buttons.Children.Add(new Button { Content = "取消", IsCancel = true });
        DockPanel.SetDock(buttons, Dock.Bottom);
        panel.Children.Add(buttons);
        panel.Children.Add(content);
        ok.Click += (_, _) =>
        {
            try { confirm(); window.DialogResult = true; }
            catch (Exception ex) { MessageBox.Show(window, ex.Message, "请核对定义"); }
        };
        return window.ShowDialog() == true;
    }

    void SelectPin(RelayPin pin)
    {
        Reload(pin.Station, pin.Module);
        Pins.SelectedItem = pin;
        Pins.ScrollIntoView(pin);
        Pins.CurrentCell = new DataGridCellInfo(pin, Pins.Columns[2]);
        Pins.Focus();
        Pins.BeginEdit();
    }
    void NewCard(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var form = new StackPanel();
        var station = new ComboBox { IsEditable = true, ItemsSource = vm.Pins.Select(p => p.Station).Distinct(), Text = Current.Station ?? "" };
        var module = new TextBox();
        form.Children.Add(new TextBlock { Text = "选择已有工站或输入新名称", Margin = new Thickness(0, 0, 0, 5) });
        form.Children.Add(station);
        form.Children.Add(new TextBlock { Text = "DO 卡号（例如 DO5）", Margin = new Thickness(0, 12, 0, 5) });
        form.Children.Add(module);
        Dialog("新建工站 / DO 卡", form, "创建", () =>
        {
            var card = RelayPin.Card(module.Text);
            if (vm.Pins.Any(p => p.Module == card)) throw new InvalidDataException(card + " 已存在。");
            SelectPin(vm.Append(station.Text, card));
        });
    });

    void NewPin(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var pin = Pins.SelectedItem as RelayPin;
        if (Current.Card == null && pin == null) throw new InvalidDataException("请先选择一张 DO 卡或一个通道。");
        SelectPin(vm.Append(Current.Station ?? pin!.Station, Current.Card ?? pin!.Module));
    });
    void RemovePin(object sender, RoutedEventArgs e) => Perform(() =>
    {
        if (Pins.SelectedItem is not RelayPin pin) return;
        if (MessageBox.Show(this, $"从草稿中移除 {pin.Module} CH{pin.Channel}（{pin.Signal}）？", "移除通道",
            MessageBoxButton.OKCancel) != MessageBoxResult.OK) return;
        vm.Pins.Remove(pin);
        Reload(pin.Station, pin.Module);
    });
    void RemoveGroup(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var group = Current;
        if (group.Station == null) throw new InvalidDataException("请先选择一个工站或 DO 卡。");
        var rows = vm.Filter(group.Station, group.Card, "").ToList();
        if (MessageBox.Show(this, $"从草稿中移除 {group.Station} {group.Card} 的全部 {rows.Count} 个通道？", "移除配置",
            MessageBoxButton.OKCancel, MessageBoxImage.Warning, MessageBoxResult.Cancel) != MessageBoxResult.OK) return;
        vm.Pins.RemoveAll(rows.Contains);
        Reload();
    });
    void Rename(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var group = Current;
        if (group.Station == null) throw new InvalidDataException("请选择工站或 DO 卡。");
        var name = new TextBox { Text = group.Card ?? group.Station };
        Dialog(group.Card == null ? "重命名工站" : "修改 DO 卡号（不更改已有序列）", name, "确定", () =>
        {
            var value = name.Text.Trim();
            if (value.Length == 0) throw new InvalidDataException("请填写名称。");
            if (group.Card != null) value = RelayPin.Card(value);
            if (vm.Pins.Any(p => (group.Card == null ? p.Station : p.Module) == value))
                throw new InvalidDataException("该名称或卡号已存在。");
            foreach (var p in vm.Filter(group.Station, group.Card, "").ToList())
                if (group.Card == null) p.Station = value; else p.Module = value;
            if (group.Card == null) Reload(value); else Reload(group.Station, value);
        });
    });

    RelayMap? ImportExcel(string file)
    {
        var groups = RelayImport.Read(file);
        var panel = new StackPanel();
        var station = new ComboBox { IsEditable = true, ItemsSource = vm.Pins.Select(p => p.Station).Distinct(),
            Text = Path.GetFileNameWithoutExtension(file).Split(' ', '_')[0] };
        panel.Children.Add(new TextBlock { Text = "目标工站（选择已有工站或输入新名称）", Margin = new Thickness(0, 0, 0, 5) });
        panel.Children.Add(station);
        panel.Children.Add(new TextBlock { Text = "核对每组对应的实际 DO 卡号。可双击修改卡号，取消勾选跳过该组。", Margin = new Thickness(0, 12, 0, 8) });
        var table = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false, CanUserDeleteRows = false,
            HeadersVisibility = DataGridHeadersVisibility.Column, ItemsSource = groups, RowHeight = 32, MaxHeight = 330 };
        table.Columns.Add(new DataGridCheckBoxColumn { Header = "导入", Binding = new System.Windows.Data.Binding("Include") });
        foreach (var (title, key) in new[] { ("来源表", "Sheet"), ("原模块", "Local"), ("通道数", "Count"), ("实际 DO 卡", "Module") })
            table.Columns.Add(new DataGridTextColumn { Header = title, Width = new DataGridLength(1, DataGridLengthUnitType.Star),
                Binding = new System.Windows.Data.Binding(key) { Mode = key == "Module" ? System.Windows.Data.BindingMode.TwoWay : System.Windows.Data.BindingMode.OneWay },
                IsReadOnly = key != "Module" });
        panel.Children.Add(table);
        RelayMap? result = null;
        Dialog("导入继电器定义", panel, "预览差异", () =>
        {
            table.CommitEdit(DataGridEditingUnit.Cell, true);
            table.CommitEdit(DataGridEditingUnit.Row, true);
            result = RelayImport.Build(groups, station.Text);
        }, 635);
        return result;
    }
    void Import(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var dialog = new OpenFileDialog { Filter = "继电器定义|*.xlsx;*.json" };
        if (dialog.ShowDialog(this) != true) return;
        var file = dialog.FileName;
        var incoming = Path.GetExtension(file).Equals(".json", StringComparison.OrdinalIgnoreCase)
            ? RelayMap.Parse(File.ReadAllText(file)) : ImportExcel(file);
        if (incoming == null) return;
        var current = vm.Snapshot();
        var merged = current.Merge(incoming, true);
        var diff = new List<string>();
        int changed = 0, added = 0;
        foreach (var p in incoming.Pins)
        {
            var old = current.Find(p.Module, p.Channel);
            if (old == p) continue;
            if (old == null) added++; else changed++;
            string Show(RelayPin pin) => $"{pin.Signal}   {pin.Description}   {pin.State}   {pin.Comment}";
            diff.Add($"{p.Station}  {p.Module} CH{p.Channel}   " + (old == null ? "新增  " : Show(old) + "  →  ") + Show(p));
        }
        if (diff.Count == 0) { Info.Text = "定义与现有配置相同。"; return; }
        var panel = new StackPanel();
        panel.Children.Add(new TextBlock { Text = $"新增 {added} 项，变化 {changed} 项。未包含的旧通道将保留。", Margin = new Thickness(0, 0, 0, 8) });
        panel.Children.Add(new ListBox { ItemsSource = diff, MaxHeight = 345 });
        var overwrite = new CheckBox { Content = "同时替换有变化的通道（默认只新增）", IsEnabled = changed > 0, Margin = new Thickness(0, 12, 0, 0) };
        panel.Children.Add(overwrite);
        if (!Dialog("导入差异", panel, "加入草稿", () => vm.Accept(overwrite.IsChecked == true ? merged : current.Merge(incoming, false)), 800)) return;
        Reload(incoming.Pins.First().Station);
        Info.Text = "已加入草稿，请检查后保存并应用。";
    });

    void Export(object sender, RoutedEventArgs e) => Perform(() =>
    {
        var dialog = new SaveFileDialog { Filter = "继电器配置|*.json", FileName = "RelayMap.json" };
        if (dialog.ShowDialog(this) != true) return;
        if (!Path.GetExtension(dialog.FileName).Equals(".json", StringComparison.OrdinalIgnoreCase)
            || Path.GetFullPath(dialog.FileName).Equals(store.FileName, StringComparison.OrdinalIgnoreCase)
            || Path.GetFullPath(dialog.FileName).Equals(Path.Combine(Path.GetDirectoryName(store.FileName)!, "Methods.json"), StringComparison.OrdinalIgnoreCase))
            throw new IOException("请另选一个 JSON 文件，不要覆盖软件配置。");
        File.WriteAllText(dialog.FileName, vm.Snapshot().Json());
        Info.Text = "已导出 " + dialog.FileName;
    });
    void Apply(object sender, RoutedEventArgs e) => Perform(() =>
    {
        Result = vm.Snapshot();
        store.Save(Result);
        DialogResult = true;
    });
    void ConfirmExit(object? sender, CancelEventArgs e)
    {
        if (DialogResult != true && vm.Dirty)
            e.Cancel = MessageBox.Show(this, "放弃尚未保存的继电器修改？", "继电器工站", MessageBoxButton.YesNo) != MessageBoxResult.Yes;
    }
}
