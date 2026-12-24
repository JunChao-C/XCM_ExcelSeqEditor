using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ExcelSeqEditor.Core;
using Xunit;

namespace ExcelSeqEditor.Tests;

public class WindowTests
{
    sealed class CtrlKeyboard() : KeyboardDevice(InputManager.Current)
    {
        protected override KeyStates GetKeyStatesFromSystem(Key key)
            => key == Key.LeftCtrl ? KeyStates.Down : KeyStates.None;
    }
    sealed class TestSource : PresentationSource
    {
        public override Visual RootVisual { get; set; } = null!;
        public override bool IsDisposed => false;
        protected override CompositionTarget GetCompositionTargetCore() => null!;
    }

    static IEnumerable<T> Children<T>(DependencyObject root) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is T item) yield return item;
            foreach (var next in Children<T>(child)) yield return next;
        }
    }

    [Fact]
    public void LoadRealWindowAndToggleSheets()
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                var app = new App();
                app.InitializeComponent();
                var local = Path.Combine(AppContext.BaseDirectory, "TestConfig", Guid.NewGuid().ToString("N"), "Methods.json");
                var store = new MethodStore(local);
                var window = new MainWindow(store);
                var bar = (StackPanel)window.FindName("QuickBar");
                var shortcuts = bar.Children.OfType<ButtonBase>().ToArray();
                var menuItems = ((Menu)window.FindName("TopMenu")).Items.OfType<MenuItem>()
                    .SelectMany(group => group.Items.OfType<MenuItem>()).ToArray();
                Assert.Equal(9, shortcuts.Length);
                Assert.Equal(menuItems.Length, shortcuts.Length);
                foreach (var (icon, menuItem) in shortcuts.Zip(menuItems))
                {
                    Assert.StartsWith(((string)menuItem.Header).TrimEnd('…'), (string)icon.ToolTip);
                    Assert.Contains(menuItem.InputGestureText, (string)icon.ToolTip);
                    Assert.Equal(menuItem.IsEnabled, icon.IsEnabled);
                }
                Assert.False(shortcuts[1].IsEnabled || shortcuts[2].IsEnabled || shortcuts[7].IsEnabled || shortcuts[8].IsEnabled);
                var preserve = Assert.IsType<ToggleButton>(shortcuts[3]);
                preserve.SetCurrentValue(ToggleButton.IsCheckedProperty, true);
                Assert.True(menuItems[3].IsChecked);
                menuItems[3].IsChecked = false;
                Assert.False(preserve.IsChecked);
                window.LoadFile(Path.Combine(AppContext.BaseDirectory, "Sample.xlsx"));
                var root = (Grid)window.Content;
                root.Measure(new Size(1440, 840));
                root.Arrange(new Rect(0, 0, 1440, 840));
                root.UpdateLayout();
                var projects = (ListBox)window.FindName("Projects");
                var grid = (DataGrid)window.FindName("Steps");
                var palette = (ListBox)window.FindName("Palette");
                var filter = (TextBox)window.FindName("FilterMethods");
                Assert.Equal(26, palette.Items.Count);
                filter.Text = "canread";
                root.UpdateLayout();
                Assert.Single(palette.Items.Cast<object>());
                var item = Children<TextBlock>(palette).First(t => t.Text == "CANReadSig");
                Assert.IsType<ListBoxItem>(ItemsControl.ContainerFromElement(palette, item));
                filter.Clear();
                var tabs = (TabControl)window.FindName("Settings");
                Assert.All(shortcuts, icon => Assert.True(icon.IsEnabled));
                Assert.True(bar.ActualHeight <= 34);
                shortcuts[8].RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                Assert.Same(window.FindName("ValidationTab"), tabs.SelectedItem);
                tabs.SelectedIndex = 0;
                root.UpdateLayout();
                var all = projects.Items.Cast<Project>().ToList();
                Assert.Equal(20, all.Count);
                Assert.Equal(47, grid.Items.Count);
                grid.SelectedIndex = 4;
                root.UpdateLayout();
                Assert.Equal(28, grid.RowHeight);
                Assert.Equal(new[] { "#", "启用", "Method", "步骤名称", "校验", "参数", "比较", "测量项目", "限值", "备注" },
                    grid.Columns.Select(c => (string)c.Header));
                Assert.All(grid.Columns, c => Assert.Equal(Visibility.Visible, c.Visibility));
                var selectedRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(4);
                var selectedMethod = ((Step)selectedRow.Item).Method;
                Assert.Same(DisplayedIcon(palette, selectedMethod), DisplayedIcon(selectedRow, selectedMethod));
                Assert.Equal("ParameterDisplay", ((System.Windows.Data.Binding)((DataGridTextColumn)grid.Columns[5]).Binding).Path.Path);
                var bmp = new RenderTargetBitmap(1440, 840, 96, 96, PixelFormats.Pbgra32);
                bmp.Render(root);
                var png = new PngBitmapEncoder();
                png.Frames.Add(BitmapFrame.Create(bmp));
                using (var file = File.Create(Path.Combine(AppContext.BaseDirectory, "window.png"))) png.Save(file);
                var before = all.SelectMany(x => x.Steps).Select(x => x.Cells[3]).ToArray();
                projects.SelectedIndex = 0;
                projects.SelectedItems.Add(all[1]);
                void Click(string text)
                {
                    var button = Children<Button>(root).First(b => b.Content as string == text);
                    Assert.True(button.IsEnabled);
                    if (button.Command != null) button.Command.Execute(null);
                    else button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                }
                Click("启用所选");
                Assert.True(all[0].Enabled && all[1].Enabled);
                Assert.Equal(3, all.Count(x => x.Enabled));
                var temp = Path.Combine(Path.GetTempPath(), "Worksheet-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(temp);
                try
                {
                    var sample = SequenceBook.Open(Path.Combine(AppContext.BaseDirectory, "Sample.xlsx"));
                    var modified = new Plan { Projects = all };
                    var target = Path.Combine(temp, "Batch.xlsx");
                    sample.Save(modified, target, false);
                    var saved = SequenceBook.Open(target).Plan;
                    Assert.Equal(all.Select(p => p.Enabled), saved.Projects.Select(p => p.Enabled));
                    var orig = sample.Plan.Projects.SelectMany(p => p.Steps).ToArray();
                    var actual = saved.Projects.SelectMany(p => p.Steps).ToArray();
                    Assert.Equal(orig.Length, actual.Length);
                    foreach (var (a, b) in orig.Zip(actual)) Assert.Equal(a.Cells, b.Cells);
                }
                finally { Directory.Delete(temp, true); }
                Click("禁用所选");
                Assert.Equal(1, all.Count(x => x.Enabled));
                Assert.Equal(before, all.SelectMany(x => x.Steps).Select(x => x.Cells[3]));
                projects.SelectedItems.Clear();
                projects.SelectedItem = all.Last();
                root.UpdateLayout();
                var firstRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
                var top = firstRow.TranslatePoint(new Point(120, 4), grid);
                Assert.Equal(0, window.InsertionAt(top).index);
                var bottom = firstRow.TranslatePoint(new Point(120, firstRow.ActualHeight - 3), grid);
                Assert.Equal(1, window.InsertionAt(bottom).index);
                Assert.Equal(-1, window.InsertionAt(new Point(120, 5)).index);
                var firstStep = (Step)grid.Items[0];
                Assert.Same(firstStep, MainWindow.DragSource(grid.Columns[0].GetCellContent(firstRow)));
                Assert.Same(firstStep, MainWindow.DragSource(grid.Columns[3].GetCellContent(firstRow)));
                Assert.Null(MainWindow.DragSource(Children<CheckBox>(firstRow).Single()));
                var model = (StepListViewModel)grid.DataContext;
                void AssertRowNumbers()
                {
                    root.UpdateLayout();
                    for (int i = 0; i < 6; i++)
                    {
                        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(i);
                        var number = Assert.IsType<TextBlock>(grid.Columns[0].GetCellContent(row));
                        Assert.Equal((i + 1).ToString(), number.Text);
                    }
                }
                // WPF can realize the moved rows as soon as selection is restored.
                void CheckSelection(object sender, SelectionChangedEventArgs e)
                {
                    if (grid.SelectedIndex >= 0)
                        Assert.Equal(Enumerable.Range(1, grid.Items.Count), grid.Items.Cast<Step>().Select(s => s.Position));
                }
                grid.SelectionChanged += CheckSelection;
                var fifthStep = (Step)grid.Items[4];
                Assert.True(model.MoveTo(fifthStep, 1));
                Assert.Same(fifthStep, grid.Items[1]);
                AssertRowNumbers();
                Assert.True(model.MoveTo(fifthStep, 5));
                Assert.Same(fifthStep, grid.Items[4]);
                AssertRowNumbers();
                model.MoveUp.Execute(null);
                Assert.Same(fifthStep, grid.Items[3]);
                AssertRowNumbers();
                model.MoveDown.Execute(null);
                Assert.Same(fifthStep, grid.Items[4]);
                AssertRowNumbers();
                var thirdStep = (Step)grid.Items[2];
                Assert.True(model.MoveTo(thirdStep, window.InsertionAt(top).index));
                Assert.Equal(0, grid.SelectedIndex);
                Assert.Same(thirdStep, grid.SelectedItem);
                Assert.True(model.MoveTo(thirdStep, 3));
                Assert.Equal(2, grid.SelectedIndex);
                Assert.Same(firstStep, grid.Items[0]);
                var measured = all.Last().Steps[10];
                window.InsertMethod("CANReadSig", window.InsertionAt(bottom).index);
                AssertRowNumbers();
                grid.SelectionChanged -= CheckSelection;
                var inserted = (Step)grid.SelectedItem;
                Assert.Equal(1, grid.SelectedIndex);
                Assert.Equal("CANReadSig", inserted.Method);
                Assert.Equal(MethodCatalog.Default.ByName["CANReadSig"].Example(), inserted.Input);
                Assert.Equal("=N13-0.5", measured.Cells[11]);
                tabs.SelectedIndex = 1;
                root.UpdateLayout();
                var comparisons = Children<ComboBox>(tabs).First(c => c.SelectedValuePath == "Key");
                Assert.Equal(16, comparisons.Items.Count);
                comparisons.SelectedValue = "EQT";
                Assert.Equal("EQT", inserted.Cells[10]);
                tabs.SelectedIndex = 0;
                root.UpdateLayout();
                var visited = new HashSet<string>();
                foreach (var p in all)
                {
                    projects.SelectedItems.Clear();
                    projects.SelectedItem = p;
                    foreach (var s in p.Steps.Where(x => visited.Add(x.Method)))
                    {
                        grid.SelectedItem = s;
                        Assert.Same(s, grid.SelectedItem);
                        root.UpdateLayout();
                    }
                }
                Assert.Equal(27, visited.Count);
                int previous = grid.Items.Count;
                var panel = (DockPanel)window.FindName("StepPanel");
                Assert.Equal(2, panel.Children.Count);
                Assert.Same(grid, panel.Children[1]);
                void Shortcut(Key key, ModifierKeys modifiers = ModifierKeys.None)
                {
                    var binding = grid.InputBindings.OfType<KeyBinding>().Single(b => b.Key == key && b.Modifiers == modifiers);
                    Assert.True(binding.Command!.CanExecute(null));
                    binding.Command.Execute(null);
                }
                Shortcut(Key.Insert);
                var keyboard = new CtrlKeyboard();
                var presentation = new TestSource { RootVisual = root };
                void PressCtrl(Key key)
                {
                    root.UpdateLayout();
                    grid.ScrollIntoView(grid.SelectedItem);
                    root.UpdateLayout();
                    var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(grid.SelectedIndex);
                    var cell = Children<DataGridCell>(row).First();
                    var e = new KeyEventArgs(keyboard, presentation, 0, key) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                    cell.RaiseEvent(e);
                    Assert.True(e.Handled);
                }
                PressCtrl(Key.C);
                Assert.Equal(previous + 1, grid.Items.Count);
                int copiedAt = grid.SelectedIndex;
                var original = (Step)grid.SelectedItem;
                PressCtrl(Key.V);
                Assert.Equal(copiedAt + 1, grid.SelectedIndex);
                Assert.NotEqual(original.Id, ((Step)grid.SelectedItem).Id);
                PressCtrl(Key.V);
                Assert.Equal(copiedAt + 2, grid.SelectedIndex);
                Shortcut(Key.Up, ModifierKeys.Alt);
                Assert.Equal(previous + 3, grid.Items.Count);
                Assert.Equal("Wait", ((Step)grid.SelectedItem).Method);
                var manager = new MethodManager(store, store.Load(), null);
                var custom = MethodTests.Power();
                manager.MergeDraft([custom]);
                var form = (DockPanel)manager.Content;
                form.Measure(new Size(1210, 670));
                form.Arrange(new Rect(0, 0, 1210, 670));
                form.UpdateLayout();
                var definitions = (DataGrid)manager.FindName("Fields");
                var methodList = (ListBox)manager.FindName("List");
                methodList.ScrollIntoView(methodList.SelectedItem);
                form.UpdateLayout();
                var customIcon = DisplayedIcon(methodList, custom.Name);
                Assert.Equal(4, definitions.Items.Count);
                Assert.Equal(custom.Example(), ((TextBox)manager.FindName("Preview")).Text);
                var snapshot = new RenderTargetBitmap(1210, 670, 96, 96, PixelFormats.Pbgra32);
                snapshot.Render(form);
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(snapshot));
                using (var image = File.Create(Path.Combine(AppContext.BaseDirectory, "manager.png"))) encoder.Save(image);
                Assert.Equal(26, store.Load().ByName.Count);
                manager.SaveDraft();
                var reloaded = new MethodStore(local).Load();
                window.ApplyCatalog(reloaded);
                Assert.Equal(27, palette.Items.Count);
                window.InsertMethod(custom.Name, 0);
                root.UpdateLayout();
                var power = (Step)grid.SelectedItem;
                filter.Text = custom.Name;
                root.UpdateLayout();
                Assert.Same(customIcon, DisplayedIcon(palette, custom.Name));
                Assert.Same(customIcon, DisplayedIcon(grid, custom.Name));
                filter.Clear();
                Assert.Equal(custom.Example(), power.Input);
                var inputs = (StackPanel)window.FindName("Parameters");
                Children<TextBox>(inputs).First(t => t.Text == "13.5").Text = "14.1";
                Assert.Contains("Voltage=14.1", power.Input);
                Children<ComboBox>(inputs).First(t => t.Text == "True").SelectedItem = "False";
                Assert.EndsWith("Output=False", power.Input);
                window.InsertMethod("CANOpen", 1);
                root.UpdateLayout();
                var can = (Step)grid.SelectedItem;
                Children<ComboBox>(inputs).First(t => t.Text == "CAN").SelectedItem = "CAN FD";
                Assert.EndsWith("FDBaudRate=2000000", can.Input);
                root.UpdateLayout();
                Children<ComboBox>(inputs).First(t => t.Text == "CAN FD").SelectedItem = "CAN";
                Assert.DoesNotContain("FDBaudRate", can.Input);
                CheckInputCounts(window, inputs, root);
                CheckStepMenu(window, projects, grid, root);
                CheckWorksheetMenu(window, projects, grid, root);
                CheckRelayControls(store);
            }
            catch (Exception ex) { failure = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(30)));
        Assert.Null(failure);
    }

    static MethodIcon DisplayedIcon(DependencyObject root, string name)
    {
        var label = Children<ContentControl>(root).First(c => c.Content as string == name && c.Tag is MethodIcon);
        var icon = Assert.IsType<MethodIcon>(label.Tag);
        var path = Assert.Single(Children<System.Windows.Shapes.Path>(label));
        Assert.NotNull(path.Data);
        Assert.Equal((Color)ColorConverter.ConvertFromString(icon.Ink), Assert.IsType<SolidColorBrush>(path.Stroke).Color);
        return icon;
    }

    [Fact]
    public void MethodIconsDistinguishActionsAndSupportCustomMethods()
    {
        var read = MethodIcon.For("CANReadSig", "CAN");
        var send = MethodIcon.For("CANWriteFrame", "CAN");
        Assert.NotEqual(read.Path, send.Path);
        Assert.NotEqual(read.Ink, send.Ink);
        Assert.NotEmpty(MethodIcon.For("NewMethod", "自定义").Path);
        Assert.Same(MethodIcon.For("CANModifySig", "CAN"), MethodIcon.For("NewAction", "can"));
        Assert.NotEqual(MethodIcon.For("NewAction", "CAN"), MethodIcon.For("NewAction", "LIN"));
        Assert.Same(MethodIcon.For("NewAction", "数字与模拟 I/O"), MethodIcon.For("DOWrite", null));
    }

    static void CheckWorksheetMenu(MainWindow window, ListBox projects, DataGrid grid, Grid root)
    {
        var commands = projects.ContextMenu.Items.OfType<MenuItem>().ToDictionary(item => (string)item.Tag);
        Assert.Equal(new[] { "new", "edit", "copy", "up", "down", "delete" }, commands.Keys);
        var sheets = projects.Items.Cast<Project>().ToList();
        projects.SelectedIndex = 0;
        projects.SelectedItems.Add(sheets[1]);
        void RightClick(int index)
        {
            projects.ScrollIntoView(sheets[index]);
            root.UpdateLayout();
            var item = (ListBoxItem)projects.ItemContainerGenerator.ContainerFromItem(sheets[index]);
            Children<TextBlock>(item).First().RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right)
            {
                RoutedEvent = Mouse.PreviewMouseDownEvent
            });
            window.UpdateProjectMenu();
        }
        RightClick(1);
        Assert.Equal(2, projects.SelectedItems.Count);
        Assert.False(commands["edit"].IsEnabled);
        Assert.True(commands["delete"].IsEnabled);
        window.DeleteSelectedSheets(message =>
        {
            Assert.Contains(sheets[0].Sheet, message);
            Assert.Contains(sheets[1].Sheet, message);
            Assert.Contains($"{sheets[0].Steps.Count} 步", message);
            return false;
        });
        Assert.Equal(20, projects.Items.Count);
        RightClick(2);
        Assert.Single(projects.SelectedItems.Cast<Project>());
        Assert.Same(sheets[2], projects.SelectedItem);
        projects.SelectedItems.Add(sheets[1]);
        window.DeleteSelectedSheets(_ => true);
        Assert.Equal(18, projects.Items.Count);
        Assert.Same(sheets[3], projects.SelectedItem);
        Assert.Same(sheets[3].Steps, grid.ItemsSource);
        projects.SelectAll();
        window.UpdateProjectMenu();
        Assert.False(commands["delete"].IsEnabled);
        window.DeleteSelectedSheets(_ => throw new InvalidOperationException("不能删除全部工作表"));
        Assert.Equal(18, projects.Items.Count);
    }

    static void CheckInputCounts(MainWindow window, StackPanel inputs, Grid root)
    {
        void HasCount(string text) => Assert.Contains(Children<TextBlock>(inputs), b => b.Text == text);
        TextBox[] Arrays() => Children<TextBox>(inputs).Where(t => t.ToolTip is string hint && hint.Contains("方括号")).ToArray();
        TextBox EditRaw()
        {
            Children<Button>(inputs).Single(b => Equals(b.Content, "编辑原文")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            root.UpdateLayout();
            return Children<TextBox>(inputs).Single(t => !t.IsReadOnly);
        }
        window.InsertMethod("CANWriteFrame", 0);
        root.UpdateLayout();
        var data = Assert.Single(Arrays());
        HasCount("0 / 8 字节");
        data.Text = "[a0  11 22 33 44 55 66 FF]";
        HasCount("8 / 8 字节");
        data.Text = "AA 11 22 33 44 55 66 FF 0";
        HasCount("8 / 8 字节  ·  1 项无效");
        data.Text = "AA 11 22 33 44 55 66 FF 00";
        HasCount("9 / 8 字节");
        Children<ComboBox>(inputs).Single(c => Equals(c.SelectedItem, "CAN")).SelectedItem = "CAN FD";
        HasCount("9 / 64 字节");
        var raw = EditRaw();
        raw.Text = "Module=CAN1|MsgType=CAN FD+BRS|ID=11|Data=[00 FF 02]";
        HasCount("Data 3 / 64 字节");
        raw.Text = "Module=CAN1|MsgType=CAN|ID=11|Data=[]";
        HasCount("Data 0 / 8 字节");

        window.InsertMethod("DOWrite", 0);
        root.UpdateLayout();
        var fields = Arrays();
        fields[0].Text = "12  13 14";
        HasCount("3 路");
        HasCount("1 个  少 2");
        fields[1].Text = "0 1 1";
        HasCount("3 个");
        fields[0].Clear();
        HasCount("0 路  少 3");
        var relayRaw = EditRaw();
        relayRaw.Text = "Module=DO1|CH=[12 13]|Val=[1]";
        HasCount("CH 2 路   ·   Val 1 个  少 1");
        relayRaw.Text = "Module=DO1|CH=[12 13]|Val=[1 0 1";
        HasCount("CH 2 路  少 1   ·   Val 3 个");
    }

    static void CheckRelayControls(MethodStore methods)
    {
        var store = new RelayStore(Path.Combine(Path.GetDirectoryName(methods.FileName)!, "RelayMap.json"));
        var map = new RelayMap([RelayTests.Red, RelayTests.Green, RelayTests.Other]);
        store.Save(map);
        var manager = new RelayManager(store, map);
        void Layout(Window win)
        {
            var content = (FrameworkElement)win.Content;
            content.Measure(new Size(win.Width, win.Height));
            content.Arrange(new Rect(0, 0, win.Width, win.Height));
            content.UpdateLayout();
        }
        Layout(manager);
        var pins = (DataGrid)manager.FindName("Pins");
        Assert.Equal(3, pins.Items.Count);
        ((TextBox)manager.FindName("Query")).Text = "绿色";
        Assert.Single(pins.Items.Cast<RelayPin>());
        var write = RelayWrite.Decode("Module=DO1|CH=[13 12]|Val=[0 1]")!;
        var picker = new RelayPicker(map, write, ["DO1", "DO2"]);
        Layout(picker);
        var preview = (TextBlock)picker.FindName("Preview");
        Assert.Contains(write.Encode(), preview.Text);
        Assert.Contains("2 路（置 1：1，置 0：1）", preview.Text);
        ((TextBox)picker.FindName("Query")).Text = "LED_G";
        Layout(picker);
        var signals = (ListView)picker.FindName("Signals");
        Assert.Single(signals.Items.Cast<object>());
        Children<ComboBox>(signals).First().SelectedItem = "1";
        Assert.Contains("CH=[13 12]|Val=[1 1]", preview.Text);
        Assert.Contains("2 路（置 1：2，置 0：0）", preview.Text);
        ((ComboBox)picker.FindName("Cards")).SelectedValue = "DO2";
        Layout(picker);
        Assert.Contains("Module=DO2|CH=[]", preview.Text);
        var check = Children<CheckBox>(signals).First();
        check.IsChecked = true;
        check.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
        Assert.Contains("Module=DO2|CH=[12]|Val=[0]", preview.Text);
        var main = new MainWindow(methods);
        main.LoadFile(Path.Combine(AppContext.BaseDirectory, "Sample.xlsx"));
        Layout(main);
        Assert.Equal(2, ((Menu)main.FindName("TopMenu")).Items.Count);
        main.InsertMethod("DOWrite", 0);
        var step = (Step)((DataGrid)main.FindName("Steps")).SelectedItem;
        step.Cells[7] = write.Encode();
        var steps = (DataGrid)main.FindName("Steps");
        steps.SelectedIndex = 1;
        steps.SelectedIndex = 0;
        Layout(main);
        var editor = (StackPanel)main.FindName("Parameters");
        Assert.Contains(Children<TextBlock>(editor), b => b.Text.Contains("LED_G"));
        Children<ComboBox>(editor).First().SelectedItem = "1";
        Assert.Equal("Module=DO1|CH=[13 12]|Val=[1 1]", step.Input);
        Assert.Contains(Children<TextBlock>(editor), b => b.Text.Contains("2 路（置 1：2，置 0：0）"));
        var workbook = ((ListBox)main.FindName("Projects")).Items.Cast<Project>().ToArray();
        var enabled = workbook.Select(p => p.Enabled).ToArray();
        var report = new RelayReviewWindow(workbook, [workbook.Single(p => p.Sheet == "CANTest")], map);
        Layout(report);
        var results = (DataGrid)report.FindName("Results");
        var selected = (ListBox)report.FindName("Sheets");
        var previewReset = (CheckBox)report.FindName("IgnoreAllOff");
        Assert.Empty(results.Items.Cast<RelayClosure>());
        Assert.Contains("最后全断", ((TextBlock)report.FindName("Summary")).Text);
        previewReset.IsChecked = true;
        Assert.NotEmpty(results.Items.Cast<RelayClosure>());
        Assert.All(results.Items.Cast<RelayClosure>(), row => Assert.Equal("CANTest", row.Sheet));
        selected.SelectedItems.Add(workbook.Single(p => p.Enabled));
        Assert.Equal(2, selected.SelectedItems.Count);
        ((TextBox)report.FindName("Query")).Text = "LED_R";
        Assert.Contains(results.Items.Cast<RelayClosure>(), row => row.Description == "红色指示灯");
        selected.UnselectAll();
        Assert.Empty(results.Items.Cast<RelayClosure>());
        selected.SelectAll();
        Assert.Contains("数量不符", ((TextBlock)report.FindName("Warnings")).Text);
        Assert.Equal(enabled, workbook.Select(p => p.Enabled));
    }

    static void CheckStepMenu(MainWindow window, ListBox projects, DataGrid grid, Grid root)
    {
        string file = Path.Combine(AppContext.BaseDirectory, "Sample.xlsx");
        window.LoadFile(file);
        var menu = grid.ContextMenu.Items.OfType<MenuItem>().ToDictionary(i => (string)i.Header);
        Assert.Equal(new[] { "删除", "复制", "粘贴", "上移", "下移" }, menu.Keys);
        foreach (var item in menu.Values) Assert.NotNull(item.Command);
        Assert.False(menu["粘贴"].IsEnabled);
        var all = projects.Items.Cast<Project>().ToList();
        projects.SelectedItem = all.Last();
        grid.ScrollIntoView(grid.Items[10]);
        root.UpdateLayout();
        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(10);
        Children<DataGridCell>(row).First().RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right)
        {
            RoutedEvent = Mouse.PreviewMouseDownEvent
        });
        Assert.Equal(10, grid.SelectedIndex);
        var source = (Step)grid.SelectedItem;
        var snapshot = source.Cells.ToArray();
        int count = grid.Items.Count;
        menu["复制"].Command.Execute(null);
        Assert.Equal(count, grid.Items.Count);
        source.Cells[15] = "修改源步骤";
        projects.SelectedItem = all.First();
        grid.SelectedIndex = 0;
        Assert.False(menu["上移"].IsEnabled);
        Assert.True(menu["粘贴"].IsEnabled);
        var first = grid.SelectedItem;
        menu["粘贴"].Command.Execute(null);
        var pasted = (Step)grid.SelectedItem;
        Assert.Equal(1, grid.SelectedIndex);
        Assert.Same(first, grid.Items[0]);
        Assert.NotEqual(source.Id, pasted.Id);
        Assert.Equal(0, pasted.SourceRow);
        Assert.Equal(snapshot[15], pasted.Cells[15]);
        Assert.Equal("=N3-0.5", pasted.Cells[11]);
        Assert.Equal(source.Value(11), pasted.Value(11));
        menu["上移"].Command.Execute(null);
        Assert.Same(pasted, grid.Items[0]);
        Assert.Equal("=N2-0.5", pasted.Cells[11]);
        menu["下移"].Command.Execute(null);
        Assert.Same(pasted, grid.Items[1]);
        menu["粘贴"].Command.Execute(null);
        var second = (Step)grid.SelectedItem;
        Assert.NotEqual(pasted.Id, second.Id);
        Assert.NotSame(pasted.Cells, second.Cells);
        Assert.Equal("=N4-0.5", second.Cells[11]);
        grid.SelectedIndex = grid.Items.Count - 1;
        Assert.False(menu["下移"].IsEnabled);
        root.UpdateLayout();
        var temp = Directory.CreateTempSubdirectory("StepPaste-");
        try
        {
            var target = Path.Combine(temp.FullName, "Paste.xlsx");
            SequenceBook.Open(file).Save(new Plan { Projects = all }, target);
            var saved = SequenceBook.Open(target).Plan.Projects[0].Steps;
            Assert.Equal(pasted.Cells.Skip(1), saved[1].Cells.Skip(1));
            Assert.Equal(second.Value(11), saved[2].Value(11));
        }
        finally { temp.Delete(true); }
        window.LoadFile(file);
        Assert.False(menu["粘贴"].IsEnabled);
    }

    [Fact]
    public void ReorderIgnoresInvalidGapsAndOtherSheets()
    {
        var a = new Step();
        var b = new Step();
        var c = new Step();
        var sheet = new Project { Steps = [a, b, c] };
        var edits = 0;
        var vm = new StepListViewModel(_ => { }, _ => false, (_, _) => edits++, _ => { });
        vm.Select(sheet, 1);
        foreach (int gap in new[] { -1, 1, 2, 4 }) Assert.False(vm.MoveTo(b, gap));
        Assert.False(vm.MoveTo(new Step(), 1));
        Assert.Equal(0, edits);
        Assert.True(vm.MoveTo(b, 3));
        Assert.Equal(new[] { a, c, b }, sheet.Steps);
        Assert.True(vm.MoveTo(b, 0));
        Assert.Equal(new[] { b, a, c }, sheet.Steps);
        vm.Select(new Project { Steps = [new Step()] }, 0);
        Assert.False(vm.MoveTo(b, 1));
        Assert.Equal(2, edits);
    }

    [Fact]
    public void PasteIntoEmptySheetAndConfirmDelete()
    {
        var source = new Project { Steps = [new Step()] };
        var empty = new Project();
        bool confirm = false;
        StepListViewModel vm = null!;
        vm = new StepListViewModel(_ => throw new InvalidOperationException(), _ => confirm,
            (sheet, index) => vm.Select(sheet, index), _ => { });
        vm.Select(source, 0);
        vm.Copy.Execute(null);
        vm.Select(empty, -1);
        Assert.False(vm.Delete.CanExecute(null));
        Assert.True(vm.Paste.CanExecute(null));
        vm.Paste.Execute(null);
        Assert.NotSame(source.Steps[0], Assert.Single(empty.Steps));
        vm.Delete.Execute(null);
        Assert.Single(empty.Steps);
        confirm = true;
        vm.Delete.Execute(null);
        Assert.Empty(empty.Steps);
        Assert.False(vm.Copy.CanExecute(null));
        Assert.True(vm.Paste.CanExecute(null));
    }
}
