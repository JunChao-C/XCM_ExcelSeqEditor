using ExcelSeqEditor.Core;
using Microsoft.Win32;
using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;

namespace ExcelSeqEditor;

public partial class MainWindow : Window
{
    SequenceBook? book;
    readonly MethodStore store;
    readonly RelayStore relayStore;
    RelayMap relays = new([]);
    MethodCatalog catalog = MethodCatalog.Default;
    Plan Plan => book!.Plan;
    Project? project;
    Step? step;
    readonly StepListViewModel stepList;
    bool dirty, binding;
    readonly DispatcherTimer debounce = new() { Interval = TimeSpan.FromMilliseconds(230) };
    public MainWindow() : this(new MethodStore(Path.Combine(AppContext.BaseDirectory, "Config", "Methods.json"))) { }
    internal MainWindow(MethodStore config)
    {
        InitializeComponent();
        stepList = new StepListViewModel(
            index => InsertMethod(catalog.ByName.ContainsKey("Wait") ? "Wait" : catalog.ByName.Keys.First(), index),
            s => MessageBox.Show(this, $"删除步骤 “{s.Name}” ？", "删除步骤", MessageBoxButton.OKCancel) == MessageBoxResult.OK,
            (sheet, index) => { Changed(); BindProjects(sheet, index); },
            text => Status.Text = text);
        StepPanel.DataContext = Steps.ContextMenu.DataContext = stepList;
        Steps.PreviewMouseRightButtonDown += SelectRightClickedRow;
        store = config;
        relayStore = new RelayStore(Path.Combine(Path.GetDirectoryName(config.FileName)!, "RelayMap.json"));
        try { relays = relayStore.Load(); }
        catch (Exception ex)
        {
            Loaded += (_, _) => MessageBox.Show(this, "未加载继电器映射，将保留原始参数。\n" + ex.Message, "继电器配置");
        }
        try { catalog = store.Load(); }
        catch (Exception ex)
        {
            Loaded += (_, _) => MessageBox.Show(this, "未能加载本地 Method 配置，本次使用内置定义。原配置仍保留。\n" + store.FileName + "\n" + ex.Message,
                "Method 配置", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        Width = Math.Min(Width, SystemParameters.WorkArea.Width);
        Height = Math.Min(Height, SystemParameters.WorkArea.Height);
        debounce.Tick += (_, _) => Check();
        Loaded += (_, _) =>
        {
            var arg = Environment.GetCommandLineArgs().Skip(1).FirstOrDefault();
            if (arg != null && File.Exists(arg)) Try(() => LoadFile(arg));
        };
    }
    void Try(Action action)
    {
        try { action(); }
        catch (Exception ex)
        {
            try
            {
                var folder = Directory.CreateDirectory(Path.Combine(AppContext.BaseDirectory, "Logs"));
                File.AppendAllText(Path.Combine(folder.FullName, "editor.log"), $"{DateTime.Now:s}  {ex}\n");
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            MessageBox.Show(this, ex.Message, "操作未完成", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
    bool MayLeave()
    {
        if (!dirty) return true;
        switch (MessageBox.Show(this, "有未保存的修改。是否保存后继续？", "测试序列", MessageBoxButton.YesNoCancel, MessageBoxImage.Question))
        {
            case MessageBoxResult.Yes: SaveClick(this, new()); return !dirty;
            case MessageBoxResult.No: return true;
            default: return false;
        }
    }
    void OnClosing(object? sender, CancelEventArgs e) => e.Cancel = !MayLeave();
    void ExitClick(object sender, RoutedEventArgs e) => Close();
    string Recipe => $"{Path.GetFileName(Path.GetDirectoryName(book!.PathName))}  /  {Path.GetFileName(book.PathName)}";
    void Shortcut(object sender, KeyEventArgs e)
    {
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        if (e.Key == Key.O) OpenClick(sender, e);
        else if (e.Key == Key.S && book != null) Try(() => Save(Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)));
        else return;
        e.Handled = true;
    }
    void FileDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] { Length: > 0 } paths && MayLeave()) Try(() => LoadFile(paths[0]));
    }
    void OpenClick(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "测试序列 (*.xlsx)|*.xlsx" };
        if (dlg.ShowDialog(this) == true && MayLeave()) Try(() => LoadFile(dlg.FileName));
    }
    public void LoadFile(string file) => LoadFile(file, false);
    void LoadFile(string file, bool afterSave)
    {
        var next = SequenceBook.Open(file);
        if (!afterSave) stepList.ClearCopy();
        book = next;
        dirty = false;
        SaveMenu.IsEnabled = true;
        Welcome.Visibility = Visibility.Collapsed;
        Workspace.Visibility = Visibility.Visible;
        BuildPalette();
        BindProjects(next.Plan.Projects.FirstOrDefault(x => x.Enabled) ?? next.Plan.Projects.First());
        FileLabel.Text = Recipe;
        Title = Recipe + "  —  ExcelSeqEditor";
        FileLabel.ToolTip = file;
        Status.Text = $"已加载 {Plan.Projects.Sum(p => p.Steps.Count)} 步    " + string.Join("    ", book.Notes);
    }
    void SaveClick(object sender, RoutedEventArgs e) => Try(() => Save(false));
    void SaveAsClick(object sender, RoutedEventArgs e) => Try(() => Save(true));
    void Save(bool copy)
    {
        if (book == null) return;
        var issues = Check();
        if (issues.FirstOrDefault(i => i.Error) is Issue err)
        {
            Navigate(err);
            MessageBox.Show(this, err.Description, "请先修正错误"); return;
        }
        string target = book.PathName;
        if (copy)
        {
            var chooser = new SaveFileDialog
            {
                Filter = "Excel 工作簿|*.xlsx",
                InitialDirectory = Path.GetDirectoryName(target),
                FileName = Path.GetFileNameWithoutExtension(target) + "_new.xlsx"
            };
            if (chooser.ShowDialog(this) != true) return;
            target = chooser.FileName;
        }
        string indices = Preserve.IsChecked == true ? "保留步骤原编号" : "将各表的步骤 Index 从 0 连续编号";
        var changes = issues.Where(i => i.Message.StartsWith("导出时")).Select(i => i.Description);
        var deleted = book.RemovedSheets(Plan);
        var removal = deleted.Count == 0 ? "" : $"目标文件将移除 {deleted.Count} 张工作表：{string.Join("、", deleted)}。\n";
        var text = $"{target}\n\n{removal}{indices}。保存不会生成备份。\n有 {issues.Count} 条提醒，可在下方校验面板查看。\n" +
            string.Join("\n", changes) + "\n确认保存？";
        if (MessageBox.Show(this, text, "保存测试序列", MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
        var name = project?.Sheet;
        int index = Steps.SelectedIndex;
        book.Save(Plan, target, Preserve.IsChecked != true, catalog);
        LoadFile(target, true);
        BindProjects(Plan.Projects.FirstOrDefault(p => p.Sheet == name) ?? Plan.Projects[0], index);
        Status.Text = "保存成功    " + target;
        Status.ToolTip = Status.Text;
    }
    void Changed()
    {
        dirty = true;
        FileLabel.Text = Recipe + "   • 未保存";
        Status.Text = "修改尚未保存    Ctrl+S 保存    Ctrl+Shift+S 另存为";
        debounce.Stop(); debounce.Start();
    }
    List<Issue> Check()
    {
        if (book == null) return [];
        var issues = ValidatePlan();
        binding = true;
        Steps.Items.Refresh();
        binding = false;
        UpdateLimitPreview();
        return issues;
    }
    List<Issue> ValidatePlan()
    {
        debounce.Stop();
        var issues = Core.Validation.Check(Plan, catalog, relays);
        UpdateSheetTitle();
        int errors = issues.Count(i => i.Error);
        Issues.ItemsSource = issues.OrderByDescending(i => i.Error).ToList();
        IssueTitle.Text = $"校验  ·  {errors} 错误 / {issues.Count - errors} 提醒";
        return issues;
    }
    void SetMethodIcon(object sender, DataGridRowEventArgs e)
    {
        if (e.Row.Item is Step item)
            e.Row.Tag = MethodIcon.For(item.Method, catalog.ByName.GetValueOrDefault(item.Method)?.Category);
    }
    void ValidateClick(object sender, RoutedEventArgs e)
    {
        var all = Check();
        if (all.FirstOrDefault(i => i.Error) is Issue issue) Navigate(issue);
        Settings.SelectedItem = ValidationTab;
        Status.Text = "已校验全部工作表。" + string.Join("   ", book!.Notes);
    }
    void Navigate(Issue issue)
    {
        BindProjects(issue.Project, issue.Step == null ? 0 : issue.Project.Steps.IndexOf(issue.Step));
        Settings.SelectedIndex = issue.Message.Contains("CompType") || issue.Message.Contains("Limit") ||
            issue.Message.Contains("公式") || issue.Message.Contains("MeasVal") ? 1 : 0;
        Status.Text = issue.Description;
    }
    void GoToIssue(object sender, MouseButtonEventArgs e)
    {
        if (Issues.SelectedItem is Issue issue) Navigate(issue);
    }
    void UpdateSheetTitle()
    {
        ProjectCount.Text = $"工作表   {Plan.Projects.Count(p => p.Enabled)} / {Plan.Projects.Count} 启用";
        SelectedCount.Text = $"已选 {Projects.SelectedItems.Count} 项   Ctrl / Shift 多选 · 右键操作";
        SheetTitle.Text = project == null ? "" : $"{project.Sheet}    /    {project.Steps.Count} 步";
    }
    void BindProjects(Project current, int index = 0)
    {
        binding = true;
        Projects.ItemsSource = null;
        Projects.ItemsSource = Plan.Projects;
        Projects.SelectedItem = current;
        Projects.ScrollIntoView(current);
        binding = false;
        ShowSheet(current, index);
    }
    void ShowSheet(Project current, int index)
    {
        editingRaw = false;
        project = current;
        binding = true;
        Steps.ItemsSource = null;
        // Validation updates Position and relative formulas before WPF can bind the rows.
        ValidatePlan();
        Steps.ItemsSource = current.Steps;
        Steps.SelectedIndex = current.Steps.Count == 0 ? -1 : Math.Clamp(index, 0, current.Steps.Count - 1);
        step = Steps.SelectedItem as Step;
        stepList.Select(current, Steps.SelectedIndex);
        binding = false;
        if (step != null) Steps.ScrollIntoView(step);
        ShowEditor();
    }
    void ProjectSelected(object sender, SelectionChangedEventArgs e)
    {
        if (binding || book == null) return;
        if (Projects.SelectedItem is Project p && project != p) ShowSheet(p, 0);
        UpdateSheetTitle();
    }
    void SelectAll(object sender, RoutedEventArgs e) => Projects.SelectAll();
    void EnableSheets(object sender, RoutedEventArgs e)
    {
        var selected = Projects.SelectedItems.Cast<Project>().ToArray();
        if (selected.Length == 0) return;
        var flag = (string)((Button)sender).Tag;
        foreach (var p in selected) p.Main[3] = flag;
        binding = true;
        Projects.Items.Refresh();
        binding = false;
        Changed(); Check();
        Status.Text = $"已{(flag == "1" ? "启用" : "禁用")} {selected.Length} 个工作表，表内步骤保持原设置。";
    }
    void SheetCheck(object sender, RoutedEventArgs e)
    {
        var box = (CheckBox)sender;
        var p = (Project)box.DataContext;
        p.Main[3] = box.IsChecked == true ? "1" : "0";
        Changed(); Check();
    }
    // Handle row shortcuts before DataGrid's built-in cell clipboard commands.
    void StepClipboardKey(object sender, KeyEventArgs e)
    {
        if (project == null || e.KeyboardDevice.Modifiers != ModifierKeys.Control || e.Key is not (Key.C or Key.V)) return;
        e.Handled = true;
        stepList.Select(project, Steps.SelectedIndex);
        var command = e.Key == Key.C ? stepList.Copy : stepList.Paste;
        if (!command.CanExecute(null))
        {
            Status.Text = e.Key == Key.C ? "请先选中要复制的步骤。" : "请先在步骤列表中复制一行。";
            return;
        }
        bool restoreFocus = Steps.IsKeyboardFocusWithin;
        command.Execute(null);
        if (restoreFocus && !Steps.IsKeyboardFocusWithin) Steps.Focus();
    }
    void StepSelected(object sender, SelectionChangedEventArgs e)
    {
        if (binding || Steps.SelectedItem == step) return;
        step = Steps.SelectedItem as Step;
        if (project != null) stepList.Select(project, Steps.SelectedIndex);
        editingRaw = false;
        ShowEditor();
    }
    void StepCheck(object sender, RoutedEventArgs e)
    {
        var box = (CheckBox)sender;
        var item = (Step)box.DataContext;
        item.Cells[3] = box.IsChecked == true ? "1" : "0";
        Steps.SelectedItem = item;
        Changed(); Check(); ShowEditor();
    }
    void FocusEditor(object sender, MouseButtonEventArgs e)
    {
        Settings.SelectedIndex = Steps.CurrentColumn?.Header?.ToString() is "比较" or "限值" or "测量项目" ? 1 : 0;
        Settings.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
    }
    void SelectRightClickedRow(object sender, MouseButtonEventArgs e)
    {
        var row = e.OriginalSource is DependencyObject source
            ? ItemsControl.ContainerFromElement(Steps, source) as DataGridRow : null;
        Steps.SelectedItem = row?.Item;
    }

    void SelectRightClickedProject(object sender, MouseButtonEventArgs e)
    {
        if (e.OriginalSource is not DependencyObject source ||
            ItemsControl.ContainerFromElement(Projects, source) is not ListBoxItem row)
        {
            Projects.UnselectAll();
            return;
        }
        if (!row.IsSelected) Projects.SelectedItem = row.DataContext;
        // Do not let ListBox collapse an existing multi-selection on right click.
        e.Handled = true;
    }

    void PrepareProjectMenu(object sender, ContextMenuEventArgs e) => UpdateProjectMenu();
    internal void UpdateProjectMenu()
    {
        int count = Projects.SelectedItems.Count;
        foreach (var item in Projects.ContextMenu.Items.OfType<MenuItem>())
        {
            item.IsEnabled = item.Tag switch
            {
                "new" => project != null,
                "delete" => count > 0 && count < Projects.Items.Count,
                "up" => count == 1 && Projects.SelectedIndex > 0,
                "down" => count == 1 && Projects.SelectedIndex < Projects.Items.Count - 1,
                _ => count == 1
            };
            if (item.Tag is "delete")
                item.Header = count > 1 ? $"删除所选工作表（{count}）" : "删除工作表";
        }
    }

    internal void DeleteSelectedSheets(Func<string, bool> confirm)
    {
        if (book == null) return;
        var selected = Projects.SelectedItems.Cast<Project>().ToHashSet();
        var items = Plan.Projects;
        if (selected.Count == 0 || selected.Count >= items.Count) return;
        int index = items.FindIndex(selected.Contains);
        var details = items.Where(selected.Contains).Select(p => $"{p.Sheet}   ·   {p.Steps.Count} 步");
        string text = $"确认删除以下 {selected.Count} 张工作表（共 {selected.Sum(p => p.Steps.Count)} 步）？\n\n" +
            string.Join("\n", details) + "\n\n保存后将同时移除 Main 中的记录和实际工作表，不会自动备份。";
        if (!confirm(text)) return;
        items.RemoveAll(selected.Contains);
        Changed();
        BuildPalette();
        BindProjects(items[Math.Min(index, items.Count - 1)]);
        Status.Text = $"已移除 {selected.Count} 张工作表，尚未保存。";
    }

    void ProjectAction(object sender, RoutedEventArgs e)
    {
        if (project == null) return;
        var action = (string)((MenuItem)sender).Tag;
        if (action == "delete")
        {
            DeleteSelectedSheets(text => MessageBox.Show(this, text, "删除工作表", MessageBoxButton.OKCancel,
                MessageBoxImage.Warning, MessageBoxResult.Cancel) == MessageBoxResult.OK);
            return;
        }
        if (action != "new" && Projects.SelectedItems.Count != 1) return;
        var items = Plan.Projects;
        int i = items.IndexOf(project);
        if (action is "up" or "down")
        {
            int j = i + (action == "up" ? -1 : 1);
            if (j < 0 || j >= items.Count) return;
            (items[i], items[j]) = (items[j], items[i]);
            Changed(); BindProjects(project, Steps.SelectedIndex); return;
        }
        var editing = action == "edit";
        var item = editing ? project : action == "copy" ? project.Clone(true) : new Project { Template = project.Template };
        var panel = new StackPanel { Margin = new Thickness(22) };
        var win = new Window
        {
            Title = editing ? "编辑项目" : action == "copy" ? "复制项目" : "新建项目",
            Owner = this,
            Width = 420,
            SizeToContent = SizeToContent.Height,
            ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = panel
        };
        TextBox Input(string label, string value)
        {
            panel.Children.Add(new TextBlock { Text = label, Margin = new Thickness(0, 8, 0, 5) });
            var input = new TextBox { Text = value };
            panel.Children.Add(input);
            return input;
        }
        var name = Input("测试项目名称", editing ? item.Name : action == "copy" ? item.Name + "_副本" : "");
        var sheet = Input("Worksheet", editing ? item.Sheet : "");
        sheet.IsReadOnly = editing;
        var comment = Input("备注", item.Main[4]);
        var ok = new Button { Content = "确定", Margin = new Thickness(0, 18, 0, 0), IsDefault = true, Style = (Style)FindResource("Primary") };
        panel.Children.Add(ok);
        ok.Click += (_, _) =>
        {
            string title = sheet.Text.Trim();
            if (name.Text.Trim() == "" || title.Length is 0 or > 31 || title.IndexOfAny("[]:*?/\\".ToCharArray()) >= 0 ||
                title.StartsWith('\'') || title.EndsWith('\'') ||
                !editing && (book!.HasSheet(title) ||
                items.Any(p => p.Sheet.Equals(title, StringComparison.OrdinalIgnoreCase))))
            {
                MessageBox.Show(win, "请填写项目名称及有效且唯一的工作表名称（最多 31 个字符）。删除原工作表后需保存才能复用其名称。"); return;
            }
            item.Main[1] = name.Text.Trim(); item.Main[2] = title; item.Main[4] = comment.Text;
            if (!editing)
            {
                item.Main[0] = (items.Select(p => int.TryParse(p.Main[0], out int n) ? n : 0).Max() + 1).ToString();
                item.Main[3] = "0";
                items.Insert(i + 1, item);
            }
            win.DialogResult = true;
        };
        if (win.ShowDialog() == true) { Changed(); BindProjects(item); }
    }
}
