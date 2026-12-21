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
        FileActions.IsEnabled = true;
        Welcome.Visibility = Visibility.Collapsed;
        Workspace.Visibility = Visibility.Visible;
        BuildPalette();
        BindProjects(next.Plan.Projects.FirstOrDefault(x => x.Enabled) ?? next.Plan.Projects.First());
        FileLabel.Text = Path.GetFileName(file);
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
        var text = $"{target}\n\n{indices}。保存前会备份原文件。\n有 {issues.Count} 条提醒，可在下方校验面板查看。\n" +
            string.Join("\n", changes) + "\n确认保存？";
        if (MessageBox.Show(this, text, "保存测试序列", MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK) return;
        var name = project?.Sheet;
        int index = Steps.SelectedIndex;
        string backup = book.Save(Plan, target, Preserve.IsChecked != true, catalog);
        LoadFile(target, true);
        BindProjects(Plan.Projects.FirstOrDefault(p => p.Sheet == name) ?? Plan.Projects[0], index);
        Status.Text = "保存成功    " + target + "    备份    " + backup;
        Status.ToolTip = Status.Text;
    }
    void Changed()
    {
        dirty = true;
        FileLabel.Text = Path.GetFileName(book!.PathName) + "   • 未保存";
        Status.Text = "修改尚未保存    Ctrl+S 保存    Ctrl+Shift+S 另存为";
        debounce.Stop(); debounce.Start();
    }
    List<Issue> Check()
    {
        debounce.Stop();
        if (book == null) return [];
        var issues = Core.Validation.Check(Plan, catalog);
        binding = true;
        Steps.Items.Refresh();
        binding = false;
        UpdateSheetTitle();
        int errors = issues.Count(i => i.Error);
        Issues.ItemsSource = issues.OrderByDescending(i => i.Error).ToList();
        IssueTitle.Text = $"校验  ·  {errors} 错误 / {issues.Count - errors} 提醒";
        UpdateLimitPreview();
        return issues;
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
        SelectedCount.Text = $"已选 {Projects.SelectedItems.Count} 项   Ctrl / Shift 多选";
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
        Steps.ItemsSource = current.Steps;
        Steps.SelectedIndex = current.Steps.Count == 0 ? -1 : Math.Clamp(index, 0, current.Steps.Count - 1);
        step = Steps.SelectedItem as Step;
        stepList.Select(current, Steps.SelectedIndex);
        binding = false;
        Check();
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

    void ProjectAction(object sender, RoutedEventArgs e)
    {
        if (project == null) return;
        var action = (string)((Button)sender).Tag;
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
                !editing && (title.Equals("Main", StringComparison.OrdinalIgnoreCase) ||
                items.Any(p => p.Sheet.Equals(title, StringComparison.OrdinalIgnoreCase))))
            {
                MessageBox.Show(win, "请填写项目名称及有效且唯一的工作表名称（最多 31 个字符）。"); return;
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
