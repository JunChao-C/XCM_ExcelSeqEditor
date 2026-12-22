using ExcelSeqEditor.Core;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace ExcelSeqEditor;

public partial class MainWindow
{
    readonly Brush accent = new SolidColorBrush(Color.FromRgb(0, 115, 105));
    readonly Brush muted = new SolidColorBrush(Color.FromRgb(78, 102, 123));
    TextBlock? preview;
    TextBox? rawInput;
    bool editingRaw;
    void Line(Panel panel, string title, Control input)
    {
        var line = new DockPanel { Margin = new Thickness(0, 3, 0, 3) };
        line.Children.Add(new TextBlock { Text = title, Width = 91, TextWrapping = TextWrapping.Wrap, Foreground = muted, VerticalAlignment = VerticalAlignment.Center });
        line.Children.Add(input);
        panel.Children.Add(line);
    }
    TextBox Field(Panel panel, string title, string value, Action<string> update)
    {
        var text = new TextBox { Text = value, IsUndoEnabled = false };
        text.TextChanged += (_, _) => update(text.Text);
        Line(panel, title, text);
        return text;
    }
    void Choice(string title, string value, string[] choices, Action<string> update)
    {
        var box = new ComboBox { ItemsSource = choices.Append(value).Distinct(), SelectedItem = value };
        box.SelectionChanged += (_, _) => { if (box.SelectedItem is string x && x != value) { value = x; update(x); } };
        Line(Parameters, title, box);
    }
    void ShowEditor()
    {
        Editor.Children.Clear();
        Parameters.Children.Clear();
        Measurement.Children.Clear();
        Limits.Children.Clear();
        preview = null;
        rawInput = null;
        if (step == null) { InspectorTitle.Text = "请选择或新增步骤"; return; }
        var s = step;
        InspectorTitle.Text = $"步骤属性    /    {s.Position:00}";
        InspectorScroll.ScrollToHome();
        void Set(int col, string value)
        {
            if (value == s.Cells[col]) return;
            s.Cells[col] = value; Changed();
        }
        Field(Editor, "步骤名称", s.Name, v => Set(2, v));
        var options = catalog.ByName.Keys.Concat(Plan.Projects.SelectMany(p => p.Steps).Select(a => a.Method))
            .Where(t => t.Length != 0).Distinct().Order().Prepend("").ToArray();
        var select = new ComboBox
        {
            IsEditable = true,
            IsTextSearchEnabled = false,
            ItemsSource = options,
            Text = s.Method,
            ToolTip = "选择已有 Method 或输入新名称，按 Enter 确认"
        };
        Line(Editor, "Method", select);
        void Switch(string method)
        {
            if (s != step || method == s.Method) return;
            if (s.Input != "" && catalog.ByName.ContainsKey(method) &&
               MessageBox.Show(this, "切换 Method 将用新参数模板替换当前输入，是否继续？", "切换 Method",
                   MessageBoxButton.OKCancel, MessageBoxImage.Question) != MessageBoxResult.OK)
            {
                select.Text = s.Method; return;
            }
            Set(1, method);
            if (catalog.ByName.TryGetValue(method, out var pattern)) Set(7, pattern.Example());
            BuildPalette();
            Check(); ShowEditor();
        }
        select.DropDownClosed += (_, _) => Switch(select.Text.Trim());
        select.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == System.Windows.Input.Key.Enter) { e.Handled = true; select.IsDropDownOpen = false; Switch(select.Text.Trim()); }
        };
        select.LostKeyboardFocus += (_, _) =>
        {
            if (!select.IsDropDownOpen && !select.IsKeyboardFocusWithin && select.IsLoaded) Switch(select.Text.Trim());
        };
        var flags = new UniformGrid { Columns = 2, Margin = new Thickness(0, 5, 0, 0) };
        foreach (var (i, title) in new[] { (3, "启用步骤"), (4, "失败时停止"), (5, "界面显示"), (6, "记录结果") })
        {
            var flag = new CheckBox { Content = title, IsChecked = s.Cells[i] == "1" };
            flag.Click += (_, _) => { Set(i, flag.IsChecked == true ? "1" : "0"); Check(); };
            flags.Children.Add(flag);
        }
        Editor.Children.Add(flags);
        var comment = Field(Editor, "备注", s.Cells[15], x => Set(15, x));
        comment.TextWrapping = TextWrapping.Wrap;
        comment.AcceptsReturn = true;
        comment.MaxHeight = 85;
        comment.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
        Parameters.Children.Add(new TextBlock { Text = "输入参数", Foreground = accent, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 3) });
        void ChangeRaw(string value)
        {
            Set(7, value);
            if (rawInput != null && rawInput.Text != value) rawInput.Text = value;
        }
        bool known = catalog.ByName.TryGetValue(s.Method, out var definition);
        var parts = definition?.Decode(Methods.Output(s));
        bool raw = editingRaw || parts == null;
        if (!raw && s.Method == "DOWrite" && relays.Pins.Count > 0 &&
            definition?.Separator == "|" && RelayWrite.Decode(s.Input) is { } write &&
            write.Outputs.DistinctBy(o => o.Channel).Count() == write.Outputs.Count)
        {
            BuildRelayEditor(s, definition, write, ChangeRaw);
        }
        else if (!raw && definition != null && parts != null)
        {
            if (definition.Format == "None")
                Parameters.Children.Add(new TextBlock { Text = s.Method == "NumTest" ? "参数留空，在“限值与测量”中填写 MeasVal。" : "此方法无需输入参数。", TextWrapping = TextWrapping.Wrap, Foreground = muted });
            foreach (var p in definition.Parameters.Where(p => p.Visible(parts)))
            {
                string current = parts.GetValueOrDefault(p.Key, "");
                string title = p.Key + (p.Unit == "" ? "" : " (" + p.Unit + ")");
                void Update(string value)
                {
                    parts[p.Key] = value;
                    bool redraw = false;
                    foreach (var child in definition.Parameters.Where(x => x.When.StartsWith(p.Key + "=", StringComparison.Ordinal)))
                    {
                        if (child.Visible(parts)) parts.TryAdd(child.Key, child.Default);
                        else parts.Remove(child.Key);
                        redraw = true;
                    }
                    ChangeRaw(definition.Serialize(parts));
                    if (redraw) ShowEditor();
                }
                if (p.Type is "Enum" or "Bool")
                {
                    var values = p.Choices();
                    if (!p.Required) values = ["", .. values];
                    Choice(title, current, values, Update);
                }
                else if (p.IsArray)
                {
                    var text = Field(Parameters, title, current.Trim('[', ']'), v =>
                        Update(!p.Required && v.Trim() == "" ? "" : "[" + v.Trim().Trim('[', ']') + "]"));
                    text.ToolTip = "以空格分隔，自动添加方括号";
                    text.TextWrapping = TextWrapping.Wrap;
                    text.MaxHeight = 115;
                    text.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
                }
                else if (p.Type == "FilePath")
                {
                    var line = new DockPanel { Margin = new Thickness(0, 3, 0, 3) };
                    line.Children.Add(new TextBlock { Text = title, Width = 91, VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap });
                    var browse = new Button { Content = "浏览", Margin = new Thickness(4, 0, 0, 0) };
                    DockPanel.SetDock(browse, Dock.Right);
                    line.Children.Add(browse);
                    var text = new TextBox { Text = current, IsUndoEnabled = false };
                    text.TextChanged += (_, _) => Update(text.Text);
                    browse.Click += (_, _) =>
                    {
                        var dlg = new Microsoft.Win32.OpenFileDialog();
                        if (dlg.ShowDialog(this) == true) text.Text = dlg.FileName;
                    };
                    line.Children.Add(text);
                    Parameters.Children.Add(line);
                }
                else
                {
                    var text = Field(Parameters, title, current, Update);
                    text.ToolTip = $"{p.Type}   {(p.Required ? "必填" : "可选")}  " + (p.Min == "" && p.Max == "" ? "" : $"{p.Min} ~ {p.Max}");
                }
            }
        }
        var toolbar = new DockPanel { Margin = new Thickness(0, 6, 0, 4) };
        if (known)
        {
            var toggle = new Button { Content = raw ? "返回表单" : "编辑原文", Padding = new Thickness(6, 3, 6, 3), FontSize = 12 };
            DockPanel.SetDock(toggle, Dock.Right);
            toggle.Click += (_, _) =>
            {
                editingRaw = !raw;
                ShowEditor();
                if (raw && rawInput?.IsReadOnly == false) Status.Text = "请核对参数名和分隔符，当前保留原文编辑。";
            };
            toolbar.Children.Add(toggle);
        }
        toolbar.Children.Add(new TextBlock { Text = raw ? "InputParameter" : "导出预览", Foreground = muted, VerticalAlignment = VerticalAlignment.Center });
        Parameters.Children.Add(toolbar);
        rawInput = new TextBox
        {
            Text = raw ? s.Input : Methods.Output(s),
            IsReadOnly = !raw,
            IsUndoEnabled = false,
            TextWrapping = TextWrapping.Wrap,
            FontFamily = new FontFamily("Consolas, Microsoft YaHei UI"),
            Background = raw ? Brushes.White : new SolidColorBrush(Color.FromRgb(240, 246, 248)),
            MinHeight = 40,
            MaxHeight = 105,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        };
        if (raw) rawInput.TextChanged += (_, _) => Set(7, rawInput.Text);
        Parameters.Children.Add(rawInput);
        var comparisons = Core.Validation.Comparisons.ToDictionary(x => x.Key, x => $"{x.Key}  ({x.Value})");
        comparisons.TryAdd(s.Cells[10], s.Cells[10]);
        var comparisonBox = new ComboBox
        {
            ItemsSource = comparisons.Prepend(new KeyValuePair<string, string>("", "无比较")).DistinctBy(x => x.Key),
            DisplayMemberPath = "Value",
            SelectedValuePath = "Key",
            SelectedValue = s.Cells[10],
            MaxDropDownHeight = 480,
            FontFamily = new FontFamily("Consolas, Microsoft YaHei UI")
        };
        comparisonBox.SelectionChanged += (_, _) =>
        {
            if (comparisonBox.SelectedValue is string code) Set(10, code);
        };
        Line(Measurement, "CompType", comparisonBox);
        Field(Measurement, "MeasVal", s.Cells[8], x => Set(8, x));
        Field(Measurement, "LimitItem", s.Cells[9], x => Set(9, x));
        Field(Measurement, "单位（可选）", s.Cells[14], x => Set(14, x));
        Field(Limits, "规格值 N", s.Cells[13], x => Set(13, x));
        Field(Limits, "下限 L", s.Cells[11], x => Set(11, x));
        Field(Limits, "上限 M", s.Cells[12], x => Set(12, x));
        preview = new TextBlock { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 5, 0, 6), Foreground = accent };
        Limits.Children.Add(preview);
        UpdateLimitPreview();
    }
    void UpdateLimitPreview()
    {
        if (preview == null || step == null) return;
        preview.Text = step.Limits == "" ? "可填写数值或公式，如 =N" + step.Row + "-0.5" : "计算结果    " + step.Limits;
    }
}
