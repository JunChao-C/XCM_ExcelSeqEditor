using ExcelSeqEditor.Core;
using System.Windows;
using System.Windows.Controls;

namespace ExcelSeqEditor;

public partial class RelayPicker : Window
{
    internal sealed record Card(string Module, string Title);
    internal sealed class Row(int channel, RelayPin? pin, string? current)
    {
        public int Channel => channel;
        public string Address => $"CH{channel}";
        public string Name => pin?.Signal ?? "未定义";
        public string Description => pin?.Description ?? "";
        public string State => pin?.State ?? "未定义";
        public string Hint => $"{Name}  {Description}  {pin?.Comment}";
        public bool Selectable => pin?.Available == true || current != null;
        public bool Selected { get; set; } = current != null;
        public string Value { get; set; } = current ?? "0";
        public string[] Choices { get; } = ["0", "1"];
    }

    readonly RelayMap map;
    readonly RelayWrite original;
    readonly List<Row> order = [];
    List<Row> rows = [];
    string module = "";
    internal string? Result { get; private set; }

    internal RelayPicker(RelayMap map, RelayWrite write, IEnumerable<string> modules)
    {
        InitializeComponent();
        this.map = map;
        original = write;
        Cards.ItemsSource = modules.Append(write.Module).Distinct().Select(m =>
        {
            string station = map.Pins.FirstOrDefault(p => p.Module == m)?.Station ?? "未定义";
            return new Card(m, $"{m}   /   {station}");
        }).ToList();
        Cards.SelectedValue = write.Module;
    }

    void SelectCard(object sender, SelectionChangedEventArgs e)
    {
        if (Cards.SelectedItem is not Card card) return;
        module = card.Module;
        order.Clear();
        if (module == original.Module)
            foreach (var o in original.Outputs) order.Add(new Row(o.Channel, map.Find(module, o.Channel), o.Value));
        rows = order.Concat(map.Pins.Where(p => p.Module == module).Select(p => new Row(p.Channel, p, null)))
            .DistinctBy(p => p.Channel).OrderBy(p => p.Channel).ToList();
        Note.Text = module != original.Module ? "切换 DO 卡将替换原有通道。请重新选择信号并核对输出值，取消可保留原步骤。"
            : "勾选通道并指定输出值 0 / 1。保留原顺序，新勾选的通道追加到末尾。搜索不会清除选择。";
        if (!map.Pins.Any(p => p.Module == module)) Note.Text = "该卡尚未定义，请前往工具 → 继电器工站管理导入。";
        Query.Clear();
        Filter();
        Update();
    }
    void Filter()
    {
        string text = Query.Text.Trim();
        Signals.ItemsSource = rows.Where(p => (p.Address + " " + p.Hint).Contains(text, StringComparison.OrdinalIgnoreCase)).ToList();
    }
    void Search(object sender, TextChangedEventArgs e) => Filter();

    void SelectPin(object sender, RoutedEventArgs e)
    {
        var box = (CheckBox)sender;
        var row = (Row)box.DataContext;
        row.Selected = box.IsChecked == true;
        if (row.Selected) order.Add(row);
        else order.Remove(row);
        Signals.Items.Refresh();
        Update();
    }
    void ValueChanged(object sender, SelectionChangedEventArgs e)
    {
        if (sender is ComboBox { SelectedItem: string value, DataContext: Row row })
        {
            row.Value = value;
            Update();
        }
    }
    string Encode() => new RelayWrite(module, order.Select(p => new RelayOutput(p.Channel, p.Value)).ToList()).Encode();
    internal static string CountSummary(int total, int ones) => $"{total} 路（置 1：{ones}，置 0：{total - ones}）";
    void Update() => Preview.Text = $"已选 {CountSummary(order.Count, order.Count(p => p.Value == "1"))}  ·  {Encode()}";
    void Apply(object sender, RoutedEventArgs e)
    {
        if (order.Count == 0) { MessageBox.Show(this, "请至少选择一个通道。"); return; }
        Result = Encode();
        DialogResult = true;
    }
}
