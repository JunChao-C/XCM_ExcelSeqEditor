using ExcelSeqEditor.Core;
using System.Windows;
using System.Windows.Controls;

namespace ExcelSeqEditor;

public partial class MainWindow
{
    void ReviewRelays(object sender, RoutedEventArgs e)
    {
        if (book == null) return;
        var review = new RelayReviewWindow(Plan.Projects, Projects.SelectedItems.Cast<Project>(), relays) { Owner = this };
        if (review.ShowDialog() == true && review.Target is { } target)
        {
            BindProjects(target.Project, target.Position - 1);
            Settings.SelectedIndex = 0;
        }
    }

    void BuildRelayEditor(Step s, MethodDefinition method, RelayWrite write, Action<string> update)
    {
        var station = relays.Pins.FirstOrDefault(p => p.Module == write.Module)?.Station ?? "未定义";
        var bar = new DockPanel { Margin = new Thickness(0, 2, 0, 4) };
        var edit = new Button { Content = "选择信号…", Margin = new Thickness(0), Padding = new Thickness(9, 4, 9, 4) };
        edit.Click += (_, _) => Try(() =>
        {
            var definition = method.Parameters.FirstOrDefault(p => p.Key == "Module");
            var cards = definition?.Type == "Enum" ? definition.Choices() : relays.Pins.Select(p => p.Module);
            var picker = new RelayPicker(relays, write, cards) { Owner = this };
            if (picker.ShowDialog() == true && s == step && picker.Result is string result && result != write.Encode())
            {
                update(result);
                Check();
                ShowEditor();
            }
        });
        DockPanel.SetDock(edit, Dock.Right);
        bar.Children.Add(edit);
        var summary = new TextBlock { FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center,
            TextWrapping = TextWrapping.Wrap };
        void RefreshSummary() => summary.Text = $"{station}   /   {write.Module}   ·   " +
            RelayPicker.CountSummary(write.Outputs.Count, write.Outputs.Count(o => o.Value == "1"));
        RefreshSummary();
        bar.Children.Add(summary);
        Parameters.Children.Add(bar);
        for (int i = 0; i < write.Outputs.Count; i++)
        {
            int index = i;
            var output = write.Outputs[index];
            var pin = relays.Find(write.Module, output.Channel);
            var line = new DockPanel { Margin = new Thickness(0, 1, 0, 1) };
            var combo = new ComboBox { Width = 60, ItemsSource = new[] { "0", "1" }, SelectedItem = output.Value };
            combo.SelectionChanged += (_, _) =>
            {
                if (combo.SelectedItem is not string value || s != step) return;
                write.Outputs[index] = output with { Value = value };
                RefreshSummary();
                update(write.Encode());
            };
            DockPanel.SetDock(combo, Dock.Right);
            line.Children.Add(combo);
            line.Children.Add(new TextBlock { Text = $"CH{output.Channel}", Width = 54, Foreground = muted, VerticalAlignment = VerticalAlignment.Center });
            var name = pin == null ? "未定义" : pin.Signal + (pin.Available ? "" : $"（{pin.State}）");
            var label = $"{name}    {pin?.Description}".ReplaceLineEndings(" ");
            line.Children.Add(new TextBlock { Text = label, ToolTip = label + " " + pin?.Comment, TextTrimming = TextTrimming.CharacterEllipsis,
                VerticalAlignment = VerticalAlignment.Center, Foreground = pin?.Available == true ? accent : System.Windows.Media.Brushes.DarkOrange });
            Parameters.Children.Add(line);
        }
    }
}
