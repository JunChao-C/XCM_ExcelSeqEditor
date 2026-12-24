namespace ExcelSeqEditor.Core;

// A record of a commanded 1, not feedback from the physical contacts.
public sealed class RelayClosure(Project project, int position, string module, int channel, RelayPin? pin)
{
    public Project Project => project;
    public string Sheet => project.Sheet;
    public int Position => position;
    public string StepName => project.Steps[position - 1].Name;
    public string Module => module;
    public int Channel => channel;
    public string Address => $"DO{channel} / CH{channel}";
    public string Station => pin?.Station ?? "—";
    public string Signal => pin?.Signal ?? "未映射";
    public string Description => pin?.Description.ReplaceLineEndings(" ") ?? "";
    public string Comment => pin?.Comment.ReplaceLineEndings(" ") ?? "";
    public string Mapping => pin == null ? "未映射" : pin.Available ? "" : pin.State;
}

public sealed class RelayReview
{
    public List<RelayClosure> SequenceEnd { get; } = [];
    public List<string> Warnings { get; } = [];
    public int AllOffCount { get; private set; }
    public string? LastAllOff { get; private set; }

    public static RelayReview Analyze(IEnumerable<Project> selected, RelayMap map, bool ignoreAllOff = false)
    {
        var report = new RelayReview();
        // Sheet boundaries never reset outputs. Keep only the last known 1 per physical address.
        var sequence = new Dictionary<(string Card, int Channel), RelayClosure>();
        void Clear(string? card)
        {
            if (card == null) sequence.Clear();
            else foreach (var key in sequence.Keys.Where(k => k.Card == card).ToArray()) sequence.Remove(key);
        }
        foreach (var sheet in selected)
        {
            for (int i = 0; i < sheet.Steps.Count; i++)
            {
                var step = sheet.Steps[i];
                if (!step.Enabled || step.Method is not ("DOWrite" or "DOOFF")) continue;
                int pos = i + 1;
                void Unknown(string? card, string reason)
                {
                    report.Warnings.Add($"{sheet.Sheet} 第 {pos} 步 {step.Name}：{reason}。{card ?? "所有卡"} 的状态从该步起未知，直至重新写入。");
                    Clear(card);
                }
                if (step.Method == "DOOFF" && step.Input == "All")
                {
                    report.AllOffCount++;
                    if (!ignoreAllOff)
                    {
                        report.LastAllOff = $"{sheet.Sheet} 第 {pos} 步";
                        Clear(null);
                    }
                    continue;
                }
                var fields = Methods.Parse(step.Input) ?? [];
                string raw = step.Method == "DOOFF" ? step.Input : fields.GetValueOrDefault("Module", "");
                string card;
                try { card = RelayPin.Card(raw); }
                catch (InvalidDataException) { Unknown(null, "无法识别 DO 卡"); continue; }
                if (step.Method == "DOOFF")
                {
                    Clear(card);
                    continue;
                }
                var write = RelayWrite.Decode(step.Input);
                if (write == null || write.Outputs.DistinctBy(o => o.Channel).Count() != write.Outputs.Count)
                {
                    int ch = Methods.ListItems(fields.GetValueOrDefault("CH", "")).Length;
                    int val = Methods.ListItems(fields.GetValueOrDefault("Val", "")).Length;
                    Unknown(card, ch != val ? $"CH {ch} 路，Val {val} 个，数量不符" : "通道重复或参数无效");
                    continue;
                }
                foreach (var output in write.Outputs)
                {
                    var key = (card, output.Channel);
                    if (output.Value == "0") { sequence.Remove(key); continue; }
                    sequence[key] = new RelayClosure(sheet, pos, card, output.Channel, map.Find(card, output.Channel));
                }
            }
        }
        report.SequenceEnd.AddRange(sequence.Values.OrderBy(h => int.Parse(h.Module[2..])).ThenBy(h => h.Channel));
        return report;
    }
}
