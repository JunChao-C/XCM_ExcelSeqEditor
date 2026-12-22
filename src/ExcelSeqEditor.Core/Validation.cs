namespace ExcelSeqEditor.Core;

public record Issue(Project Project, Step? Step, string Message, bool Error)
{
    public string Description => $"{(Error ? "错误" : "提醒")}   {Project.Sheet}  /  {(Step == null ? "Main" : $"第 {Step.Row} 行  {Step.Method}")}    {Message}";
}
public static class Validation
{
    // The UI shows the operator, while column K stores only the short code.
    public static IReadOnlyDictionary<string, string> Comparisons { get; } = new Dictionary<string, string>
    {
        ["EQ"] = "==", ["EQT"] = "== +/-", ["NE"] = "!=",
        ["GT"] = ">", ["LT"] = "<", ["GE"] = ">=", ["LE"] = "<=",
        ["GTLT"] = "> <", ["GELE"] = ">= <=", ["GELT"] = ">= <", ["GTLE"] = "> <=",
        ["LTGT"] = "< >", ["LEGE"] = "<= >=", ["LEGT"] = "<= >", ["LTGE"] = "< >="
    };

    public static List<Issue> Check(Plan plan, MethodCatalog? catalog = null, RelayMap? relays = null)
    {
        catalog ??= MethodCatalog.Default;
        plan.Refresh();
        List<Issue> result = [];
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Main" };
        foreach (var p in plan.Projects)
        {
            if (!names.Add(p.Sheet) || string.IsNullOrWhiteSpace(p.Sheet) || p.Sheet.Length > 31 ||
                p.Sheet.IndexOfAny("[]:*?/\\".ToCharArray()) >= 0 || p.Sheet.StartsWith('\'') || p.Sheet.EndsWith('\''))
                result.Add(new(p, null, "工作表名称无效或重复", true));
            if (string.IsNullOrWhiteSpace(p.Name) || p.Main[3] is not ("0" or "1"))
                result.Add(new(p, null, "检查项目名称或启用状态", true));
            foreach (var s in p.Steps)
            {
                s.Status = "";
                s.RelaySummary = null;
                void Add(string message, bool error = true)
                {
                    if (error || s.Status == "") s.Status = error ? "错误" : "提醒";
                    result.Add(new(p, s, message, error));
                }
                var c = s.Cells;
                if (c.Skip(3).Take(4).Any(x => x is not ("0" or "1"))) Add("D 至 G 列的标志必须为 0 或 1");
                if (string.IsNullOrWhiteSpace(s.Name)) Add("步骤名为空", false);
                if (string.IsNullOrWhiteSpace(s.Method))
                {
                    if (s.Enabled) Add("已启用的步骤必须填写 StepType");
                }
                else if (!catalog.ByName.TryGetValue(s.Method, out var definition)) Add("未知 Method，按原文保存", false);
                else
                {
                    if (Methods.Output(s) != s.Input) Add("导出时转换为 " + Methods.Output(s), false);
                    if (Methods.Problem(s, definition) is string message)
                    {
                        bool legacy = s.Method == "DOWrite" && message.StartsWith("CH 有") &&
                            s.Original is { } raw && raw[1] == s.Method && raw[7] == s.Input && raw[3] == c[3];
                        Add(legacy ? "原表保留，请核对。" + message : message, !legacy);
                    }
                }
                if (s.Method == "DOWrite" && RelayWrite.Decode(s.Input) is { } write)
                {
                    if (write.Outputs.DistinctBy(o => o.Channel).Count() != write.Outputs.Count)
                        Add("DOWrite 步骤内存在重复通道", s.Original?[7] != s.Input);
                    if (relays is { Pins.Count: > 0 })
                    {
                        s.RelaySummary = write.Summary(relays);
                        foreach (var output in write.Outputs)
                        {
                            var pin = relays.Find(write.Module, output.Channel);
                            if (pin?.Available != true)
                                Add($"{write.Module} CH{output.Channel}：{pin?.State ?? "未定义"}，请核对继电器工站配置。", false);
                        }
                    }
                }
                foreach (int col in new[] { 13, 11, 12 })
                {
                    if (c[col] == "") continue;
                    try
                    {
                        s.Cache[col] = LimitsMath.Calculate(p, s, col);
                        LimitsMath.Number(s.Cache[col]);
                    }
                    catch (Exception ex) when (ex is FormatException or ArithmeticException)
                    {
                        s.Cache[col] = "无效";
                        Add($"{(char)('A' + col)}{s.Row} 数值或公式无效。{ex.Message}");
                    }
                }
                if (c[10] is ("" or "GTLT" or "GELE" or "GELT" or "GTLE" or "LTGT" or "LEGE" or "LEGT" or "LTGE")
                   && decimal.TryParse(s.Value(11), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var low)
                   && decimal.TryParse(s.Value(12), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var high) && low > high)
                    Add("LimitLow 大于 LimitHigh");
                if (c[10] != "" && !Comparisons.ContainsKey(c[10])) Add($"未知 CompType “{c[10]}”，请在限值中重新选择");
            }
        }
        return result;
    }
}
