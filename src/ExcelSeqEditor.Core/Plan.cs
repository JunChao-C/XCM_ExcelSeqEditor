using System.Globalization;
using System.Text.RegularExpressions;

namespace ExcelSeqEditor.Core;

public sealed class Plan
{
    public List<Project> Projects { get; init; } = [];
    public Plan Clone() => new() { Projects = Projects.Select(p => p.Clone()).ToList() };
    public void Refresh()
    {
        foreach (var p in Projects)
            for (int i = 0; i < p.Steps.Count; i++)
                p.Steps[i].SetPosition(i + 2);
    }
}

public sealed class Project
{
    public string[] Main { get; set; } = ["", "", "", "0", ""];
    public int SourceRow { get; init; }
    public string Template { get; init; } = "";
    public List<Step> Steps { get; init; } = [];
    public string Name => Main[1];
    public string Sheet => Main[2];
    public bool Enabled => Main[3] == "1";
    public string Detail => $"{Sheet}   ·   {Steps.Count} 步";
    public Project Clone(bool duplicate = false) => new()
    {
        Main = [.. Main],
        SourceRow = SourceRow,
        Template = Template,
        Steps = Steps.Select(s => s.Clone(duplicate)).ToList()
    };
}

public sealed class Step
{
    public Guid Id { get; init; } = Guid.NewGuid();
    public int SourceRow { get; init; }
    public int Row { get; set; } = 2;
    public string[] Cells { get; init; } = ["", "Wait", "Wait", "1", "0", "1", "1", "100", "", "", "", "", "", "", "", ""];
    public string[]? Original { get; init; }
    public string[] Cache { get; init; } = new string[16];
    public string Method => Cells[1];
    public string Name => Cells[2];
    public string Input => Cells[7];
    public string? RelaySummary { get; internal set; }
    public string ParameterDisplay => RelaySummary ?? Input;
    public string ParameterHint => RelaySummary == null ? Input : RelaySummary + "\n" + Input;
    public int Position => Row - 1;
    public bool Enabled => Cells[3] == "1";
    public string Status { get; set; } = "";
    public string Limits => Cells[11] == "" && Cells[12] == "" ? "" : $"{Value(11)} ~ {Value(12)} {Cells[14]}";
    public string Value(int col) => Cells[col].StartsWith('=') && col is 11 or 12 or 13 ? Cache[col] ?? "" : Cells[col];

    public Step Clone(bool duplicate = false) => new()
    {
        Id = duplicate ? Guid.NewGuid() : Id,
        SourceRow = SourceRow,
        Row = Row,
        Cells = [.. Cells],
        Original = duplicate ? null : Original,
        Cache = [.. Cache]
    };

    public void SetPosition(int next)
    {
        if (next != Row)
            for (int i = 11; i <= 13; i++)
                if (Cells[i].StartsWith('=')) Cells[i] = LimitsMath.Shift(Cells[i], next - Row);
        Row = next;
    }
}

// Only the sequence's arithmetic subset is evaluated. Unsupported formulas never use a stale result.
public static class LimitsMath
{
    static readonly Regex Reference = new(@"(?<![A-Za-z0-9_])(\$?N)(\d+)\b", RegexOptions.IgnoreCase);
    public static string Shift(string formula, int delta) =>
        Reference.Replace(formula, m => m.Groups[1].Value + (int.Parse(m.Groups[2].Value) + delta));

    public static decimal Number(string text) => decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);

    public static string Calculate(Project p, Step step, int col)
    {
        var text = step.Cells[col];
        if (!text.StartsWith('=')) return text;
        var expression = text[1..].Replace(" ", "");
        const string num = @"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?";
        var match = Regex.Match(expression, $@"^(?<a>\$?N\$?\d+|{num})(?:(?<op>[-+*/])(?<b>{num})(?<percent>%)?)?$", RegexOptions.IgnoreCase);
        if (!match.Success) throw new FormatException("仅支持数字、N 列引用及一次加减乘除或百分比运算");
        string left = match.Groups["a"].Value.Replace("$", "");
        decimal a;
        if (left.StartsWith("N", StringComparison.OrdinalIgnoreCase))
        {
            if (col == 13) throw new FormatException("规格值不能循环引用 N 列");
            int row = int.Parse(left[1..]);
            if (row < 2 || row > p.Steps.Count + 1) throw new FormatException("引用行超出范围");
            a = Number(Calculate(p, p.Steps[row - 2], 13));
        }
        else a = Number(left);
        if (match.Groups["op"].Success)
        {
            decimal b = Number(match.Groups["b"].Value) / (match.Groups["percent"].Success ? 100 : 1);
            a = match.Groups["op"].Value switch { "+" => a + b, "-" => a - b, "*" => a * b, _ => a / b };
        }
        return a.ToString("G29", CultureInfo.InvariantCulture);
    }
}
