using System.Globalization;
using System.Text.RegularExpressions;

namespace ExcelSeqEditor.Core;

public static class Methods
{
    public static string Output(Step s) => s.Method == "CANClose" && Regex.IsMatch(s.Input, @"^Module=CAN\d+$")
        ? s.Input[7..] : s.Input;

    public static Dictionary<string, string>? Parse(string raw, string separator = "|")
    {
        Dictionary<string, string> result = new();
        if (raw.Length == 0) return result;
        foreach (var part in raw.Split(separator, StringSplitOptions.None))
        {
            var pair = part.Split('=', 2);
            if (pair.Length != 2 || string.IsNullOrWhiteSpace(pair[0]) || !result.TryAdd(pair[0], pair[1])) return null;
        }
        return result;
    }
    public static string[] ListItems(string v) => v.StartsWith('[') && v.EndsWith(']')
        ? v[1..^1].Split(' ', StringSplitOptions.RemoveEmptyEntries) : [];
    public static bool IsHexByte(string item) => item.Length == 2 && item.All(char.IsAsciiHexDigit);

    public static string? ValueProblem(ParameterDefinition p, string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return p.Required ? p.Key + " 不能为空" : null;
        bool Integer(string x) => int.TryParse(x, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out _);
        if (p.Type is "Int" or "Double")
        {
            if (p.Type == "Int" && !Integer(value)) return p.Key + " 应为整数";
            if (!decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)) return p.Key + " 应为数字";
            if (p.Min != "" && number < LimitsMath.Number(p.Min)) return p.Key + " 不能小于 " + p.Min;
            if (p.Max != "" && number > LimitsMath.Number(p.Max)) return p.Key + " 不能大于 " + p.Max;
        }
        if (p.Type is "Bool" or "Enum" && !p.Choices().Contains(value)) return p.Key + " 请从列表选择";
        if (p.Type == "Hex" && !Regex.IsMatch(value, "^[0-9A-Fa-f]+$")) return p.Key + " 应为十六进制，省略 0x";
        if (p.IsArray)
        {
            var items = ListItems(value);
            bool valid = items.Length > 0 && p.Type switch
            {
                "BoolArray" => items.All(x => x is "0" or "1"),
                "HexArray" => items.All(IsHexByte),
                _ => items.All(Integer)
            };
            if (!valid) return p.Key + " 需要 " + p.Type + "，请用方括号及空格分隔各项";
        }
        return null;
    }
    public static string? Problem(Step step, MethodDefinition? definition = null)
    {
        definition ??= MethodCatalog.Default.ByName.GetValueOrDefault(step.Method);
        if (definition == null) return null;
        var text = Output(step);
        var d = definition.Decode(text);
        if (d == null) return "InputParameter 与定义不匹配，请检查参数名、分隔符及显示条件";
        foreach (var p in definition.Parameters.Where(p => p.Visible(d)))
            if (ValueProblem(p, d.GetValueOrDefault(p.Key, "")) is string error) return error;

        // Cross-field and protocol-specific checks beyond the general definition.
        string t = step.Method;
        if (t == "NumTest" && string.IsNullOrWhiteSpace(step.Cells[8])) return "MeasVal 不能为空";
        if (t == "CANClose" && !Regex.IsMatch(text, @"^CAN\d+$")) return "只填写通道名，如 CAN1";
        if (t == "DOWrite")
        {
            var ch = ListItems(d.GetValueOrDefault("CH", ""));
            var val = ListItems(d.GetValueOrDefault("Val", ""));
            if (ch.Length == 0 || ch.Any(x => !int.TryParse(x, out var n) || n < 0)) return "CH 应为非负整数列表";
            if (ch.Length != val.Length) return $"CH 有 {ch.Length} 个通道，Val 有 {val.Length} 个状态";
        }
        if (t is "CANWriteFrame" or "CANCycMsg" or "CANDisCycMsg" or "LINWrite" or "UDSOpen")
        {
            foreach (var key in new[] { "ID", "TxID", "RxID" })
                if (d.TryGetValue(key, out var x) && (!uint.TryParse(x, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var id)
                   || id > (t == "LINWrite" ? 0x3F : 0x1FFFFFFF))) return key + " 超出范围";
            var length = ListItems(d.GetValueOrDefault("Data", "")).Length;
            if ((t == "LINWrite" || d.GetValueOrDefault("MsgType") == "CAN") && length > 8) return "Data 超过 8 字节";
            if (d.GetValueOrDefault("MsgType") == "CAN FD" && length is not (<= 8 or 12 or 16 or 20 or 24 or 32 or 48 or 64))
                return "Data 的 CAN FD 长度不合法";
        }
        return null;
    }
}
