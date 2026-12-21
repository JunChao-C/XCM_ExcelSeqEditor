using System.Globalization;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace ExcelSeqEditor.Core;

public sealed class ParameterDefinition
{
    public static string[] Types { get; } = ["String", "Int", "Double", "Bool", "Enum", "Hex", "HexArray", "IntArray", "BoolArray", "FilePath"];
    public string Key { get; set; } = "Value";
    public string Type { get; set; } = "String";
    public string Default { get; set; } = "";
    public bool Required { get; set; } = true;
    public string Options { get; set; } = "";
    public string Min { get; set; } = "";
    public string Max { get; set; } = "";
    public string Unit { get; set; } = "";
    public string When { get; set; } = "";
    [JsonIgnore] public bool IsArray => Type.EndsWith("Array", StringComparison.Ordinal);
    public string[] Choices() => Type == "Bool" ? ["True", "False"] :
        Type == "Enum" ? Options.Split([',', '，'], StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries) : [];
    public bool Visible(IReadOnlyDictionary<string, string> values)
    {
        if (When.Length == 0) return true;
        var pair = When.Split('=', 2);
        return pair.Length == 2 && values.GetValueOrDefault(pair[0]) == pair[1];
    }
}

public sealed class MethodDefinition
{
    public string Name { get; set; } = "";
    public string Category { get; set; } = "自定义";
    public string Description { get; set; } = "";
    public string Format { get; set; } = "KeyValue";
    public string Separator { get; set; } = "|";
    public List<ParameterDefinition> Parameters { get; set; } = [];

    public Dictionary<string, string> Defaults() => Parameters.ToDictionary(x => x.Key, x => x.Default);
    public string Example() => Serialize(Defaults());
    public string Serialize(IReadOnlyDictionary<string, string> values)
    {
        if (Format == "None") return "";
        if (Format == "Single") return values.GetValueOrDefault(Parameters[0].Key, "");
        return string.Join(Separator, Parameters.Where(p => p.Visible(values))
            .Where(p => p.Required || !string.IsNullOrEmpty(values.GetValueOrDefault(p.Key)))
            .Select(p => p.Key + "=" + values.GetValueOrDefault(p.Key, "")));
    }
    public Dictionary<string, string>? Decode(string input)
    {
        if (Format == "None") return input == "" ? new() : null;
        if (Format == "Single") return new() { [Parameters[0].Key] = input };
        var parts = Methods.Parse(input, Separator);
        if (parts == null || parts.Keys.Any(k => !Parameters.Any(p => p.Key == k && p.Visible(parts)))) return null;
        return parts;
    }
    public void Validate()
    {
        void Require(bool valid, string reason)
        {
            if (!valid) throw new InvalidDataException($"Method「{Name}」{reason}");
        }
        Require(!string.IsNullOrWhiteSpace(Name) && Name == Name.Trim() && !Name.Any(char.IsControl), "请填写有效名称");
        Require(!string.IsNullOrWhiteSpace(Category) && Description != null, "分类或说明无效");
        if (Parameters == null || Separator == null) throw new InvalidDataException(Name + " 参数定义不完整");
        Require(Format switch { "None" => Parameters.Count == 0, "Single" => Parameters.Count == 1, "KeyValue" => Parameters.Count > 0, _ => false },
            "无参数需 0 行，单值需 1 行，键值对至少 1 行");
        Require(Format != "KeyValue" || Separator.Length == 1 && !char.IsWhiteSpace(Separator[0]) && !Separator.Contains('='), "分隔符应为一个字符，不能使用空格或等号");
        Require(Name != "CANClose" || Format == "Single", "CANClose 只支持单值通道名");
        Require(Name != "NumTest" || Format == "None", "NumTest 必须无输入参数");
        var seen = new Dictionary<string, ParameterDefinition>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in Parameters)
        {
            if (p == null || new[] { p.Key, p.Type, p.Options, p.When, p.Min, p.Max, p.Default, p.Unit }.Any(x => x == null))
                throw new InvalidDataException(Name + " 参数字段不能为 null");
            Require(!string.IsNullOrWhiteSpace(p.Key) && p.Key == p.Key.Trim() && !p.Key.Contains('=') &&
                (Format != "KeyValue" || !p.Key.Contains(Separator)) && !seen.ContainsKey(p.Key), $"参数名无效或重复：{p.Key}");
            Require(ParameterDefinition.Types.Contains(p.Type), p.Key + " 类型无效");
            Require(Format != "KeyValue" || !p.Default.Contains(Separator) && p.Choices().All(x => !x.Contains(Separator)), p.Key + " 的值含分隔符");
            if (p.Type == "Enum") Require(p.Choices().Length > 0 && p.Choices().Distinct().Count() == p.Choices().Length, p.Key + " 需要不重复的枚举选项");
            if (p.Min != "" || p.Max != "")
            {
                Require(p.Type is "Int" or "Double", p.Key + " 仅数值参数支持上下限");
                foreach (var v in new[] { p.Min, p.Max }.Where(x => x != ""))
                    Require(decimal.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out _), p.Key + " 范围必须为数字");
                Require(p.Min == "" || p.Max == "" || LimitsMath.Number(p.Min) <= LimitsMath.Number(p.Max), p.Key + " 下限大于上限");
            }
            if (p.When != "")
            {
                var pair = p.When.Split('=', 2);
                Require(pair.Length == 2 && seen.TryGetValue(pair[0], out var parent) && parent.Key == pair[0] &&
                    parent.When == "" && parent.Choices().Contains(pair[1]), p.Key + " 条件需引用前面的无条件 Enum 或 Bool，例如 IoMode=CAN FD");
            }
            if (p.Default != "" && !(p.IsArray && p.Default == "[]") && Methods.ValueProblem(p, p.Default) is string error)
                throw new InvalidDataException($"{Name} 默认值错误，{error}");
            seen.Add(p.Key, p);
        }
    }
}

public sealed class MethodCatalog
{
    internal static readonly JsonSerializerOptions Options = new()
    {
        WriteIndented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow
    };
    public static MethodCatalog Default { get; } = LoadDefaults();
    static MethodCatalog LoadDefaults()
    {
        using var stream = typeof(MethodCatalog).Assembly.GetManifestResourceStream("Methods.json")!;
        using var reader = new StreamReader(stream);
        return FromJson(reader.ReadToEnd());
    }
    public IReadOnlyDictionary<string, MethodDefinition> ByName { get; }
    public MethodCatalog(IEnumerable<MethodDefinition> methods)
    {
        var result = new Dictionary<string, MethodDefinition>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var m in methods)
        {
            if (m == null) throw new InvalidDataException("Method 定义不能为空");
            m.Validate();
            if (!names.Add(m.Name)) throw new InvalidDataException("Method 名称重复：" + m.Name);
            result.Add(m.Name, m);
        }
        if (result.Count == 0) throw new InvalidDataException("请至少保留一个 Method");
        ByName = result;
    }
    public static MethodCatalog FromJson(string json) => new(JsonSerializer.Deserialize<List<MethodDefinition>>(json, Options)
        ?? throw new InvalidDataException("配置应为 JSON 数组"));
    public static string Serialize(IEnumerable<MethodDefinition> methods) => JsonSerializer.Serialize(methods, Options);
    public string Json() => Serialize(ByName.Values);
    public static MethodDefinition Clone(MethodDefinition item) => JsonSerializer.Deserialize<MethodDefinition>(
        JsonSerializer.Serialize(item, Options), Options)!;
}

public sealed class MethodStore(string path)
{
    public string FileName { get; } = Path.GetFullPath(path);
    string? original;
    public MethodCatalog Load()
    {
        if (!File.Exists(FileName)) Save(MethodCatalog.Default);
        original = File.ReadAllText(FileName);
        return MethodCatalog.FromJson(original);
    }
    public void Save(MethodCatalog catalog)
    {
        var folder = Path.GetDirectoryName(FileName)!;
        Directory.CreateDirectory(folder);
        var temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            File.WriteAllText(temp, catalog.Json());
            var content = File.ReadAllText(temp);
            MethodCatalog.FromJson(content);
            if (File.Exists(FileName))
            {
                if (File.ReadAllText(FileName) != original)
                    throw new IOException("配置已在其他窗口或程序中修改，请先导出当前草稿再重新加载。");
                var backups = Directory.CreateDirectory(Path.Combine(folder, "Backup"));
                File.Replace(temp, FileName, Path.Combine(backups.FullName, $"Methods_{DateTime.Now:yyyyMMdd_HHmmss_fff}_{Guid.NewGuid():N}.json"));
            }
            else File.Move(temp, FileName);
            original = content;
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}
