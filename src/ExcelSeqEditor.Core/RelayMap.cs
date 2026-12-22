using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelSeqEditor.Core;

public sealed record RelayPin
{
    public string Station { get; set; } = "";
    public string Module { get; set; } = "";
    public int Channel { get; set; }
    public string Signal { get; set; } = "";
    public string Description { get; set; } = "";
    public string State { get; set; } = "正常";
    public string Comment { get; set; } = "";
    [System.Text.Json.Serialization.JsonIgnore]
    public bool Available => State == "正常" && !Signal.Equals("NC", StringComparison.OrdinalIgnoreCase);
    public static string Card(string value)
    {
        var match = Regex.Match(value.Trim(), @"^(?:DO)?([0-9]+)$", RegexOptions.IgnoreCase);
        if (!match.Success || !int.TryParse(match.Groups[1].Value, out int number))
            throw new InvalidDataException($"无效 DO 卡号 “{value}”，请填写 DO1 等编号。");
        return $"DO{number}";
    }
}

public sealed class RelayMap
{
    readonly Dictionary<(string, int), RelayPin> pins = [];
    public IReadOnlyCollection<RelayPin> Pins => pins.Values;
    public RelayPin? Find(string module, int channel) => pins.GetValueOrDefault((module, channel));

    public RelayMap(IEnumerable<RelayPin> rows)
    {
        Dictionary<string, string> owners = [];
        foreach (var item in rows)
        {
            if (item == null || string.IsNullOrWhiteSpace(item.Station) || string.IsNullOrWhiteSpace(item.Signal)
                || string.IsNullOrWhiteSpace(item.Module) || item.Channel < 0 || item.State is not ("正常" or "停用" or "NC"))
                throw new InvalidDataException("请填写工站、DO 卡、非负通道号、信号和有效状态。");
            var pin = item with { Station = item.Station.Trim(), Module = RelayPin.Card(item.Module),
                Signal = item.Signal.Trim(), Description = item.Description ?? "", Comment = item.Comment ?? "" };
            if (pin.Signal.Equals("NC", StringComparison.OrdinalIgnoreCase)) pin.State = "NC";
            if (owners.TryGetValue(pin.Module, out var owner) && owner != pin.Station)
                throw new InvalidDataException($"{pin.Module} 同时属于 {owner} 和 {pin.Station}。同一 DO 卡只能属于一个工站，请核对卡号。");
            owners[pin.Module] = pin.Station;
            if (!pins.TryAdd((pin.Module, pin.Channel), pin))
                throw new InvalidDataException($"{pin.Module} CH{pin.Channel} 重复定义。");
        }
    }

    static readonly JsonSerializerOptions Options = new() { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    public string Json() => JsonSerializer.Serialize(Pins, Options);
    public static RelayMap Parse(string json) => new(JsonSerializer.Deserialize<RelayPin[]>(json)
        ?? throw new InvalidDataException("继电器配置为空。"));

    public RelayMap Merge(RelayMap imported, bool replace)
    {
        var next = pins.ToDictionary(x => x.Key, x => x.Value);
        foreach (var (key, pin) in imported.pins)
        {
            if (next.TryGetValue(key, out var old))
            {
                if (pin.Station != old.Station) throw new InvalidDataException($"{pin.Module} 已属于 {old.Station}，请核对工站。");
                if (!replace) continue;
            }
            next[key] = pin;
        }
        return new RelayMap(next.Values);
    }
}

public sealed class RelayStore(string file)
{
    public string FileName { get; } = Path.GetFullPath(file);
    string? original;
    public RelayMap Load()
    {
        original = File.Exists(FileName) ? File.ReadAllText(FileName) : null;
        return original == null ? new RelayMap([]) : RelayMap.Parse(original);
    }
    public void Save(RelayMap map)
    {
        var folder = Directory.CreateDirectory(Path.GetDirectoryName(FileName)!);
        string temp = Path.Combine(folder.FullName, Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            string json = map.Json();
            File.WriteAllText(temp, json);
            RelayMap.Parse(File.ReadAllText(temp));
            if (original != null)
            {
                if (!File.Exists(FileName) || File.ReadAllText(FileName) != original)
                    throw new IOException("本地继电器配置已改变，请重新加载后再保存。");
                var backup = Directory.CreateDirectory(Path.Combine(folder.FullName, "Backup"));
                File.Replace(temp, FileName, Path.Combine(backup.FullName, $"RelayMap_{DateTime.Now:yyyyMMdd_HHmmss}_{Guid.NewGuid():N}.json"));
            }
            else File.Move(temp, FileName);
            original = json;
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}
