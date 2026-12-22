namespace ExcelSeqEditor.Core;

public sealed record RelayOutput(int Channel, string Value);

public sealed class RelayWrite(string module, List<RelayOutput> outputs)
{
    public string Module { get; } = module;
    public List<RelayOutput> Outputs { get; } = outputs;

    public static RelayWrite? Decode(string text)
    {
        var fields = Methods.Parse(text);
        if (fields == null || fields.Count != 3 || !fields.TryGetValue("Module", out var card) ||
            !fields.TryGetValue("CH", out var channels) || !fields.TryGetValue("Val", out var values)) return null;
        var ch = Methods.ListItems(channels);
        var val = Methods.ListItems(values);
        if (ch.Length == 0 || ch.Length != val.Length || card.Length == 0) return null;
        List<RelayOutput> rows = [];
        for (int i = 0; i < ch.Length; i++)
        {
            if (!int.TryParse(ch[i], out int n) || n < 0 || val[i] is not ("0" or "1")) return null;
            rows.Add(new(n, val[i]));
        }
        return new(card, rows);
    }

    public string Encode() => $"Module={Module}|CH=[{string.Join(" ", Outputs.Select(o => o.Channel))}]|Val=[{string.Join(" ", Outputs.Select(o => o.Value))}]";

    public string Summary(RelayMap map)
    {
        var names = Outputs.Select(o => $"{map.Find(Module, o.Channel)?.Signal ?? $"CH{o.Channel}"}={o.Value}");
        return $"{Module}  ·  {string.Join("，", names)}";
    }
}
