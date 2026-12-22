using ExcelSeqEditor.Core;

namespace ExcelSeqEditor;

internal sealed class RelayManagerViewModel(RelayMap initial)
{
    readonly string original = initial.Json();
    public List<RelayPin> Pins { get; private set; } = initial.Pins.Select(p => p with { }).ToList();
    public bool Dirty
    {
        get
        {
            try { return Snapshot().Json() != original; }
            catch (System.IO.InvalidDataException) { return true; }
        }
    }
    public RelayMap Snapshot() => new(Pins);
    public void Accept(RelayMap merged) => Pins = merged.Pins.Select(p => p with { }).ToList();
    public IEnumerable<RelayPin> Filter(string? station, string? card, string text) =>
        Pins.Where(p => (station == null || station == p.Station) && (card == null || card == p.Module)
            && $"{p.Module} CH{p.Channel} {p.Signal} {p.Description} {p.Comment}".Contains(text.Trim(), StringComparison.OrdinalIgnoreCase));

    public RelayPin Append(string station, string module)
    {
        if (string.IsNullOrWhiteSpace(station)) throw new System.IO.InvalidDataException("请填写工站名称。");
        string card = RelayPin.Card(module);
        var used = Pins.Where(p => p.Module == card).ToList();
        if (used.Any(p => p.Station != station.Trim()))
            throw new System.IO.InvalidDataException($"{card} 已归属其他工站。");
        var row = new RelayPin { Station = station.Trim(), Module = card,
            Channel = used.Count == 0 ? 0 : checked(used.Max(p => p.Channel) + 1), Signal = "" };
        Pins.Add(row);
        return row;
    }
}
