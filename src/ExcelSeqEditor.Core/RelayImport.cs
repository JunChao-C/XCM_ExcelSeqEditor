using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ExcelSeqEditor.Core;

public sealed class RelayGroup(string sheet, string local)
{
    public string Sheet { get; } = sheet;
    public string Local { get; } = local;
    public string Module { get; set; } = local;
    public bool Include { get; set; } = true;
    public List<RelayPin> Pins { get; } = [];
    public int Count => Pins.Count;
}

public static class RelayImport
{
    public static RelayMap Build(IEnumerable<RelayGroup> groups, string station)
    {
        var map = new RelayMap(groups.Where(g => g.Include).SelectMany(g =>
            g.Pins.Select(p => p with { Station = station, Module = g.Module })));
        if (map.Pins.Count == 0) throw new InvalidDataException("请至少选择一个 DO 模块。");
        return map;
    }

    public static List<RelayGroup> Read(string path)
    {
        using var input = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var zip = new ZipArchive(input, ZipArchiveMode.Read);
        XNamespace x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XDocument Read(string key)
        {
            using var stream = (zip.GetEntry(key) ?? throw new InvalidDataException("缺少 " + key)).Open();
            return XDocument.Load(stream);
        }
        string Text(XElement cell) => string.Concat(cell.Descendants(x + "t").Select(t => t.Value));
        string[] strings = zip.GetEntry("xl/sharedStrings.xml") == null ? [] :
            Read("xl/sharedStrings.xml").Descendants(x + "si").Select(Text).ToArray();
        var rel = Read("xl/_rels/workbook.xml.rels").Root!.Elements().ToDictionary(
            a => (string)a.Attribute("Id")!, a => (string)a.Attribute("Target")!);
        string Value(XElement cell)
        {
            string value = (string?)cell.Element(x + "v") ?? "";
            return ((string?)cell.Attribute("t") switch
            {
                "s" => strings[int.Parse(value)],
                "inlineStr" => Text(cell),
                _ => value
            }).Trim();
        }
        var groups = new List<RelayGroup>();
        foreach (var sheet in Read("xl/workbook.xml").Descendants(x + "sheet"))
        {
            string name = (string)sheet.Attribute("name")!;
            var target = rel[(string)sheet.Attribute(r + "id")!];
            var uri = new Uri(new Uri("https://workbook/xl/workbook.xml"), target);
            string? signal = null, module = null, channel = null, desc = null, comment = null;
            foreach (var row in Read(uri.AbsolutePath.TrimStart('/')).Descendants(x + "row"))
            {
                var cells = row.Elements(x + "c").ToDictionary(
                    c => new string(((string)c.Attribute("r")!).TakeWhile(char.IsLetter).ToArray()), Value);
                string Field(string? col) => col == null ? "" : cells.GetValueOrDefault(col, "");
                if (signal == null)
                {
                    string? Column(params string[] names) => cells.FirstOrDefault(c => names.Contains(c.Value, StringComparer.OrdinalIgnoreCase)).Key;
                    var a = Column("SigName", "SignalName", "信号名称");
                    var b = Column("DO_Module", "Module", "模块编号", "模块");
                    var c = Column("DO_Num", "CH", "Channel", "通道编号", "通道");
                    if (a == null || b == null || c == null) continue;
                    (signal, module, channel) = (a, b, c);
                    desc = Column("SigDescription", "Description", "信号说明");
                    comment = Column("Comment", "备注");
                    continue;
                }
                if (Field(module) == "" && Field(channel) == "") continue;
                string where = $"{name} 第 {row.Attribute("r")?.Value} 行";
                var match = Regex.Match(Field(channel), @"^(?:DO|CH)?([0-9]+)$", RegexOptions.IgnoreCase);
                if (!match.Success || !int.TryParse(match.Groups[1].Value, out int number) ||
                    Field(signal) == "" || Field(module) == "")
                    throw new InvalidDataException(where + "：请核对信号、模块和通道编号。");
                var local = RelayPin.Card(Field(module));
                var group = groups.FirstOrDefault(g => g.Sheet == name && g.Local == local);
                if (group == null)
                {
                    group = new RelayGroup(name, local);
                    // Some relay sheets label the actual card once, beside the first row of a local module.
                    if (module != "G" && channel != "G" && signal != "G" && desc != "G" && comment != "G"
                        && Regex.IsMatch(Field("G"), @"^DO\d+$", RegexOptions.IgnoreCase))
                        group.Module = RelayPin.Card(Field("G"));
                    groups.Add(group);
                }
                var note = cells.Values.FirstOrDefault(s => s.Contains("不用了") || s == "停用" || s == "已停用");
                string label = Field(signal);
                group.Pins.Add(new RelayPin { Channel = number, Signal = label, Description = Field(desc),
                    Comment = Field(comment) != "" ? Field(comment) : note ?? "",
                    State = label.Equals("NC", StringComparison.OrdinalIgnoreCase) ? "NC" : note == null ? "正常" : "停用" });
            }
        }
        if (groups.Count == 0) throw new InvalidDataException("没有找到继电器表头。请提供 SigName、DO_Module、DO_Num 三列。");
        return groups;
    }
}
