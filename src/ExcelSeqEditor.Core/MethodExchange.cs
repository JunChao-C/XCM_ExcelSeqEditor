using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ExcelSeqEditor.Core;

public static class MethodExchange
{
    static readonly XNamespace X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    static readonly XNamespace Content = "http://schemas.openxmlformats.org/package/2006/content-types";

    public static MethodDefinition Infer(string name, string sample, MethodDefinition? existing = null)
    {
        if (name == "CANClose" && sample.StartsWith("Module=CAN", StringComparison.Ordinal)) sample = sample[7..];
        if (existing != null && existing.Decode(sample) is { } known && (existing.Format != "KeyValue" ||
            existing.Parameters.Where(p => p.Required && p.Visible(known)).All(p => known.ContainsKey(p.Key))))
        {
            var copy = MethodCatalog.Clone(existing);
            foreach (var p in copy.Parameters)
                if (known.TryGetValue(p.Key, out var v))
                {
                    if (p.Type == "Enum" && !p.Choices().Contains(v)) p.Options += "," + v;
                    p.Default = v;
                }
            return copy;
        }
        var result = new MethodDefinition { Name = name };
        if (sample == "") { result.Format = "None"; return result; }
        var pairs = Methods.Parse(sample);
        if (pairs == null)
        {
            if (sample.Contains('|') && sample.Contains('=')) throw new InvalidDataException(name + " 参数格式不完整或键名重复");
            result.Format = "Single";
            pairs = new() { { "Value", sample } };
        }
        foreach (var (key, value) in pairs)
        {
            var p = new ParameterDefinition { Key = key, Default = value };
            var items = Methods.ListItems(value);
            if (value.StartsWith('[') && value.EndsWith(']'))
                p.Type = key == "Data" || items.Any(i => Regex.IsMatch(i, "[A-Fa-f]")) ? "HexArray" :
                    items.Length > 0 && items.All(i => i is "0" or "1") && key != "CH" ? "BoolArray" : "IntArray";
            else if (value is "True" or "False") p.Type = "Bool";
            else if (key is "ID" or "TxID" or "RxID" && Regex.IsMatch(value, "^[0-9a-fA-F]+$")) p.Type = "Hex";
            else if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out _)) p.Type = "Int";
            else if (decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _)) p.Type = "Double";
            else if (value.Contains('\\') || value.Contains('/')) p.Type = "FilePath";
            result.Parameters.Add(p);
        }
        return result;
    }

    // The first worksheet supports both the user's three-column reference and full exports.
    public static List<MethodDefinition> ReadExcel(string file, IEnumerable<MethodDefinition> current)
    {
        using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read);
        XDocument Read(string key)
        {
            using var input = (zip.GetEntry(key) ?? throw new InvalidDataException("缺少 " + key)).Open();
            return XDocument.Load(input);
        }
        string Text(XElement node) => string.Concat(node.Descendants(X + "t").Select(t => t.Value));
        var strings = zip.GetEntry("xl/sharedStrings.xml") == null ? [] : Read("xl/sharedStrings.xml").Root!.Elements(X + "si").Select(Text).ToArray();
        var first = Read("xl/workbook.xml").Descendants(X + "sheet").First();
        var target = (string)Read("xl/_rels/workbook.xml.rels").Root!.Elements().First(
            e => (string?)e.Attribute("Id") == (string?)first.Attribute(R + "id")).Attribute("Target")!;
        var sheet = Read(new Uri(new Uri("https://local/xl/workbook.xml"), target).AbsolutePath.TrimStart('/'));
        string Value(XElement row, char key)
        {
            var c = row.Elements(X + "c").FirstOrDefault(c => (string?)c.Attribute("r") == key.ToString() + (string?)row.Attribute("r"));
            if (c == null) return "";
            string v = (string?)c.Element(X + "v") ?? "";
            return (string?)c.Attribute("t") switch { "s" => strings[int.Parse(v)], "inlineStr" => Text(c), _ => v };
        }
        var rows = sheet.Descendants(X + "row").ToArray();
        if (rows.Length == 0 || Value(rows[0], 'A').Trim() != "StepType" || Value(rows[0], 'B').Trim() is not ("InputParameter" or "InputParam"))
            throw new InvalidDataException("首张工作表的前两列需为 StepType、InputParameter 或 InputParam。");
        var result = new List<MethodDefinition>();
        foreach (var row in rows.Skip(1))
        {
            var name = Value(row, 'A').Trim();
            var sample = Value(row, 'B');
            if (name == "" && sample == "") continue;
            if (name == "") throw new InvalidDataException($"第 {row.Attribute("r")?.Value} 行缺少 StepType");
            var existing = current.FirstOrDefault(m => m.Name == name) ?? MethodCatalog.Default.ByName.GetValueOrDefault(name);
            var config = Value(rows[0], 'E') == "DefinitionJson" ? Value(row, 'E') : "";
            if (config != "")
            {
                existing = MethodCatalog.FromJson("[" + config + "]").ByName.Values.Single();
                existing.Name = name;
            }
            var method = existing != null && existing.Example() == sample ? MethodCatalog.Clone(existing) : Infer(name, sample, existing);
            if (Value(row, 'C') != "") method.Description = Value(row, 'C');
            if (Value(rows[0], 'D') == "Category" && Value(row, 'D') != "") method.Category = Value(row, 'D');
            result.Add(method);
        }
        return result;
    }

    public static void Export(MethodCatalog catalog, string file)
    {
        string tmp = file + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            if (Path.GetExtension(file).Equals(".json", StringComparison.OrdinalIgnoreCase))
                File.WriteAllText(tmp, catalog.Json());
            else if (Path.GetExtension(file).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                WriteExcel(catalog, tmp);
                var test = new MethodCatalog(ReadExcel(tmp, []));
                if (test.Json() != catalog.Json()) throw new InvalidDataException("导出配置回读不一致");
            }
            else throw new InvalidDataException("导出文件请使用 .json 或 .xlsx");
            File.Move(tmp, file, true);
        }
        finally { if (File.Exists(tmp)) File.Delete(tmp); }
    }

    static void WriteExcel(MethodCatalog catalog, string file)
    {
        using var zip = ZipFile.Open(file, ZipArchiveMode.Create);
        void Write(string key, XElement doc)
        {
            using var entry = zip.CreateEntry(key).Open();
            doc.Save(entry, SaveOptions.DisableFormatting);
        }
        XElement Relationship(string type, string target) => new(Rel + "Relationships", new XElement(Rel + "Relationship",
            new XAttribute("Id", "rId1"), new XAttribute("Type", R.NamespaceName + "/" + type), new XAttribute("Target", target)));
        XElement Part(string path, string type) => new(Content + "Override", new XAttribute("PartName", "/" + path),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml." + type + "+xml"));
        Write("[Content_Types].xml", new XElement(Content + "Types",
            new XElement(Content + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(Content + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
            Part("xl/workbook.xml", "sheet.main"), Part("xl/worksheets/sheet1.xml", "worksheet")));
        Write("_rels/.rels", Relationship("officeDocument", "xl/workbook.xml"));
        Write("xl/_rels/workbook.xml.rels", Relationship("worksheet", "worksheets/sheet1.xml"));
        Write("xl/workbook.xml", new XElement(X + "workbook", new XElement(X + "sheets", new XElement(X + "sheet",
            new XAttribute("name", "Methods"), new XAttribute("sheetId", 1), new XAttribute(R + "id", "rId1")))));
        var data = new XElement(X + "sheetData");
        int row = 0;
        void Add(params string[] fields)
        {
            if (fields.Any(x => x.Length > 32767)) throw new InvalidDataException("定义过长，请改用 JSON 导出");
            row++;
            data.Add(new XElement(X + "row", new XAttribute("r", row), fields.Select((v, i) => new XElement(X + "c",
                new XAttribute("r", $"{(char)('A' + i)}{row}"), new XAttribute("t", "inlineStr"),
                new XElement(X + "is", new XElement(X + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), v))))));
        }
        Add("StepType", "InputParameter", "说明", "Category", "DefinitionJson");
        foreach (var d in catalog.ByName.Values) Add(d.Name, d.Example(), d.Description, d.Category, JsonSerializer.Serialize(d));
        Write("xl/worksheets/sheet1.xml", new XElement(X + "worksheet",
            new XElement(X + "cols", new[] { 24, 85, 52, 20, 12 }.Select((width, i) => new XElement(X + "col",
                new XAttribute("min", i + 1), new XAttribute("max", i + 1), new XAttribute("width", width),
                new XAttribute("customWidth", 1), new XAttribute("hidden", i == 4 ? 1 : 0)))), data));
    }
}
