using System.IO.Compression;
using System.Xml.Linq;
using System.Globalization;

namespace ExcelSeqEditor.Core;

// Keep an immutable package for each editing session. Only replace the edited sheet data.
public sealed class SequenceBook
{
    static readonly XNamespace X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace Xml = XNamespace.Xml;
    const string Book = "xl/workbook.xml", Relations = "xl/_rels/workbook.xml.rels", Types = "[Content_Types].xml";
    static readonly string[] MainHeader = "Index TestItem Worksheet Enable Comment".Split();
    static readonly string[] StepHeader = "Index StepType StepName Enable StopOnFail UIDisplay ResultRecord InputParameter MeasVal LimitItem CompType LimitLow LimitHigh SpecType Unit Comment".Split();
    readonly byte[] bytes;
    readonly Dictionary<string, string> entries = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, XDocument> originals = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, List<XElement>> tails = new(StringComparer.OrdinalIgnoreCase);
    readonly string[] strings;
    public Plan Plan { get; } = new();
    public string PathName { get; }
    public List<string> Notes { get; } = [];
    public static SequenceBook Open(string file) => new(Path.GetFullPath(file));
    public bool HasSheet(string name) => entries.ContainsKey(name);

    // Only sheets originally referenced from Main belong to the editable sequence.
    public HashSet<string> RemovedSheets(Plan plan)
    {
        var removed = originals.Keys.ToHashSet(StringComparer.OrdinalIgnoreCase);
        removed.Remove("Main");
        removed.ExceptWith(plan.Projects.Select(p => p.Sheet));
        return removed;
    }

    static XDocument Read(ZipArchive zip, string key)
    {
        using var stream = (zip.GetEntry(key) ?? throw new InvalidDataException("缺少 " + key)).Open();
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }
    static string Text(XElement? node) => node == null ? "" : string.Concat(node.Descendants(X + "t").Select(t => t.Value));
    static int Line(XElement row) => (int)row.Attribute("r")!;
    static XElement Data(XDocument sheet) => sheet.Root!.Element(X + "sheetData")!;
    static string Address(int i, int n) => $"{(char)('A' + i)}{n}";
    static XElement? Cell(XElement row, int i) => row.Elements(X + "c").FirstOrDefault(c => (string?)c.Attribute("r") == Address(i, Line(row)));

    string Value(XElement? c)
    {
        if (c == null) return "";
        var value = (string?)c.Element(X + "v") ?? "";
        return (string?)c.Attribute("t") switch
        {
            "s" => strings[int.Parse(value)],
            "inlineStr" => Text(c.Element(X + "is")),
            "e" => throw new InvalidDataException($"{c.Attribute("r")} 公式错误 {value}"),
            _ => value
        };
    }
    string[] Fields(XElement row, int count) => Enumerable.Range(0, count).Select(i => Value(Cell(row, i))).ToArray();

    SequenceBook(string path)
    {
        PathName = path;
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        {
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            bytes = copy.ToArray();
        }
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        var rel = Read(zip, Relations).Root!.Elements().ToDictionary(x => (string)x.Attribute("Id")!, x => (string)x.Attribute("Target")!);
        foreach (var s in Read(zip, Book).Descendants(X + "sheet"))
        {
            var target = rel[(string)s.Attribute(R + "id")!];
            entries.Add((string)s.Attribute("name")!, new Uri(new Uri("https://local/xl/workbook.xml"), target).AbsolutePath.TrimStart('/'));
        }
        strings = zip.GetEntry("xl/sharedStrings.xml") == null ? [] : Read(zip, "xl/sharedStrings.xml").Root!.Elements(X + "si").Select(Text).ToArray();
        IEnumerable<XElement> Rows(string name, string[] header)
        {
            if (!entries.TryGetValue(name, out var key)) throw new InvalidDataException("缺少工作表 " + name);
            var doc = originals[name] = Read(zip, key);
            tails[name] = [];
            var rows = Data(doc).Elements(X + "row").ToList();
            if (rows.Count == 0 || Line(rows[0]) != 1 || !Fields(rows[0], header.Length).SequenceEqual(header))
                throw new InvalidDataException(name + " 表头不匹配，应为 " + string.Join(", ", header));
            return rows.Skip(1);
        }
        foreach (var row in Rows("Main", MainHeader))
        {
            var main = Fields(row, 5);
            if (main.All(string.IsNullOrEmpty)) continue;
            var name = main[2];
            if (originals.ContainsKey(name)) throw new InvalidDataException($"Main 第 {Line(row)} 行重复引用 {name}");
            var p = new Project { Main = main, SourceRow = Line(row), Template = name };
            Plan.Projects.Add(p);
            Dictionary<string, (string Expr, int Row, int Col)> shared = new();
            foreach (var r in Rows(name, StepHeader))
            {
                var n = Line(r);
                var fields = Fields(r, 16);
                var cache = fields.ToArray();
                foreach (var element in r.Elements(X + "c"))
                {
                    var f = element.Element(X + "f");
                    if (f == null) continue;
                    var col = ((string)element.Attribute("r")!)[0] - 'A';
                    if (col is not (11 or 12 or 13)) throw new InvalidDataException($"{name} 第 {n} 行含暂不支持的公式列");
                    var formula = f.Value;
                    if ((string?)f.Attribute("t") == "shared")
                    {
                        var id = (string)f.Attribute("si")!;
                        if (formula != "") shared[id] = (formula, n, col);
                        else if (shared.TryGetValue(id, out var origin) && origin.Col == col)
                            formula = LimitsMath.Shift(origin.Expr, n - origin.Row);
                        else throw new InvalidDataException($"{name} 第 {n} 行无法展开共享公式");
                    }
                    fields[col] = "=" + formula;
                }
                if (fields.All(string.IsNullOrEmpty)) continue;
                if (fields[2] != "" && fields.Count(x => x != "") == 1)
                {
                    tails[name].Add(r);
                    Notes.Add($"{name} 第 {n} 行只有名称，按原文保留在表尾");
                    continue;
                }
                p.Steps.Add(new Step { Cells = fields, Original = [.. fields], SourceRow = n, Row = n, Cache = cache });
            }
        }
        if (Plan.Projects.Count == 0) throw new InvalidDataException("Main 没有测试项目");
        Plan.Refresh();
    }

    static void Write(ZipArchive zip, string key, XDocument doc)
    {
        zip.GetEntry(key)?.Delete();
        using var stream = zip.CreateEntry(key, CompressionLevel.Fastest).Open();
        doc.Save(stream, SaveOptions.DisableFormatting);
    }
    static XElement MakeRow(XElement? source, int n)
    {
        var row = source == null ? new XElement(X + "row") : new XElement(source);
        row.SetAttributeValue("r", n);
        foreach (var cell in row.Elements(X + "c"))
            cell.SetAttributeValue("r", new string(((string)cell.Attribute("r")!).TakeWhile(char.IsLetter).ToArray()) + n);
        return row;
    }
    void Set(XElement row, int col, string value, bool numeric, string? calculated = null)
    {
        var c = Cell(row, col);
        if (calculated == null && c?.Element(X + "f") == null && Value(c) == value) return;
        if (c == null)
        {
            c = new XElement(X + "c", new XAttribute("r", Address(col, Line(row))));
            var next = row.Elements(X + "c").FirstOrDefault(e => ((string)e.Attribute("r")!)[0] > 'A' + col);
            if (next == null) row.Add(c); else next.AddBeforeSelf(c);
        }
        c.RemoveNodes();
        c.Attribute("t")?.Remove();
        if (value == "") return;
        if (calculated != null) c.Add(new XElement(X + "f", value[1..]), new XElement(X + "v", calculated));
        else if (numeric && decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out _))
            c.Add(new XElement(X + "v", value.Trim()));
        else
        {
            c.SetAttributeValue("t", "inlineStr");
            c.Add(new XElement(X + "is", new XElement(X + "t", new XAttribute(Xml + "space", "preserve"), value)));
        }
    }

    XDocument Render(string source, Project? project, Plan plan, bool renumber)
    {
        var doc = new XDocument(originals[source]);
        var data = Data(doc);
        var old = data.Elements(X + "row").ToDictionary(Line);
        data.RemoveNodes();
        data.Add(old[1]);
        var n = 2;
        if (project == null)
        {
            foreach (var item in plan.Projects)
            {
                var row = MakeRow(old.GetValueOrDefault(item.SourceRow), n++);
                for (int i = 0; i < 5; i++) Set(row, i, item.Main[i], i is 0 or 3);
                data.Add(row);
            }
        }
        else
        {
            foreach (var s in project.Steps)
            {
                var row = MakeRow(old.GetValueOrDefault(s.SourceRow), n++);
                for (int i = 0; i < 16; i++)
                {
                    string value = i switch { 0 when renumber => (s.Position - 1).ToString(), 7 => Methods.Output(s), _ => s.Cells[i] };
                    bool measure = i is 11 or 12 or 13;
                    Set(row, i, value, measure || i is 0 or 3 or 4 or 5 or 6 || i == 7 && s.Method == "Wait",
                        measure && value.StartsWith('=') ? s.Cache[i] : null);
                }
                data.Add(row);
            }
            foreach (var tail in tails[source]) data.Add(MakeRow(tail, n++));
        }
        doc.Root!.Element(X + "dimension")?.SetAttributeValue("ref", $"A1:{(project == null ? "E" : "P")}{n - 1}");
        return doc;
    }

    void RemoveSheets(ZipArchive zip, XElement sheets, XDocument rel, XDocument types, HashSet<string> removed)
    {
        if (removed.Count == 0) return;
        var workbook = sheets.Parent!;
        var before = sheets.Elements(X + "sheet").ToList();
        var retained = before.Where(s => !removed.Contains((string)s.Attribute("name")!)).ToList();
        int visible = retained.FindIndex(s => s.Attribute("state") == null || (string?)s.Attribute("state") == "visible");
        if (visible < 0) throw new InvalidDataException("工作簿需要至少一张可见工作表。");
        int MapIndex(int old) => old >= 0 && old < before.Count ? retained.IndexOf(before[old]) : -1;
        foreach (var view in workbook.Descendants(X + "workbookView"))
            foreach (var key in new[] { "activeTab", "firstSheet" })
                if (view.Attribute(key) is XAttribute attr)
                {
                    int index = MapIndex((int)attr);
                    attr.SetValue(index < 0 ? visible : index);
                }
        foreach (var name in workbook.Descendants(X + "definedName").ToList())
        {
            if (name.Attribute("localSheetId") is not XAttribute id) continue;
            int index = MapIndex((int)id);
            if (index < 0) name.Remove();
            else id.SetValue(index);
        }
        if (workbook.Element(X + "definedNames") is { HasElements: false } empty) empty.Remove();
        foreach (var sheet in before.Where(s => removed.Contains((string)s.Attribute("name")!)))
        {
            var key = entries[(string)sheet.Attribute("name")!];
            var id = (string)sheet.Attribute(R + "id")!;
            rel.Root!.Elements().Single(e => (string?)e.Attribute("Id") == id).Remove();
            types.Root!.Elements().Where(e => (string?)e.Attribute("PartName") == "/" + key).Remove();
            zip.GetEntry(key)?.Delete();
            int split = key.LastIndexOf('/') + 1;
            zip.GetEntry(key[..split] + "_rels/" + key[split..] + ".rels")?.Delete();
            sheet.Remove();
        }
    }

    static void UpdateSheetTitles(ZipArchive zip, XElement sheets, string[] originalNames)
    {
        const string key = "docProps/app.xml";
        var names = sheets.Elements(X + "sheet").Select(s => (string)s.Attribute("name")!).ToArray();
        if (originalNames.SequenceEqual(names) || zip.GetEntry(key) == null) return;
        var app = Read(zip, key);
        var ns = app.Root!.Name.Namespace;
        XNamespace vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
        var titles = app.Root.Element(ns + "TitlesOfParts")?.Element(vt + "vector");
        var count = app.Root.Element(ns + "HeadingPairs")?.Descendants(vt + "i4").FirstOrDefault();
        // Leave nonstandard title groups untouched (e.g. chart collections).
        if (titles == null || count == null || (int)count != originalNames.Length ||
            !titles.Elements().Take(originalNames.Length).Select(e => e.Value).SequenceEqual(originalNames)) return;
        titles.Elements().Take(originalNames.Length).ToList().ForEach(e => e.Remove());
        titles.AddFirst(names.Select(n => new XElement(vt + "lpstr", n)));
        titles.SetAttributeValue("size", titles.Elements().Count());
        count.SetValue(names.Length);
        Write(zip, key, app);
    }

    void Export(string temp, Plan plan, bool renumber)
    {
        File.WriteAllBytes(temp, bytes);
        using var zip = ZipFile.Open(temp, ZipArchiveMode.Update);
        var workbook = Read(zip, Book);
        var rel = Read(zip, Relations);
        var types = Read(zip, Types);
        var sheets = workbook.Root!.Element(X + "sheets")!;
        // The old calculation chain points at pre-edit row numbers.
        zip.GetEntry("xl/calcChain.xml")?.Delete();
        rel.Root!.Elements().Where(e => ((string?)e.Attribute("Type"))?.EndsWith("/calcChain") == true).Remove();
        types.Root!.Elements().Where(e => (string?)e.Attribute("PartName") == "/xl/calcChain.xml").Remove();
        Write(zip, entries["Main"], Render("Main", null, plan, renumber));
        int next = sheets.Elements().Max(e => (int)e.Attribute("sheetId")!);
        var originalNames = sheets.Elements(X + "sheet").Select(s => (string)s.Attribute("name")!).ToArray();
        RemoveSheets(zip, sheets, rel, types, RemovedSheets(plan));
        foreach (var p in plan.Projects)
        {
            var doc = Render(p.Template, p, plan, renumber);
            if (p.Template == p.Sheet)
            {
                Write(zip, entries[p.Sheet], doc);
                continue;
            }
            if (entries.ContainsKey(p.Sheet)) throw new InvalidDataException("工作表已存在 " + p.Sheet);
            string key;
            do key = $"xl/worksheets/sheet{++next}.xml"; while (zip.GetEntry(key) != null);
            string id = "rId" + Guid.NewGuid().ToString("N");
            sheets.Add(new XElement(X + "sheet", new XAttribute("name", p.Sheet), new XAttribute("sheetId", next), new XAttribute(R + "id", id)));
            rel.Root.Add(new XElement(rel.Root.Name.Namespace + "Relationship", new XAttribute("Id", id),
                new XAttribute("Target", key[3..]), new XAttribute("Type", R.NamespaceName + "/worksheet")));
            types.Root.Add(new XElement(types.Root.Name.Namespace + "Override", new XAttribute("PartName", "/" + key),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
            doc.Root!.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            doc.Descendants(X + "sheetView").Attributes("tabSelected").Remove();
            Write(zip, key, doc);
        }
        UpdateSheetTitles(zip, sheets, originalNames);
        Write(zip, Book, workbook);
        Write(zip, Relations, rel);
        Write(zip, Types, types);
    }

    static void Verify(Plan expected, Plan actual, bool renumber)
    {
        if (expected.Projects.Count != actual.Projects.Count) throw new InvalidDataException("项目数量变化");
        foreach (var (p, q) in expected.Projects.Zip(actual.Projects))
        {
            if (!p.Main.SequenceEqual(q.Main) || p.Steps.Count != q.Steps.Count)
                throw new InvalidDataException(p.Sheet + " 项目信息或步骤数不匹配");
            foreach (var (s, t) in p.Steps.Zip(q.Steps))
                for (int i = 0; i < 16; i++)
                {
                    var wanted = i switch { 0 when renumber => (s.Position - 1).ToString(), 7 => Methods.Output(s), _ => s.Cells[i] };
                    if (t.Cells[i] != wanted || i is 11 or 12 or 13 && wanted.StartsWith('=') && s.Cache[i] != t.Cache[i])
                        throw new InvalidDataException($"{p.Sheet}!{Address(i, t.Row)} 回读或公式缓存核对失败");
                }
        }
    }
    public void Save(Plan plan, string file, bool renumber = true, MethodCatalog? catalog = null)
    {
        if (plan.Projects.Count == 0) throw new InvalidDataException("至少保留一张测试工作表。");
        var first = Validation.Check(plan, catalog).FirstOrDefault(i => i.Error);
        if (first != null) throw new InvalidDataException(first.Description);
        string target = Path.GetFullPath(file);
        string folder = Path.GetDirectoryName(target)!;
        string temp = Path.Combine(folder, $".seq_{Guid.NewGuid():N}.xlsx");
        try
        {
            Export(temp, plan, renumber);
            var reopened = Open(temp);
            Verify(plan, reopened.Plan, renumber);
            var expected = entries.Keys.Except(RemovedSheets(plan), StringComparer.OrdinalIgnoreCase)
                .Concat(plan.Projects.Select(p => p.Sheet)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (!expected.SetEquals(reopened.entries.Keys)) throw new InvalidDataException("回读工作表清单不匹配。");
            bool same = target.Equals(PathName, StringComparison.OrdinalIgnoreCase);
            if (same && (!File.Exists(target) || !File.ReadAllBytes(target).SequenceEqual(bytes)))
                throw new IOException("原文件在编辑期间已变化，请另存为新文件。");
            if (File.Exists(target))
                File.Replace(temp, target, null);
            else File.Move(temp, target);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}
