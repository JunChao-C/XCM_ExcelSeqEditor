using ExcelSeqEditor.Core;
using System.IO;
using Xunit;

namespace ExcelSeqEditor.Tests;

public class MethodTests : IDisposable
{
    readonly string folder = Directory.CreateTempSubdirectory("SeqMethods-").FullName;
    public void Dispose() => Directory.Delete(folder, true);

    internal static MethodDefinition Power() => new()
    {
        Name = "DCSourceSet",
        Category = "PowerSupply",
        Description = "设置直流电源",
        Parameters = [
            new(){Key="CH",Type="Int",Default="1",Min="0"},
            new(){Key="Voltage",Type="Double",Default="13.5",Unit="V",Min="0",Max="30"},
            new(){Key="Current",Type="Double",Default="10",Unit="A"},
            new(){Key="Output",Type="Bool",Default="True"}
        ]
    };

    [Fact]
    public void LocalConfigurationBacksUpPersistsAndDetectsConflicts()
    {
        var path = Path.Combine(folder, "Config", "Methods.json");
        var store = new MethodStore(path);
        var original = store.Load();
        var other = new MethodStore(path);
        other.Load();
        Assert.Equal(26, original.ByName.Count);
        var updated = new MethodCatalog(original.ByName.Values.Append(Power()));
        store.Save(updated);
        Assert.Throws<IOException>(() => other.Save(original));
        Assert.Equal(original.Json(), File.ReadAllText(Directory.GetFiles(Path.Combine(folder, "Config", "Backup")).Single()));
        var loaded = new MethodStore(path).Load();
        Assert.Equal(updated.Json(), loaded.Json());
        string example = loaded.ByName["DCSourceSet"].Example();
        Assert.Equal("CH=1|Voltage=13.5|Current=10|Output=True", example);
        var book = SequenceBook.Open(Path.Combine(AppContext.BaseDirectory, "Sample.xlsx"));
        var step = new Step();
        step.Cells[1] = step.Cells[2] = "DCSourceSet";
        step.Cells[7] = example;
        book.Plan.Projects[0].Steps.Add(step);
        var target = Path.Combine(folder, "NewSeq.xlsx");
        book.Save(book.Plan, target, false, loaded);
        Assert.Equal(example, SequenceBook.Open(target).Plan.Projects[0].Steps.Last().Input);
        step.Cells[7] = example.Replace("13.5", "45");
        Assert.Throws<InvalidDataException>(() => book.Save(book.Plan, target, false, loaded));
    }

    [Fact]
    public void NoInputSingleValueAndCustomSeparatorSurviveReload()
    {
        var pulse = new MethodDefinition { Name = "Pulse", Format = "None" };
        var dbc = new MethodDefinition
        {
            Name = "LoadSignalFile",
            Format = "Single",
            Parameters = [new() { Key = "Path", Type = "FilePath", Default = @"C:\Data\demo.dbc" }]
        };
        var toggle = new MethodDefinition
        {
            Name = "Toggle",
            Separator = ";",
            Parameters = [new(){Key="On",Type="Bool",Default="False"},
            new(){Key="Duration",Type="Int",When="On=True",Default="500",Min="1"}]
        };
        var lib = new MethodCatalog([pulse, dbc, toggle]);
        var path = Path.Combine(folder, "Config", "Methods.json");
        new MethodStore(path).Save(lib);
        var loaded = new MethodStore(path).Load();
        Assert.Empty(loaded.ByName["Pulse"].Example());
        Assert.Equal(@"C:\Data\demo.dbc", loaded.ByName[dbc.Name].Example());
        var def = loaded.ByName["Toggle"];
        Assert.Equal("On=False", def.Example());
        var values = def.Defaults();
        values["On"] = "True";
        Assert.Equal("On=True;Duration=500", def.Serialize(values));
        Assert.Null(def.Decode("On=False;Duration=100"));
        var oldStep = new Step();
        oldStep.Cells[1] = "MyLegacyStep";
        oldStep.Cells[7] = "x|y";
        var project = new Project { Main = ["1", "Test", "Sheet1", "1", ""], Steps = [oldStep] };
        var issue = Assert.Single(Validation.Check(new Plan { Projects = [project] }, loaded));
        Assert.False(issue.Error);
        Assert.Equal("x|y", oldStep.Input);
    }

    [Fact]
    public void ReferenceAndExchangeFormats()
    {
        var reference = Path.Combine(AppContext.BaseDirectory, "Method.xlsx");
        if (!File.Exists(reference))
        {
            // A standalone checkout has no private reference workbook.
            reference = Path.Combine(folder, "reference.xlsx");
            MethodExchange.Export(MethodCatalog.Default, reference);
        }
        var examples = MethodExchange.ReadExcel(reference, []);
        var lib = new MethodCatalog(examples);
        Assert.Equal(26, lib.ByName.Count);
        Assert.Equal("None", lib.ByName["NumTest"].Format);
        Assert.Equal("CAN1", lib.ByName["CANClose"].Example());
        Assert.StartsWith("Addr=00", lib.ByName["AOWrite"].Example());
        Assert.Equal("IoMode=CAN FD", lib.ByName["CANOpen"].Parameters.Last().When);
        var full = new MethodCatalog(MethodCatalog.Default.ByName.Values.Append(Power()));
        var excel = Path.Combine(folder, "methods.xlsx");
        var json = Path.Combine(folder, "methods.json");
        MethodExchange.Export(full, excel);
        MethodExchange.Export(full, json);
        Assert.Equal(full.Json(), MethodCatalog.FromJson(File.ReadAllText(json)).Json());
        Assert.Equal(full.Json(), new MethodCatalog(MethodExchange.ReadExcel(excel, [])).Json());
    }

    [Fact]
    public void ValidationAndConditionalFields()
    {
        var def = MethodExchange.Infer("MyPower", "CH=1|Volt=12.5|Power=True|ID=0F|Data=[01 02]|Val=[0 1]|List=[2 3]");
        Assert.Equal(new[] { "Int", "Double", "Bool", "Hex", "HexArray", "BoolArray", "IntArray" }, def.Parameters.Select(p => p.Type));
        def.Separator = ";";
        def.Parameters[1].Required = false;
        def.Parameters[1].Default = "";
        Assert.StartsWith("CH=1;Power=True;", def.Example());
        var can = MethodCatalog.Default.ByName["CANOpen"];
        Assert.DoesNotContain("FDBaudRate", can.Example());
        var d = can.Defaults();
        d["IoMode"] = "CAN FD";
        Assert.EndsWith("|FDBaudRate=2000000", can.Serialize(d));
        var broken = Power();
        broken.Parameters[2].When = "Missing=True";
        Assert.Throws<InvalidDataException>(() => broken.Validate());
        Assert.Throws<InvalidDataException>(() => new MethodCatalog([Power(), Power()]));
        Assert.Throws<InvalidDataException>(() => MethodCatalog.FromJson("[]"));
    }
}
