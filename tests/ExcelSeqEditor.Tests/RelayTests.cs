using System.IO;
using ExcelSeqEditor.Core;
using Xunit;

namespace ExcelSeqEditor.Tests;

public class RelayTests
{
    internal static readonly RelayPin Red = new() { Station = "低压站", Module = "DO1", Channel = 12, Signal = "LED_R", Description = "红色指示灯" };
    internal static readonly RelayPin Green = Red with { Channel = 13, Signal = "LED_G", Description = "绿色指示灯" };
    internal static readonly RelayPin Other = Red with { Station = "工站 B", Module = "DO2", Signal = "B12", Description = "第二工站" };

    [Fact]
    public void CardOwnershipAndMergeAreGlobal()
    {
        var map = new RelayMap([Red, Green]);
        var different = Red with { Signal = "NEW" };
        Assert.Throws<InvalidDataException>(() => new RelayMap([Red, different]));
        Assert.Throws<InvalidDataException>(() => map.Merge(new RelayMap([Other with { Module = "do01", Channel = 99 }]), true));
        Assert.Throws<InvalidDataException>(() => map.Merge(new RelayMap([Other with { Module = "DO1" }]), true));
        var incoming = new RelayMap([different, Other]);
        Assert.Equal(Red, map.Merge(incoming, false).Find("DO1", 12));
        var merged = map.Merge(incoming, true);
        Assert.Equal(Green, merged.Find("DO1", 13));
        Assert.Equal(different, merged.Find("DO1", 12));
        Assert.Equal(Other, merged.Find("DO2", 12));
        Assert.Equal(Red, map.Find("DO1", 12));
    }

    [Fact]
    public void StoresMapSeparatelyFromRecipesAndBacksUp()
    {
        var folder = Directory.CreateTempSubdirectory("RelayMap-");
        try
        {
            var path = Path.Combine(folder.FullName, "RelayMap.json");
            var store = new RelayStore(path);
            Assert.Empty(store.Load().Pins);
            store.Save(new RelayMap([Green]));
            var second = new RelayStore(path);
            Assert.Equal(Green, second.Load().Find("DO1", 13));
            store.Save(new RelayMap([Red, Other]));
            Assert.Throws<IOException>(() => second.Save(new RelayMap([Green])));
            Assert.Single(Directory.GetFiles(Path.Combine(folder.FullName, "Backup")));
            var map = new RelayStore(path).Load();
            foreach (var recipe in new[] { "A", "B" })
            {
                string file = Path.Combine(folder.CreateSubdirectory(recipe).FullName, "TestSeq.xlsx");
                File.Copy(Path.Combine(AppContext.BaseDirectory, "Sample.xlsx"), file);
                var book = SequenceBook.Open(file);
                var steps = book.Plan.Projects[0].Steps.Take(2).ToArray();
                for (int i = 0; i < 2; i++)
                {
                    steps[i].Cells[1] = "DOWrite";
                    steps[i].Cells[7] = $"Module=DO{i + 1}|CH=[12]|Val=[0]";
                }
                Validation.Check(book.Plan, null, map);
                Assert.Contains("LED_R=0", steps[0].ParameterDisplay);
                Assert.Contains("B12=0", steps[1].ParameterDisplay);
                Assert.Equal("Module=DO2|CH=[12]|Val=[0]", steps[1].Input);
            }
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public void OrderedOutputsKeepTheirValuesAndUnsupportedTextStaysRaw()
    {
        var map = new RelayMap([Red, Green]);
        const string raw = "Module=DO1|CH=[13 12]|Val=[0 1]";
        var write = RelayWrite.Decode(raw)!;
        Assert.Equal(raw, write.Encode());
        Assert.Contains("LED_G=0，LED_R=1", write.Summary(map));
        Assert.Null(RelayWrite.Decode("Module=DO1|CH=[13 12]|Val=[1]"));
        Assert.Null(RelayWrite.Decode(raw + "|Custom=1"));
        var pin = new RelayPin { Station = "测试", Module = "DO3", Signal = "NC" };
        Assert.False(new RelayMap([pin]).Pins.Single().Available);
        var vm = new RelayManagerViewModel(map);
        vm.Pins[0].State = "停用";
        Assert.True(vm.Dirty);
        Assert.True(map.Find("DO1", 12)!.Available);
        Assert.False(vm.Snapshot().Find("DO1", 12)!.Available);
    }
}
