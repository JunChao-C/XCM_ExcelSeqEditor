using ExcelSeqEditor.Core;
using Xunit;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;

namespace ExcelSeqEditor.Tests;

public class SequenceTests : IDisposable
{
    readonly string dir = Directory.CreateTempSubdirectory("SeqTest-").FullName;
    string FileName => Path.Combine(dir, "test.xlsx");
    public SequenceTests() => File.Copy(Path.Combine(AppContext.BaseDirectory, "Sample.xlsx"), FileName);
    public void Dispose() => Directory.Delete(dir, true);

    [Fact]
    public void AllComparisonsRoundTripWithoutUnits()
    {
        var book = SequenceBook.Open(FileName);
        string[] codes = "EQ EQT NE GT LT GE LE GTLT GELE GELT GTLE LTGT LEGE LEGT LTGE".Split();
        Assert.Equal(codes, Validation.Comparisons.Keys);
        var sheet = book.Plan.Projects.Single(p=>p.Sheet=="LEDDriverTest");
        var template = sheet.Steps.First(s=>s.Method=="NumTest");
        foreach(var code in codes)
        {
            var step = template.Clone(true);
            step.Cells[10] = code;
            step.Cells[14] = "";
            sheet.Steps.Add(step);
        }
        var issues = Validation.Check(book.Plan);
        Assert.DoesNotContain(issues,i=>i.Error || i.Message.Contains("单位"));
        book.Save(book.Plan,FileName);
        var saved = SequenceBook.Open(FileName).Plan.Projects.Single(p=>p.Sheet==sheet.Sheet).Steps.TakeLast(15).ToList();
        Assert.Equal(codes,saved.Select(x=>x.Cells[10]));
        Assert.All(saved,s=>Assert.Empty(s.Cells[14]));
        sheet.Steps.Last().Cells[10]="INVALID";
        Assert.Contains(Validation.Check(book.Plan),i=>i.Error && i.Message.Contains("CompType"));
    }

    [Fact]
    public void OriginalRoundTrip()
    {
        var book = SequenceBook.Open(FileName);
        var plan = book.Plan;
        Assert.Equal(20, plan.Projects.Count);
        var steps = plan.Projects.SelectMany(p => p.Steps).ToList();
        Assert.Equal(581, steps.Count);
        Assert.Equal(42, steps.Count(s => !s.Enabled && s.Method == ""));
        Assert.Equal(222, steps.Sum(s => s.Cells.Count(x => x.StartsWith('='))));
        var issues = Validation.Check(plan);
        Assert.True(!issues.Any(i => i.Error), string.Join("\n", issues.Where(i => i.Error).Select(i => i.Description)));
        Assert.Equal(2, issues.Count(i => i.Message.StartsWith("原表")));
        book.Save(plan, FileName, false);
        Assert.False(Directory.Exists(Path.Combine(dir, "Backup")));
        var reopened = SequenceBook.Open(FileName);
        Assert.Single(reopened.Notes);
        foreach (var (a, b) in steps.Zip(reopened.Plan.Projects.SelectMany(p => p.Steps))) Assert.Equal(a.Cells, b.Cells);
    }
    [Fact]
    public void DeleteMultipleSheetsAndKeepCopyOfDeletedTemplate()
    {
        var book = SequenceBook.Open(FileName);
        var plan = book.Plan;
        var copy = plan.Projects[0].Clone(true);
        copy.Main[1] = copy.Main[2] = "保留副本";
        plan.Projects.Add(copy);
        string[] removed = [plan.Projects[0].Sheet, plan.Projects[2].Sheet];
        plan.Projects.RemoveAll(p => removed.Contains(p.Sheet));
        Assert.True(book.RemovedSheets(plan).SetEquals(removed));
        var target = Path.Combine(dir, "other.xlsx");
        File.Copy(FileName, target);
        book.Save(plan, target);
        Assert.False(Directory.Exists(Path.Combine(dir, "Backup")));
        Assert.Equal(20, SequenceBook.Open(FileName).Plan.Projects.Count);
        var reopened = SequenceBook.Open(target);
        Assert.Equal(plan.Projects.Select(p => p.Sheet), reopened.Plan.Projects.Select(p => p.Sheet));
        Assert.True(reopened.HasSheet("Main"));
        Assert.All(removed, name => Assert.False(reopened.HasSheet(name)));
        Assert.Equal(copy.Steps.Count, reopened.Plan.Projects.Last().Steps.Count);
        using var zip = ZipFile.OpenRead(target);
        XDocument Read(string name)
        {
            using var stream = zip.GetEntry(name)!.Open();
            return XDocument.Load(stream);
        }
        var sheets = Read("xl/workbook.xml").Descendants().Where(e => e.Name.LocalName == "sheet").ToArray();
        Assert.Equal(20, sheets.Length);
        var rels = Read("xl/_rels/workbook.xml.rels").Root!.Elements()
            .Where(e => ((string)e.Attribute("Type")!).EndsWith("/worksheet")).ToList();
        Assert.Equal(sheets.Length, rels.Count);
        Assert.Equal(sheets.Length, zip.Entries.Count(e => e.FullName.StartsWith("xl/worksheets/sheet") && e.FullName.EndsWith(".xml")));
        Assert.Equal(sheets.Length, Read("[Content_Types].xml").Root!.Elements()
            .Count(e => ((string?)e.Attribute("PartName"))?.StartsWith("/xl/worksheets/sheet") == true));
        var props = Read("docProps/app.xml").Descendants().Single(e => e.Name.LocalName == "TitlesOfParts");
        Assert.Equal(sheets.Select(s => (string)s.Attribute("name")!), props.Descendants().Where(e => e.Name.LocalName == "lpstr").Select(e => e.Value));
    }

    [Fact]
    public void ProtectLastSheetAndRejectExternalChangesWithoutBackups()
    {
        var book = SequenceBook.Open(FileName);
        var original = File.ReadAllBytes(FileName);
        Assert.Throws<InvalidDataException>(() => book.Save(new Plan(), FileName));
        Assert.Equal(original, File.ReadAllBytes(FileName));
        book.Plan.Projects.RemoveRange(1, 19);
        book.Save(book.Plan, FileName);
        Assert.Single(SequenceBook.Open(FileName).Plan.Projects);
        var saved = File.ReadAllBytes(FileName);
        Assert.Throws<IOException>(() => book.Save(book.Plan, FileName));
        Assert.Equal(saved, File.ReadAllBytes(FileName));
        Assert.Single(Directory.GetFileSystemEntries(dir));
    }

    [Fact]
    public void MoveAndCalculate()
    {
        var book = SequenceBook.Open(FileName);
        var p = book.Plan.Projects.Single(x => x.Sheet == "ODLVSigTest");
        var step = p.Steps[10];
        step.Cells[13] = "2.1";
        var model = new StepListViewModel(_ => { }, _ => false, (_, index) =>
        {
            Assert.Equal(18, index);
            book.Plan.Refresh();
        }, _ => { });
        model.Select(p, 10);
        Assert.True(model.MoveTo(step, 19));
        Assert.Same(step, p.Steps[18]);
        Assert.Equal("=N20-0.5", step.Cells[11]);
        book.Save(book.Plan, FileName);
        var actual = SequenceBook.Open(FileName).Plan.Projects.Single(x => x.Sheet == p.Sheet).Steps[18];
        Assert.Equal("=N20-0.5", actual.Cells[11]);
        Assert.Equal("1.6", actual.Cache[11]);
        Assert.Equal("2.6", actual.Cache[12]);
        Assert.Equal("18", actual.Cells[0]);
    }
    [Fact]
    public void InvalidCannotOverwrite()
    {
        var book = SequenceBook.Open(FileName);
        var original = File.ReadAllBytes(FileName);
        var first = book.Plan.Projects[0].Steps[1];
        first.Cells[3] = "1";
        Assert.Throws<InvalidDataException>(() => book.Save(book.Plan, FileName));
        first.Cells[3] = "0";
        first.Cells[11] = "=1/0";
        Assert.Throws<InvalidDataException>(() => book.Save(book.Plan, FileName));
        Assert.Equal(original, File.ReadAllBytes(FileName));
    }
    [Fact]
    public void CloneAndUnknown()
    {
        var book = SequenceBook.Open(FileName);
        var p = book.Plan.Projects[0].Clone(true);
        p.Main[1] = p.Main[2] = "复制项目";
        p.Steps[0].Cells[1] = "Custom";
        p.Steps[0].Cells[7] = "raw|#汉字";
        p.Steps[1].Cells[1] = "CANClose";
        p.Steps[1].Cells[7] = "Module=CAN3";
        book.Plan.Projects.Add(p);
        book.Save(book.Plan, FileName);
        var other = SequenceBook.Open(FileName).Plan.Projects.Last();
        Assert.Equal("raw|#汉字", other.Steps[0].Input);
        Assert.Equal("CAN3", other.Steps[1].Input);
    }
    [Theory]
    [InlineData("DOWrite", "Module=DO1|CH=[0 1]|Val=[1]")]
    [InlineData("Wait", "-5")]
    [InlineData("CANOpen", "Module=CAN1|IoMode=CAN FD|BaudRate=500000")]
    [InlineData("CANWriteFrame", "Module=CAN1|MsgType=CAN|ID=A0|Data=[GG]")]
    public void InvalidInput(string method, string input)
    {
        var s = new Step(); s.Cells[1] = method; s.Cells[7] = input;
        Assert.NotNull(Methods.Problem(s));
    }
}
