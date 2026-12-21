using ExcelSeqEditor.Core;
using Xunit;
using System.IO;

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
        var original = File.ReadAllBytes(FileName);
        var backup = book.Save(plan, FileName, false);
        Assert.Equal(original, File.ReadAllBytes(backup));
        var reopened = SequenceBook.Open(FileName);
        Assert.Single(reopened.Notes);
        foreach (var (a, b) in steps.Zip(reopened.Plan.Projects.SelectMany(p => p.Steps))) Assert.Equal(a.Cells, b.Cells);
    }
    [Fact]
    public void MoveAndCalculate()
    {
        var book = SequenceBook.Open(FileName);
        var p = book.Plan.Projects.Single(x => x.Sheet == "ODLVSigTest");
        var step = p.Steps[10];
        step.Cells[13] = "2.1";
        p.Steps.RemoveAt(10);
        p.Steps.Insert(18, step);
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
