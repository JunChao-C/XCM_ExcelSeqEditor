using ExcelSeqEditor.Core;
using Xunit;

namespace ExcelSeqEditor.Tests;

public class RelayReviewTests
{
    static Step Command(string input, bool enabled = true)
    {
        var step = new Step();
        step.Cells[1] = input.StartsWith("Module=") ? "DOWrite" : "DOOFF";
        step.Cells[3] = enabled ? "1" : "0";
        step.Cells[7] = input;
        return step;
    }
    readonly RelayMap map = new([RelayTests.Red, RelayTests.Green, RelayTests.Other]);

    [Fact]
    public void CarryAcrossSheetsAndClearOnlyTheAddressedCard()
    {
        var a = new Project { Steps = [
            Command("Module=DO1|CH=[12 13]|Val=[1 1]"),
            Command("Module=DO2|CH=[12]|Val=[1]"),
            Command("Module=DO1|CH=[13]|Val=[0]"),
            Command("All", false)
        ] };
        var b = new Project { Steps = [Command("DO1"), Command("Module=DO2|CH=[14]|Val=[1]")] };
        var report = RelayReview.Analyze([a, b], map);
        Assert.Equal(new[] { "B12", "未映射" }, report.SequenceEnd.Select(x => x.Signal));
        Assert.Empty(report.Warnings);
        b.Steps.Add(Command("All"));
        Assert.Empty(RelayReview.Analyze([a, b], map).SequenceEnd);
        Assert.Equal(2, RelayReview.Analyze([b, a], map).SequenceEnd.Count);
    }

    [Fact]
    public void LastWriteWinsAcrossSheetsAndPreviewMatchesRemovingOnlyAllOff()
    {
        var reset = Command("All");
        reset.Cells[2] = "DOAllOFF";
        var a = new Project { Steps = [
            Command("Module=DO1|CH=[12 13 15]|Val=[1 1 1]"),
            Command("Module=DO2|CH=[12]|Val=[1]"), reset
        ] };
        var b = new Project { Steps = [
            Command("Module=DO1|CH=[13 15]|Val=[0 1]"), Command("DO2"),
            Command("Module=DO1|CH=[12]|Val=[0]", false)
        ] };
        var normal = RelayReview.Analyze([a,b], map);
        Assert.Equal(15, Assert.Single(normal.SequenceEnd).Channel);
        Assert.NotNull(normal.LastAllOff);
        var preview = RelayReview.Analyze([a,b], map, ignoreAllOff: true);
        Assert.Equal(1, preview.AllOffCount);
        Assert.Same(reset, a.Steps.Last());
        Assert.Equal(new[] {12, 15}, preview.SequenceEnd.Select(r => r.Channel));
        Assert.Same(a, preview.SequenceEnd[0].Project);
        Assert.Equal("红色指示灯", preview.SequenceEnd[0].Description);
        Assert.Same(b, preview.SequenceEnd[1].Project);
        a.Steps.Remove(reset);
        var after = RelayReview.Analyze([a,b], map);
        Assert.Equal(preview.SequenceEnd.Select(r => r.Channel), after.SequenceEnd.Select(r => r.Channel));
        Assert.Null(after.LastAllOff);
    }

    [Fact]
    public void DuplicateWritesAndIncompletePairsDoNotProduceFalseFinalClosures()
    {
        var sheet = new Project { Steps = [
            Command("Module=DO1|CH=[12]|Val=[1]"),
            Command("Module=DO1|CH=[12]|Val=[1]"),
            Command("Module=DO2|CH=[12]|Val=[1]"),
            Command("Module=DO2|CH=[12 13]|Val=[1]"),
            Command("Module=DO1|CH=[12]|Val=[0]", false)
        ] };
        var report = RelayReview.Analyze([sheet], map);
        Assert.Equal(2, Assert.Single(report.SequenceEnd).Position);
        Assert.Equal("DO1", Assert.Single(report.SequenceEnd).Module);
        Assert.Contains("第 4 步", Assert.Single(report.Warnings));
        Assert.Contains("未知", report.Warnings[0]);
        sheet.Steps.Add(Command("Module=DO1|CH=[12 12]|Val=[1 0]"));
        Assert.Empty(RelayReview.Analyze([sheet], map).SequenceEnd);
    }
}
