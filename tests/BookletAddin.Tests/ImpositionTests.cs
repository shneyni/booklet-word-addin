using BookletAddin;
using Xunit;

public class ImpositionTests
{
    private static string Dump(int pages)
    {
        var l = Imposition.Impose(pages);
        var parts = new System.Collections.Generic.List<string>();
        foreach (var s in l.Sides) parts.Add(s.Sheet + (s.IsFront ? "F" : "B") + ":" + s.Left + "," + s.Right);
        return l.Total + "|" + string.Join(" ", parts);
    }

    [Fact] public void OnePage_PadsToFour()   { Assert.Equal("4|1F:1,4 1B:3,2", Dump(1)); }
    [Fact] public void FourPages_OneSheet()   { Assert.Equal("4|1F:1,4 1B:3,2", Dump(4)); }
    [Fact] public void FivePages_PadsToEight(){ Assert.Equal("8|1F:1,8 1B:7,2 2F:3,6 2B:5,4", Dump(5)); }
    [Fact] public void EightPages_TwoSheets() { Assert.Equal("8|1F:1,8 1B:7,2 2F:3,6 2B:5,4", Dump(8)); }
    [Fact] public void TenPages_ThreeSheets() { Assert.Equal("12|1F:1,12 1B:11,2 2F:3,10 2B:9,4 3F:5,8 3B:7,6", Dump(10)); }

    [Fact]
    public void EveryPageAppearsOnce()
    {
        var l = Imposition.Impose(37);
        var seen = new System.Collections.Generic.HashSet<int>();
        foreach (var s in l.Sides) { Assert.True(seen.Add(s.Left)); Assert.True(seen.Add(s.Right)); }
        Assert.Equal(l.Total, seen.Count);
    }
}
