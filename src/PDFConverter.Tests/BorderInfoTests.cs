using Xunit;

namespace PDFConverter.Tests;

public class BorderInfoTests
{
    [Fact]
    public void Empty_HasNoEdges()
    {
        var empty = BorderInfo.Empty;

        Assert.Equal((0, 0, 0, 0), (empty.TopWidth, empty.BottomWidth, empty.LeftWidth, empty.RightWidth));
        Assert.Equal((null, null, null, null), (empty.TopColor, empty.BottomColor, empty.LeftColor, empty.RightColor));
    }
}
