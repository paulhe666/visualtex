using VisualTeX.WindowsOffice.VstoShared;
using VisualTeX.WordVsto;

namespace VisualTeX.WindowsOffice.Tests;

public sealed class WordResetFormulaScaleTests
{
    [Theory]
    // the shown size only rounded by Word
    [InlineData(7.5f, 12.5f, 7.3f, 12.3f, false)]
    [InlineData(113f, 18.5f, 113f, 18.25f, false)]
    // dragged at a side, at the bottom, at a corner
    [InlineData(8.5f, 12.5f, 7.3f, 12.3f, true)]
    [InlineData(26f, 26.5f, 26f, 33.1f, true)]
    [InlineData(52f, 66.2f, 26f, 33.1f, true)]
    public void OnlyASizeWordDidNotRoundCountsAsStretched(
        float width, float height, float originalWidth, float originalHeight, bool expected) =>
        Assert.Equal(expected, WordMathTypePresentation.IsFormulaStretched(width, height, originalWidth, originalHeight));

    [Fact]
    public void ResetScaleRibbonVectorIconRendersAtExpectedSize()
    {
        Assert.Contains("resetScale", RibbonVectorIconRenderer.Keys);
        using var bitmap = RibbonVectorIconRenderer.Create("resetScale");
        Assert.Equal(RibbonVectorIconRenderer.PixelSize, bitmap.Width);
        Assert.Equal(RibbonVectorIconRenderer.PixelSize, bitmap.Height);
    }
}
