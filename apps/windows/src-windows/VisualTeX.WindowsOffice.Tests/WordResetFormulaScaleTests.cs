using VisualTeX.WindowsOffice.VstoShared;
using VisualTeX.WordVsto;

namespace VisualTeX.WindowsOffice.Tests;

public sealed class WordResetFormulaScaleTests
{
    [Fact]
    public void NormalMathTypeRoundingDifferencesAreNotFlaggedAsStretched()
    {
        // Word VML sizes round to 0.5pt while MathType's native renderer rounds to whole points.
        Assert.False(WordMathTypePresentation.IsEquationGeometryStretched(
            widthPt: 7.5f, heightPt: 12.5f,
            originalWidthPt: 7.3f, originalHeightPt: 12.3f,
            nativeWidthPt: 7f, nativeHeightPt: 12f));
        Assert.False(WordMathTypePresentation.IsEquationGeometryStretched(
            widthPt: 113f, heightPt: 18.5f,
            originalWidthPt: 113f, originalHeightPt: 18.25f,
            nativeWidthPt: 113f, nativeHeightPt: 18f));
    }

    [Fact]
    public void ManuallyDraggedAndDriftedEquationsAreFlaggedAsStretched()
    {
        // Dragged handle in Word (displayed differs from dxaOrig/dyaOrig by > 0.55pt).
        Assert.True(WordMathTypePresentation.IsEquationGeometryStretched(
            widthPt: 8.5f, heightPt: 12.5f,
            originalWidthPt: 7.3f, originalHeightPt: 12.3f,
            nativeWidthPt: 7f, nativeHeightPt: 12f));

        // Corrupted dxaOrig + displayed dimensions drifted from native size by > 1.0pt.
        Assert.True(WordMathTypePresentation.IsEquationGeometryStretched(
            widthPt: 15f, heightPt: 12.5f,
            originalWidthPt: 15f, originalHeightPt: 12.5f,
            nativeWidthPt: 7f, nativeHeightPt: 12f));
    }

    [Fact]
    public void ResetScaleRibbonVectorIconRendersAtExpectedSize()
    {
        Assert.Contains("resetScale", RibbonVectorIconRenderer.Keys);
        using var bitmap = RibbonVectorIconRenderer.Create("resetScale");
        Assert.Equal(RibbonVectorIconRenderer.PixelSize, bitmap.Width);
        Assert.Equal(RibbonVectorIconRenderer.PixelSize, bitmap.Height);
    }
}
