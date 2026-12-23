using VisualTeX.WordVsto;

namespace VisualTeX.WindowsOffice.Tests;

public sealed class MtefTemplatePileSlotTests
{
    private const string SeedMathMl =
        "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mi>x</mi><mo>+</mo><mn>1</mn></math>";

    [Fact]
    public void MtefReaderParsesPileDirectlyInsideBraceTemplateSlot()
    {
        var seed = MathTypeMtefFontSize.CreateEquationNativeAtFontSize(SeedMathMl, false, 12);
        var prefix = seed.Mtef.Take(seed.StructureOffset).ToArray();
        var body = new byte[]
        {
            MathTypeMtefCodec.RecordLine, 0,
            MathTypeMtefCodec.RecordTemplate, 0, MathTypeMtefCodec.TemplateBrace, 0x01, 0,
                MathTypeMtefCodec.RecordPile, 0, 1, 1,
                    MathTypeMtefCodec.RecordLine, 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceVariable), (byte)'x', 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceSymbol), (byte)'=', 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceNumber), (byte)'1', 0,
                    MathTypeMtefCodec.RecordEnd,
                    MathTypeMtefCodec.RecordLine, 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceVariable), (byte)'y', 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceSymbol), (byte)'=', 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceNumber), (byte)'2', 0,
                    MathTypeMtefCodec.RecordEnd,
                MathTypeMtefCodec.RecordEnd,
                MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceFence), (byte)'{', 0,
            MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordEnd,
        };
        var native = WrapMtefInEquationNative(prefix.Concat(body).ToArray());

        var mathMl = MathTypeMtefCodec.ReadEquationNativeMathMl(native);
        Assert.Contains("mfenced", mathMl, StringComparison.Ordinal);
        Assert.Contains("mtable", mathMl, StringComparison.Ordinal);

        var latex = MathMlToLatexConverter.ConvertWordEquation(mathMl);
        Assert.Contains(@"\begin{cases}", latex, StringComparison.Ordinal);
        Assert.Contains("x=1", latex.Replace(" ", string.Empty), StringComparison.Ordinal);
        Assert.Contains("y=2", latex.Replace(" ", string.Empty), StringComparison.Ordinal);
    }

    [Fact]
    public void MtefReaderParsesPileInsideBracketAndMatrixCells()
    {
        var seed = MathTypeMtefFontSize.CreateEquationNativeAtFontSize(SeedMathMl, false, 12);
        var prefix = seed.Mtef.Take(seed.StructureOffset).ToArray();
        var body = new byte[]
        {
            MathTypeMtefCodec.RecordLine, 0,
            MathTypeMtefCodec.RecordTemplate, 0, MathTypeMtefCodec.TemplateBracket, 0x03, 0,
                MathTypeMtefCodec.RecordPile, 0, 1, 1,
                    MathTypeMtefCodec.RecordLine, 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceVariable), (byte)'a', 0,
                    MathTypeMtefCodec.RecordEnd,
                    MathTypeMtefCodec.RecordLine, 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceVariable), (byte)'b', 0,
                    MathTypeMtefCodec.RecordEnd,
                MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceSymbol), (byte)'+', 0,
            MathTypeMtefCodec.RecordMatrix, 0, 1, 1, 1, 1, 1, 0, 0,
                MathTypeMtefCodec.RecordPile, 0, 1, 1,
                    MathTypeMtefCodec.RecordLine, 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceVariable), (byte)'c', 0,
                    MathTypeMtefCodec.RecordEnd,
                    MathTypeMtefCodec.RecordLine, 0,
                        MathTypeMtefCodec.RecordChar, 0, (byte)(128 + MathTypeMtefCodec.TypefaceVariable), (byte)'d', 0,
                    MathTypeMtefCodec.RecordEnd,
                MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordEnd,
            MathTypeMtefCodec.RecordEnd,
        };
        var native = WrapMtefInEquationNative(prefix.Concat(body).ToArray());

        var mathMl = MathTypeMtefCodec.ReadEquationNativeMathMl(native);
        var latex = MathMlToLatexConverter.ConvertWordEquation(mathMl);
        Assert.Contains(@"\begin{bmatrix}", latex, StringComparison.Ordinal);
        Assert.Contains("a", latex, StringComparison.Ordinal);
        Assert.Contains("d", latex, StringComparison.Ordinal);
    }

    private static byte[] WrapMtefInEquationNative(byte[] mtef)
    {
        var native = new byte[28 + mtef.Length];
        Buffer.BlockCopy(BitConverter.GetBytes((ushort)28), 0, native, 0, sizeof(ushort));
        Buffer.BlockCopy(BitConverter.GetBytes((uint)0x00020000), 0, native, 2, sizeof(uint));
        Buffer.BlockCopy(BitConverter.GetBytes((uint)mtef.Length), 0, native, 8, sizeof(uint));
        Buffer.BlockCopy(mtef, 0, native, 28, mtef.Length);
        return native;
    }
}
