using VisualTeX.WordVsto;
using Xunit;

namespace VisualTeX.WindowsOffice.Tests;

// MathType's equation number format (MTEquationNumber2). Every row was measured with MathType 6.9 in Word 16
// (2026-12-10): the format written into the document, MathType's own Insert Equation Number after a chapter break
// (numbers 1 and 2), a section break (3) and another chapter break (4): the MTPlaceRef instruction and what the four
// numbers show; and what MathType's Format Equation Numbers dialog showed for the format (Simple or Advanced, and
// the format in its box). MathType 7.9.1's macros for all of this are the same code.
public sealed class EquationNumberPatternTests
{
    public static IEnumerable<object[]> MathTypeMeasured => new[]
    {
        new object[] { "(#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1)", "(2)", "(1)", "(1)" }, true, "(#E1)" },
        new object[] { "(#C1.#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1.1)", "(1.2)", "(1.1)", "(2.1)" }, true, "(#C1.#E1)" },
        new object[] { "(#C1-#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1-1)", "(1-2)", "(1-1)", "(2-1)" }, true, "(#C1-#E1)" },
        new object[] { "(#C1.#S1.#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTSec \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1.1.1)", "(1.1.2)", "(1.2.1)", "(2.1.1)" }, true, "(#C1.#S1.#E1)" },
        new object[] { "(#C1.#S1-#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTSec \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1.1-1)", "(1.1-2)", "(1.2-1)", "(2.1-1)" }, false, "(#C1.#S1-#E1)" },
        new object[] { "(#S1.#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTSec \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1.1)", "(1.2)", "(2.1)", "(1.1)" }, true, "(#S1.#E1)" },
        new object[] { "\uFF08#E1\uFF09", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\uFF08\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\uFF09", new[] { "\uFF081\uFF09", "\uFF082\uFF09", "\uFF081\uFF09", "\uFF081\uFF09" }, false, "\uFF08#E1\uFF09" },
        new object[] { "\uFF08#C1-#E1\uFF09", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\uFF08\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\uFF09", new[] { "\uFF081-1\uFF09", "\uFF081-2\uFF09", "\uFF081-1\uFF09", "\uFF082-1\uFF09" }, false, "\uFF08#C1-#E1\uFF09" },
        new object[] { "\uFF08#C1.#E1\uFF09", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\uFF08\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\uFF09", new[] { "\uFF081.1\uFF09", "\uFF081.2\uFF09", "\uFF081.1\uFF09", "\uFF082.1\uFF09" }, false, "\uFF08#C1.#E1\uFF09" },
        new object[] { "\uFF08#C1.#S1-#E1\uFF09", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\uFF08\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTSec \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\uFF09", new[] { "\uFF081.1-1\uFF09", "\uFF081.1-2\uFF09", "\uFF081.2-1\uFF09", "\uFF082.1-1\uFF09" }, false, "\uFF08#C1.#S1-#E1\uFF09" },
        new object[] { "\u3010#C1-#E1\u3011", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\u3010\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\u3011", new[] { "\u30101-1\u3011", "\u30101-2\u3011", "\u30101-1\u3011", "\u30102-1\u3011" }, false, "\u3010#C1-#E1\u3011" },
        new object[] { "\u3014#C1.#E1\u3015", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\u3014\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\u3015", new[] { "\u30141.1\u3015", "\u30141.2\u3015", "\u30141.1\u3015", "\u30142.1\u3015" }, false, "\u3014#C1.#E1\u3015" },
        new object[] { "[#C1.#E1]", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015[\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015]", new[] { "[1.1]", "[1.2]", "[1.1]", "[2.1]" }, true, "[#C1.#E1]" },
        new object[] { "{#E1}", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015{\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015}", new[] { "{1}", "{2}", "{1}", "{1}" }, true, "{#E1}" },
        new object[] { "<#C1-#E1>", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015<\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015>", new[] { "<1-1>", "<1-2>", "<1-1>", "<2-1>" }, true, "<#C1-#E1>" },
        new object[] { "\u5F0F#E1", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\u5F0F\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015", new[] { "\u5F0F1", "\u5F0F2", "\u5F0F1", "\u5F0F1" }, true, "#E1" },
        new object[] { "\u5F0F(#C1-#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\u5F0F(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "\u5F0F(1-1)", "\u5F0F(1-2)", "\u5F0F(1-1)", "\u5F0F(2-1)" }, false, "\u5F0F(#C1-#E1)" },
        new object[] { "Eq. (#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015Eq. (\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "Eq. (1)", "Eq. (2)", "Eq. (1)", "Eq. (1)" }, false, "Eq. (#E1)" },
        new object[] { "#E1", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015", new[] { "1", "2", "1", "1" }, true, "#E1" },
        new object[] { "#C1-#E1", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015", new[] { "1-1", "1-2", "1-1", "2-1" }, true, "#C1-#E1" },
        new object[] { "(#CI.#Ea)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Roman \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* alphabetic \\* MERGEFORMAT \u0015)", new[] { "(I.a)", "(I.b)", "(I.a)", "(II.a)" }, true, "(#CI.#Ea)" },
        new object[] { "(#Ci-#EA)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* roman \\* MERGEFORMAT \u0015-\u0013 SEQ MTEqn \\c \\* Alphabetic \\* MERGEFORMAT \u0015)", new[] { "(i-A)", "(i-B)", "(i-A)", "(ii-A)" }, true, "(#Ci-#EA)" },
        new object[] { "(#C1\u2013#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015\u2013\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1\u20131)", "(1\u20132)", "(1\u20131)", "(2\u20131)" }, true, "(#C1\u2013#E1)" },
        new object[] { "\uFF08#C1\uFF0E#E1\uFF09", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015\uFF08\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015\uFF0E\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015\uFF09", new[] { "\uFF081\uFF0E1\uFF09", "\uFF081\uFF0E2\uFF09", "\uFF081\uFF0E1\uFF09", "\uFF082\uFF0E1\uFF09" }, false, "\uFF08#C1\uFF0E#E1\uFF09" },
        new object[] { "( #E1 )", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015( \u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015 )", new[] { "( 1 )", "( 2 )", "( 1 )", "( 1 )" }, false, "( #E1 )" },
        new object[] { "(#E1.#C1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1.1)", "(2.1)", "(1.1)", "(1.2)" }, true, "(#C1.#E1)" },
        new object[] { "(#C1.#E1.#S1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTSec \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1.1.1)", "(1.2.1)", "(1.1.2)", "(2.1.1)" }, true, "(#C1.#S1.#E1)" },
        new object[] { "(#C1:#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015:\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1:1)", "(1:2)", "(1:1)", "(2:1)" }, true, "(#C1:#E1)" },
        new object[] { "(#C1-#S1.#E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015-\u0013 SEQ MTSec \\c \\* Arabic \\* MERGEFORMAT \u0015.\u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1-1.1)", "(1-1.2)", "(1-2.1)", "(2-1.1)" }, false, "(#C1-#S1.#E1)" },
        new object[] { "(#C1 - #E1)", " MACROBUTTON MTPlaceRef \\* MERGEFORMAT \u0013 SEQ MTEqn \\h \\* MERGEFORMAT \u0015(\u0013 SEQ MTChap \\c \\* Arabic \\* MERGEFORMAT \u0015 - \u0013 SEQ MTEqn \\c \\* Arabic \\* MERGEFORMAT \u0015)", new[] { "(1 - 1)", "(1 - 2)", "(1 - 1)", "(2 - 1)" }, true, "(#C1 - #E1)" },
    };

    // The four numbers' counter values: chapter, section, equation (a section break restarts MTEqn).
    private static readonly (int Chapter, int Section, int Equation)[] Counters = { (1, 1, 1), (1, 1, 2), (1, 2, 1), (2, 1, 1) };

    [Theory]
    [MemberData(nameof(MathTypeMeasured))]
    public void WritesTheNumberAsMathTypeDoes(string format, string placeRefCode, string[] shown, bool simple, string dialogShows)
    {
        var parts = EquationNumberPattern.Parse(format).MathTypePlaceRefParts();
        var code = " MACROBUTTON MTPlaceRef" + string.Concat(parts.Select(part => part.IsField ? "\u0013" + part.Value + "\u0015" : part.Value));
        Assert.Equal(placeRefCode, code);
        _ = shown; _ = simple; _ = dialogShows;
    }

    [Theory]
    [MemberData(nameof(MathTypeMeasured))]
    public void ShowsTheNumbersAsWordDoes(string format, string placeRefCode, string[] shown, bool simple, string dialogShows)
    {
        var pattern = EquationNumberPattern.Parse(format);
        Assert.Equal(shown, Counters.Select(c => pattern.Format(c.Chapter, c.Section, c.Equation)).ToArray());
        _ = placeRefCode; _ = simple; _ = dialogShows;
    }

    [Theory]
    [MemberData(nameof(MathTypeMeasured))]
    public void KnowsWhatMathTypesDialogShows(string format, string placeRefCode, string[] shown, bool simple, string dialogShows)
    {
        var dialog = EquationNumberPattern.MathTypeDialogShows(format);
        Assert.Equal(simple, dialog.Simple);
        Assert.Equal(dialogShows, dialog.Shown);
        // a format MathType users would see otherwise is refused
        if (dialogShows != format) Assert.NotNull(EquationNumberPattern.Problem(format));
        _ = placeRefCode; _ = shown;
    }

    [Theory]
    [InlineData("")]
    [InlineData(" (#E1)")]
    [InlineData("(#E1) ")]
    [InlineData("(#C1-)")]
    [InlineData("(#E1#)")]
    [InlineData("(#E1.#E1)")]
    [InlineData("(#Cx-#E1)")]
    [InlineData("(\\#E1)")]
    [InlineData("(#E1\t)")]
    [InlineData("#E1")]
    [InlineData("#C1-#E1")]
    [InlineData("(#S1.#E1)")]
    public void RefusesFormatsMathTypeCannotHoldAsTheyAre(string format) =>
        Assert.NotNull(EquationNumberPattern.Problem(format));

    [Fact]
    public void RefusesFormatsLongerThanOneProperty() =>
        Assert.NotNull(EquationNumberPattern.Problem("(" + new string('x', 260) + "#E1)"));

    [Theory]
    [InlineData("(#E1)", 0, "(", ")")]
    [InlineData("\uFF08#C1-#E1\uFF09", 1, "\uFF08", "\uFF09")]
    [InlineData("(#C1.#S1-#E1)", 2, "(", ")")]
    [InlineData("#E1", 0, "", "")]
    [InlineData("\u5F0F(#C1-#E1)", 1, "\u5F0F(", ")")]
    public void ReadsTheScopeAndTheBrackets(string format, int headingLevel, string opening, string closing)
    {
        var pattern = EquationNumberPattern.Parse(format);
        Assert.Equal(headingLevel, pattern.HeadingLevel);
        Assert.Equal(opening, pattern.Opening);
        Assert.Equal(closing, pattern.Closing);
    }

    [Theory]
    [InlineData("custom:\uFF08#C1-#E1\uFF09", true, 1, "-", "\uFF08#C1-#E1\uFF09")]
    [InlineData("custom:\u3010#C1.#S1.#E1\u3011", true, 2, ".", "\u3010#C1.#S1.#E1\u3011")]
    [InlineData("custom:\uFF08#E1\uFF09", true, 0, "", "\uFF08#E1\uFF09")]
    [InlineData("custom:(#C1-#E1)", false, 1, "-", "(#C1-#E1)")]
    [InlineData("custom:(#S1.#E1)", false, 0, "", "(#E1)")]
    [InlineData("heading2-dash", false, 2, "-", "(#C1.#S1-#E1)")]
    [InlineData("nonsense", false, 0, "", "(#E1)")]
    public void ResolvesCustomAndPresetFormats(string id, bool custom, int level, string separator, string pattern)
    {
        var format = EquationNumberFormat.Resolve(id);
        Assert.Equal(custom, format.IsCustom);
        Assert.Equal(level, format.HeadingLevel);
        Assert.Equal(separator, format.Separator);
        Assert.Equal(pattern, format.Pattern.Text);
    }

    [Theory]
    [InlineData(1, "I", "A")]
    [InlineData(4, "IV", "D")]
    [InlineData(26, "XXVI", "Z")]
    [InlineData(27, "XXVII", "AA")]
    [InlineData(53, "LIII", "AAA")]
    public void NumbersInWordsStyles(int value, string roman, string alphabetic)
    {
        Assert.Equal(roman, EquationNumberPattern.FormatNumber(value, 'I'));
        Assert.Equal(roman.ToLowerInvariant(), EquationNumberPattern.FormatNumber(value, 'i'));
        Assert.Equal(alphabetic, EquationNumberPattern.FormatNumber(value, 'A'));
        Assert.Equal(alphabetic.ToLowerInvariant(), EquationNumberPattern.FormatNumber(value, 'a'));
    }
}