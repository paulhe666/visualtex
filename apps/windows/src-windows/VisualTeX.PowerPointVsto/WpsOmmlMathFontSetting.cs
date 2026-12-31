using VisualTeX.WindowsOffice.VstoShared;

namespace VisualTeX.PowerPointVsto;

/// <summary>
/// WPS Presentation's "WPS 公式字体": the math font VisualTeX writes into the WPS equations it inserts, edits,
/// converts or redraws, the same per-user choice as Word's "OMML 字体" and WPS Writer's menu
/// (<see cref="OmmlMathFontChoiceStore"/>). WPS keeps any installed math font in a saved presentation. PowerPoint
/// gets no menu and Cambria Math: it draws other math fonts with wrong glyphs once a presentation is reopened.
/// </summary>
internal static class WpsOmmlMathFontSetting
{
    private static readonly object Gate = new();
    private static readonly Dictionary<string, bool> Availability = new(StringComparer.OrdinalIgnoreCase);
    private static OmmlMathFontChoice? _unsaved;

    internal static OmmlMathFontChoice Choice => _unsaved ?? OmmlMathFontChoiceStore.Read();

    internal static void Save(OmmlMathFontChoice choice)
    {
        var saved = OmmlMathFontChoiceStore.Write(choice);
        lock (Gate)
        {
            _unsaved = saved ? null : choice;
            Availability.Clear();
        }
    }

    /// <summary>Forget cached font availability (the user may have installed a font).</summary>
    internal static void RefreshAvailability()
    {
        lock (Gate) Availability.Clear();
    }

    internal static bool IsAvailable(OmmlMathFontChoice choice) =>
        WordOmmlMathFontPolicy.FontFamily(choice) is not { } family || IsAvailable(family);

    private static bool IsAvailable(string family)
    {
        lock (Gate)
        {
            if (Availability.TryGetValue(family, out var known)) return known;
        }
        var available = OmmlMathFontChoiceStore.IsInstalled(family);
        lock (Gate) Availability[family] = available;
        return available;
    }

    /// <summary>The choice the ribbon shows as selected: follow for a missing font.</summary>
    internal static OmmlMathFontChoice EffectiveChoice =>
        EffectiveFont is null ? OmmlMathFontChoice.FollowDocument : Choice;

    /// <summary>
    /// The font to write into a native equation: the chosen one in WPS Presentation when it is installed, else null
    /// (Cambria Math, as in PowerPoint).
    /// </summary>
    internal static string? EffectiveFont =>
        OfficeHostEnvironment.IsWps ? WordOmmlMathFontPolicy.EffectiveFontFamily(Choice, IsAvailable) : null;
}
