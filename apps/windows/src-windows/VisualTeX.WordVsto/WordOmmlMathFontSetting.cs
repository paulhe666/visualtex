using VisualTeX.WindowsOffice.VstoShared;

namespace VisualTeX.WordVsto;

/// <summary>
/// The per-user OMML Font choice (ribbon menu, <see cref="OmmlMathFontChoiceStore"/>, shared with WPS
/// Presentation's "WPS 公式字体") and whether its font is usable on this PC. Installed into
/// <see cref="WordOmmlMathFontPolicy"/> at add-in startup.
/// </summary>
internal static class WordOmmlMathFontSetting
{
    private static readonly object Gate = new();
    private static readonly Dictionary<string, bool> Availability = new(StringComparer.OrdinalIgnoreCase);
    // A choice the profile would not store: kept for this session.
    private static OmmlMathFontChoice? _unsaved;

    // Read each time: WPS Presentation (another add-in) may have changed it.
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

    internal static bool IsAvailable(string family)
    {
        lock (Gate)
        {
            if (Availability.TryGetValue(family, out var known)) return known;
        }
        bool available;
        if (WordOfficeMathFontLoader.Find(family) is { } bundled)
        {
            // Bundled with the Office integration; loaded (and hash-checked) on demand.
            available = WordOfficeMathFontLoader.TryEnsureLoaded(bundled, out _);
        }
        else
        {
            available = OmmlMathFontChoiceStore.IsInstalled(family);
        }
        lock (Gate) Availability[family] = available;
        return available;
    }

    /// <summary>The choice the ribbon shows as selected: follow for a missing font.</summary>
    internal static OmmlMathFontChoice EffectiveChoice =>
        WordOmmlMathFontPolicy.EffectiveFontFamily(Choice, IsAvailable) is null
            ? OmmlMathFontChoice.FollowDocument
            : Choice;

    internal static string? EffectiveFont =>
        WordOmmlMathFontPolicy.EffectiveFontFamily(Choice, IsAvailable);

    internal static void Install() =>
        WordOmmlMathFontPolicy.Configure(
            () => EffectiveFont,
            (document, font) => WordOmmlMathFont.ApplyDocumentOmmlMathFont(
                (Microsoft.Office.Interop.Word.Document)document, font));

    internal static void Uninstall() => WordOmmlMathFontPolicy.Configure(null, null);
}
