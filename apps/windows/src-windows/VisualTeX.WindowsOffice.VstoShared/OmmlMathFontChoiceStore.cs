using System;
using Microsoft.Win32;
using VisualTeX.WindowsOffice.Contracts;

namespace VisualTeX.WindowsOffice.VstoShared;

/// <summary>
/// The per-user OMML font choice (HKCU), one for every host: Word's "OMML 字体", WPS Writer's and WPS
/// Presentation's "WPS 公式字体". PowerPoint has no menu and writes Cambria Math: other math fonts do not survive
/// reopening a presentation there. Read on every use, so a choice made in one host (or process) holds in the others.
/// </summary>
internal static class OmmlMathFontChoiceStore
{
    private const string RegistryPath = @"Software\VisualTeX\WordVsto";
    private const string ValueName = "OmmlMathFont";

    internal static OmmlMathFontChoice Read()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(RegistryPath, writable: false);
            if (key?.GetValue(ValueName) is string stored) return WordOmmlMathFontPolicy.Parse(stored);
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        return OmmlMathFontChoice.FollowDocument;
    }

    /// <summary>False when the profile rejects it.</summary>
    internal static bool Write(OmmlMathFontChoice choice)
    {
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(RegistryPath, writable: true);
            key?.SetValue(ValueName, WordOmmlMathFontPolicy.Id(choice), RegistryValueKind.String);
            return key is not null;
        }
        catch (Exception ignored)
        {
            IgnoredErrors.Ignore(ignored);
            return false;
        }
    }

    /// <summary>Whether a font family is installed (GDI+ substitutes a fallback family for one that is not).</summary>
    internal static bool IsInstalled(string family)
    {
        try
        {
            using var font = new System.Drawing.Font(family, 12f);
            return string.Equals(font.Name, family, StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }
}
