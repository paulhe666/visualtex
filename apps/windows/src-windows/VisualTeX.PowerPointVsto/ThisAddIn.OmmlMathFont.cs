using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;
using Office = Microsoft.Office.Core;

namespace VisualTeX.PowerPointVsto;

// WPS Presentation's "WPS 公式字体" menu (PowerPointRibbonWps.cs), the WPS Writer menu of the Word add-in
// (WordRibbonWps.cs): the font goes into every WPS equation VisualTeX writes (WpsOmmlMathFontSetting); WPS has no
// document math font, so existing equations change when they are edited. PowerPoint's tab has no such menu.
public sealed partial class ThisAddIn
{
    private static readonly string[] OmmlMathFontControlIds =
    {
        "VisualTeX.PowerPointVsto.OmmlMathFont",
        "VisualTeX.PowerPointVsto.OmmlMathFontFollow",
        "VisualTeX.PowerPointVsto.OmmlMathFontCambria",
        "VisualTeX.PowerPointVsto.OmmlMathFontStix",
        "VisualTeX.PowerPointVsto.OmmlMathFontTermes",
        "VisualTeX.PowerPointVsto.OmmlMathFontLatinModern",
    };

    public bool GetOmmlMathFontPressed(Office.IRibbonControl control)
    {
        try
        {
            return string.Equals(
                WordOmmlMathFontPolicy.Id(WpsOmmlMathFontSetting.EffectiveChoice),
                control?.Tag,
                StringComparison.Ordinal);
        }
        catch { return false; }
    }

    public bool GetOmmlMathFontEnabled(Office.IRibbonControl control)
    {
        var tag = control?.Tag;
        if (string.IsNullOrEmpty(tag) || tag == "menu") return true;
        try { return WpsOmmlMathFontSetting.IsAvailable(WordOmmlMathFontPolicy.Parse(tag)); }
        catch { return false; }
    }

    public string GetOmmlMathFontLabel(Office.IRibbonControl control)
    {
        var choice = WordOmmlMathFontPolicy.Parse(control?.Tag);
        var available = true;
        try { available = WpsOmmlMathFontSetting.IsAvailable(choice); } catch { available = false; }
        var name = choice switch
        {
            OmmlMathFontChoice.StixTwoMath => "STIX Two Math",
            OmmlMathFontChoice.TexGyreTermesMath => "TeX Gyre Termes Math",
            OmmlMathFontChoice.LatinModernMath => "Latin Modern Math",
            OmmlMathFontChoice.CambriaMath => "Cambria Math",
            _ => T("跟随文档（不更改）", "Follow Document (No Change)"),
        };
        if (choice is OmmlMathFontChoice.FollowDocument or OmmlMathFontChoice.CambriaMath) return name;
        return name + (available ? T("（内置）", " (bundled)") : T("（未安装）", " (not installed)"));
    }

    public void OnOmmlMathFontChanged(Office.IRibbonControl control, bool pressed)
    {
        _ = pressed;
        var choice = WordOmmlMathFontPolicy.Parse(control?.Tag);
        WpsOmmlMathFontSetting.RefreshAvailability();
        var family = WordOmmlMathFontPolicy.FontFamily(choice) ?? string.Empty;
        if (!WpsOmmlMathFontSetting.IsAvailable(choice))
        {
            SetStatus(T(
                $"WPS 公式字体：{family} 未安装（重新安装 VisualTeX 的 Office 集成可恢复），未更改设置。",
                $"WPS equation font: {family} is not installed (reinstalling VisualTeX's Office integration restores it); the setting is unchanged."));
            InvalidateOmmlMathFontControls();
            return;
        }
        WpsOmmlMathFontSetting.Save(choice);
        InvalidateOmmlMathFontControls();
        SetStatus(choice == OmmlMathFontChoice.FollowDocument
            ? T("WPS 公式字体：跟随文档，VisualTeX 写入的 WPS 公式使用 Cambria Math。",
                "WPS equation font: follow the document; WPS equations VisualTeX writes use Cambria Math.")
            : T($"WPS 公式字体：{family}。VisualTeX 之后插入、编辑或重绘的 WPS 公式使用它；已有公式在编辑后改用它。",
                $"WPS equation font: {family}. WPS equations VisualTeX inserts, edits or redraws from now on use it; an existing equation changes when it is edited."));
    }

    private void InvalidateOmmlMathFontControls()
    {
        var ribbon = _ribbonUi;
        if (ribbon is null) return;
        try
        {
            dynamic ui = ribbon;
            foreach (var id in OmmlMathFontControlIds) ui.InvalidateControl(id);
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }
}
