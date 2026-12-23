using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;
using Extensibility;
using Office = Microsoft.Office.Core;
using Task = System.Threading.Tasks.Task;
using VisualTeX.WindowsOffice.Contracts;
using VisualTeX.WindowsOffice.VstoShared;

namespace VisualTeX.WordVsto;

[ComVisible(true)]
[Guid("D4A1A3CB-0ED7-4B2F-8A2B-5CB0B1E25421")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IWordRibbonCallbacks
{
    [DispId(1)]
    void OnRibbonLoad(object ribbonUi);

    [DispId(2)]
    void OnInsertInline(object control);

    [DispId(3)]
    void OnInsertDisplay(object control);

    [DispId(4)]
    void OnEditSelected(object control);

    [DispId(5)]
    void OnConvertSelected(object control);

    [DispId(6)]
    void OnUpdateEquationNumbers(object control);

    [DispId(8)]
    void OnDeleteSelected(object control);

    [DispId(9)]
    void OnOpenDesktop(object control);

    [DispId(10)]
    void OnInsertEquationReference(object control);

    [DispId(11)]
    void OnInsertInlineOmml(object control);

    [DispId(12)]
    void OnInsertDisplayOmml(object control);

    [DispId(13)]
    void OnConvertSelectedToOmml(object control);

    [DispId(14)]
    object? GetRibbonImage(Office.IRibbonControl control);

    [DispId(15)]
    string GetFormulaFontSizeText(Office.IRibbonControl control);

    [DispId(16)]
    bool GetFormulaFontSizeEnabled(Office.IRibbonControl control);

    [DispId(17)]
    void OnFormulaFontSizeChanged(Office.IRibbonControl control, string value);

    [DispId(18)]
    void OnDecreaseFormulaFontSize(object control);

    [DispId(19)]
    void OnIncreaseFormulaFontSize(object control);

    [DispId(20)]
    void OnBulkImport(object control);

    [DispId(21)]
    void OnRedrawSelectionToOmml(object control);

    [DispId(22)]
    void OnRedrawSelectionToOle(object control);

    [DispId(23)]
    void OnRedrawDocumentToOmml(object control);

    [DispId(24)]
    void OnRedrawDocumentToOle(object control);

    [DispId(25)]
    bool GetEquationNumberFormatPressed(Office.IRibbonControl control);

    [DispId(26)]
    void OnEquationNumberFormatChanged(Office.IRibbonControl control, bool pressed);

    [DispId(27)]
    void OnRedrawSelectionOleToLatex(object control);

    [DispId(28)]
    void OnRedrawSelectionOmmlToLatex(object control);

    [DispId(29)]
    void OnRedrawDocumentOleToLatex(object control);

    [DispId(30)]
    void OnRedrawDocumentOmmlToLatex(object control);

    [DispId(31)]
    void OnConvertVisualTeXToMathTypeSelection(object control);

    [DispId(32)]
    void OnConvertVisualTeXToMathTypeDocument(object control);

    [DispId(33)]
    void OnConvertMathTypeToVisualTeXSelection(object control);

    [DispId(34)]
    void OnConvertMathTypeToVisualTeXDocument(object control);

    [DispId(35)]
    void OnConvertOmmlToMathTypeSelection(object control);

    [DispId(36)]
    void OnConvertOmmlToMathTypeDocument(object control);

    [DispId(37)]
    void OnConvertMathTypeToOmmlSelection(object control);

    [DispId(38)]
    void OnConvertMathTypeToOmmlDocument(object control);

    [DispId(39)]
    void OnRedrawSelectionToMathType(object control);

    [DispId(40)]
    void OnRedrawDocumentToMathType(object control);

    [DispId(41)]
    void OnRedrawSelectionMathTypeToLatex(object control);

    [DispId(42)]
    void OnRedrawDocumentMathTypeToLatex(object control);

    [DispId(43)]
    void OnConvertVisualTeXToOmmlSelection(object control);

    [DispId(44)]
    void OnConvertVisualTeXToOmmlDocument(object control);

    [DispId(45)]
    void OnConvertOmmlToVisualTeXSelection(object control);

    [DispId(46)]
    void OnConvertOmmlToVisualTeXDocument(object control);

    [DispId(47)]
    void OnRepairInlineFormulaBaselines(object control);

    // DispIds 48-50 belonged to the retired split-button default-scope
    // callbacks. Each conversion row now has explicit selection and document
    // buttons; the ids stay unused so no callback is ever renumbered.

    [DispId(51)]
    void OnRepairMathTypeDisplays(object control);

    [DispId(52)]
    void OnUpdateEquationFormat(object control);

    [DispId(53)]
    void OnNumberDisplayFormulasSelection(object control);

    [DispId(54)]
    void OnNumberDisplayFormulasDocument(object control);

    [DispId(55)]
    bool GetOmmlMathFontPressed(Office.IRibbonControl control);

    [DispId(56)]
    void OnOmmlMathFontChanged(Office.IRibbonControl control, bool pressed);

    [DispId(57)]
    bool GetOmmlMathFontEnabled(Office.IRibbonControl control);

    [DispId(58)]
    string GetOmmlMathFontLabel(Office.IRibbonControl control);

    [DispId(59)]
    string GetFormulaKindFontSizeText(Office.IRibbonControl control);

    [DispId(60)]
    bool GetFormulaKindFontSizeEnabled(Office.IRibbonControl control);

    [DispId(61)]
    void OnFormulaKindFontSizeChanged(Office.IRibbonControl control, string value);

    [DispId(62)]
    void OnConvertFormulasTo(Office.IRibbonControl control);

    [DispId(63)]
    void OnFormulasToLatex(Office.IRibbonControl control);

    [DispId(64)]
    int GetOmmlMathFontItemCount(Office.IRibbonControl control);

    [DispId(65)]
    string GetOmmlMathFontItemLabel(Office.IRibbonControl control, int index);

    [DispId(66)]
    int GetOmmlMathFontSelectedIndex(Office.IRibbonControl control);

    [DispId(67)]
    void OnOmmlMathFontSelected(Office.IRibbonControl control, string selectedId, int selectedIndex);

    [DispId(68)]
    void OnRepairDisplayFormulas(object control);

    [DispId(69)]
    void OnCustomEquationNumberFormat(Office.IRibbonControl control, bool pressed);

    [DispId(70)]
    string GetCustomNumberFormatLabel(Office.IRibbonControl control);

    [DispId(71)]
    void OnResetFormulaScaleSelection(object control);

    [DispId(72)]
    void OnResetFormulaScaleDocument(object control);

}

[ComVisible(true)]
[Guid("F1B68342-F9C6-4E7D-A9C6-A2F64C3558A1")]
[ProgId("VisualTeX.WordVsto")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IWordRibbonCallbacks))]
public sealed partial class ThisAddIn : IDTExtensibility2, Office.IRibbonExtensibility, IWordRibbonCallbacks
{
    private const int AllowAnyProcessToSetForeground = -1;
    private const float MathTypePreviewHorizontalSafetyInsetPixels = 4.0f;

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AllowSetForegroundWindow(int processId);

    [StructLayout(LayoutKind.Sequential)]
    private struct PhysicalPoint { public int X; public int Y; }

    // Physical coordinates, like the low-level mouse hook and Window.GetPoint,
    // whatever DPI awareness Office gives the add-in's thread.
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetPhysicalCursorPos(out PhysicalPoint point);

    static ThisAddIn() => VstoDependencyResolver.Install();

    private static void GrantVisualTeXForegroundActivation()
    {
        try { _ = AllowSetForegroundWindow(AllowAnyProcessToSetForeground); }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    private const string RibbonXml = """
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="OnRibbonLoad">
  <ribbon>
    <tabs>
      <tab id="VisualTeX.WordVsto.Tab" label="VisualTeX" insertAfterMso="TabHome">
        <group id="VisualTeX.WordVsto.Group" label="VisualTeX">
          <button id="VisualTeX.WordVsto.Inline" label="OLE 行内公式" size="large" tag="oleInline" getImage="GetRibbonImage" onAction="OnInsertInline" />
          <button id="VisualTeX.WordVsto.Display" label="OLE 行间公式" size="large" tag="oleDisplay" getImage="GetRibbonImage" onAction="OnInsertDisplay" />
          <button id="VisualTeX.WordVsto.InlineOmml" label="OMML 行内公式" size="large" screentip="插入 Word 原生公式" supertip="插入可由 Word 原生公式工具直接编辑、同时保留 VisualTeX LaTeX 元数据的 OMML 行内公式。" tag="ommlInline" getImage="GetRibbonImage" onAction="OnInsertInlineOmml" />
          <button id="VisualTeX.WordVsto.DisplayOmml" label="OMML 行间公式" size="large" screentip="插入 Word 原生公式" supertip="插入可由 Word 原生公式工具直接编辑、同时保留 VisualTeX LaTeX 元数据的 OMML 行间公式。" tag="ommlDisplay" getImage="GetRibbonImage" onAction="OnInsertDisplayOmml" />
          <button id="VisualTeX.WordVsto.Edit" label="编辑所选公式" size="large" tag="editSelected" getImage="GetRibbonImage" onAction="OnEditSelected" />
          <box id="VisualTeX.WordVsto.NumberingBox" boxStyle="vertical">
            <button id="VisualTeX.WordVsto.UpdateNumbers" label="更新公式编号" screentip="更新 VisualTeX 与 MathType 公式编号" supertip="刷新当前文档中的 VisualTeX 编号，以及 MathType 原生 MTChap/MTSec/MTEqn 编号和对应公式引用。" tag="updateNumbers" getImage="GetRibbonImage" onAction="OnUpdateEquationNumbers" />
            <menu id="VisualTeX.WordVsto.NumberFormat" label="编号格式" screentip="设置当前文档的公式编号格式" supertip="选择后同步更新当前文档已有的 VisualTeX 编号和 MathType 原生 MTPlaceRef 编号，并应用于后续新插入的带编号公式。">
              <toggleButton id="VisualTeX.WordVsto.NumberFormatContinuous" label="全文连续编号（1）" tag="continuous" getPressed="GetEquationNumberFormatPressed" onAction="OnEquationNumberFormatChanged" />
              <toggleButton id="VisualTeX.WordVsto.NumberFormatHeading1Dot" label="按章编号（1.1）" tag="heading1-dot" getPressed="GetEquationNumberFormatPressed" onAction="OnEquationNumberFormatChanged" />
              <toggleButton id="VisualTeX.WordVsto.NumberFormatHeading1Dash" label="按章编号（1-1）" tag="heading1-dash" getPressed="GetEquationNumberFormatPressed" onAction="OnEquationNumberFormatChanged" />
              <toggleButton id="VisualTeX.WordVsto.NumberFormatHeading2Dot" label="按节编号（1.1.1）" tag="heading2-dot" getPressed="GetEquationNumberFormatPressed" onAction="OnEquationNumberFormatChanged" />
              <toggleButton id="VisualTeX.WordVsto.NumberFormatHeading2Dash" label="按节编号（1.1-1）" tag="heading2-dash" getPressed="GetEquationNumberFormatPressed" onAction="OnEquationNumberFormatChanged" />
              <toggleButton id="VisualTeX.WordVsto.NumberFormatCustom" getLabel="GetCustomNumberFormatLabel" tag="custom" getPressed="GetEquationNumberFormatPressed" onAction="OnCustomEquationNumberFormat" />
            </menu>
            <button id="VisualTeX.WordVsto.InsertReference" label="插入公式引用" screentip="引用带编号公式" supertip="分别从当前文档的 VisualTeX、Word OMML 或 MathType 带编号公式中选择目标；各格式沿用各自的原生编号与引用结构。" imageMso="HyperlinkInsert" onAction="OnInsertEquationReference" />
          </box>
          <menu id="VisualTeX.WordVsto.BatchNumbering" label="批量编号" size="large" screentip="为行间公式批量添加编号" supertip="按当前编号格式，为所选内容或全文中所有未编号的行间公式（VisualTeX OLE、Word OMML、MathType）添加各自原生的编号；已有编号保持不变并自动顺延，交叉引用同步更新，可一次 Ctrl+Z 撤销。" tag="updateNumbers" getImage="GetRibbonImage">
            <button id="VisualTeX.WordVsto.BatchNumberingSelection" label="为所选行间公式编号" onAction="OnNumberDisplayFormulasSelection" />
            <button id="VisualTeX.WordVsto.BatchNumberingDocument" label="为全文行间公式编号" onAction="OnNumberDisplayFormulasDocument" />
          </menu>
          <button id="VisualTeX.WordVsto.UpdateEquationFormat" label="更新公式格式" size="large" screentip="更新公式格式" supertip="把本文档中旧版 VisualTeX 写入的公式编号结构一次升级为当前格式（与 Mac 版相同），让所有 OMML 公式使用文档数学字体（OMML 字体选定的字体），并用当前设置的字体重绘字体与之不同的 VisualTeX 公式，编号、引用和字号不变。公式内容与类型不变。" tag="updateNumbers" getImage="GetRibbonImage" onAction="OnUpdateEquationFormat" />
          <button id="VisualTeX.WordVsto.BulkImport" label="批量导入" size="large" screentip="批量导入 LaTeX / Markdown" supertip="将 Markdown 或 LaTeX 文档解析为 Word 原生文字，以及可单独编辑和调整字号的行内/行间公式。" tag="batchImport" getImage="GetRibbonImage" onAction="OnBulkImport" />
        </group>
        <group id="VisualTeX.WordVsto.FormatConversionGroup" label="公式格式转换">
          <menu id="VisualTeX.WordVsto.ConvertFormulas" label="格式转换" size="large" screentip="公式格式转换" supertip="把范围内其他格式的公式（VisualTeX OLE、Word OMML、MathType）全部转为所选格式，已是该格式的公式不变。不同来源的同一公式转换结果相同；字号、编号与引用按当前文档设置重建，可撤销。" tag="batchImport" getImage="GetRibbonImage">
            <menuSeparator id="VisualTeX.WordVsto.ConvertSelectionHeader" title="所选公式" />
            <button id="VisualTeX.WordVsto.ConvertSelectionToOmml" label="转为 Word OMML" tag="wordOmml|selection" onAction="OnConvertFormulasTo" />
            <button id="VisualTeX.WordVsto.ConvertSelectionToMathType" label="转为 MathType" tag="mathTypeOle|selection" onAction="OnConvertFormulasTo" />
            <button id="VisualTeX.WordVsto.ConvertSelectionToVisualTeX" label="转为 VisualTeX OLE" tag="nativeOle|selection" onAction="OnConvertFormulasTo" />
            <menuSeparator id="VisualTeX.WordVsto.ConvertDocumentHeader" title="全文公式" />
            <button id="VisualTeX.WordVsto.ConvertDocumentToOmml" label="全部转为 Word OMML" tag="wordOmml|document" onAction="OnConvertFormulasTo" />
            <button id="VisualTeX.WordVsto.ConvertDocumentToMathType" label="全部转为 MathType" tag="mathTypeOle|document" onAction="OnConvertFormulasTo" />
            <button id="VisualTeX.WordVsto.ConvertDocumentToVisualTeX" label="全部转为 VisualTeX OLE" tag="nativeOle|document" onAction="OnConvertFormulasTo" />
          </menu>
        </group>
        <group id="VisualTeX.WordVsto.RedrawGroup" label="LaTeX 重绘">
          <menu id="VisualTeX.WordVsto.RedrawSelection" label="重绘所选" size="large" screentip="重绘所选公式或 LaTeX 代码" supertip="可将所选 LaTeX 代码原位重绘为 VisualTeX OLE、Word OMML 或 MathType，也可将这三种公式恢复为 LaTeX 代码。" tag="batchImport" getImage="GetRibbonImage">
            <button id="VisualTeX.WordVsto.RedrawSelectionOmml" label="LaTeX 重绘为 Word OMML" screentip="原位替换为 Word 原生公式" onAction="OnRedrawSelectionToOmml" />
            <button id="VisualTeX.WordVsto.RedrawSelectionOle" label="LaTeX 重绘为 VisualTeX OLE" screentip="原位替换为可双击编辑的 VisualTeX OLE" onAction="OnRedrawSelectionToOle" />
            <button id="VisualTeX.WordVsto.RedrawSelectionMathType" label="LaTeX 重绘为 MathType" screentip="原位替换为 MathType Equation.DSMT4 公式" onAction="OnRedrawSelectionToMathType" />
            <menuSeparator id="VisualTeX.WordVsto.RedrawSelectionSeparator" />
            <button id="VisualTeX.WordVsto.FormulasToLatexSelection" label="所选公式转为 LaTeX 代码" screentip="所选公式恢复为 LaTeX 代码" supertip="把所选范围中的公式（VisualTeX OLE、Word OMML、MathType 均可）原位恢复为 LaTeX 代码。" tag="selection" onAction="OnFormulasToLatex" />
          </menu>
          <menu id="VisualTeX.WordVsto.RedrawDocument" label="重绘全文" size="large" screentip="重绘全文公式或 LaTeX 代码" supertip="可将全文 LaTeX 代码原位重绘为 VisualTeX OLE、Word OMML 或 MathType，也可将全文这三种公式恢复为 LaTeX 代码；开始前会再次确认。" imageMso="RefreshAll">
            <button id="VisualTeX.WordVsto.RedrawDocumentOmml" label="全文 LaTeX 重绘为 Word OMML" onAction="OnRedrawDocumentToOmml" />
            <button id="VisualTeX.WordVsto.RedrawDocumentOle" label="全文 LaTeX 重绘为 VisualTeX OLE" onAction="OnRedrawDocumentToOle" />
            <button id="VisualTeX.WordVsto.RedrawDocumentMathType" label="全文 LaTeX 重绘为 MathType" onAction="OnRedrawDocumentToMathType" />
            <menuSeparator id="VisualTeX.WordVsto.RedrawDocumentSeparator" />
            <button id="VisualTeX.WordVsto.FormulasToLatexDocument" label="全文公式转为 LaTeX 代码" tag="document" onAction="OnFormulasToLatex" />
          </menu>
        </group>
        <group id="VisualTeX.WordVsto.FontSizeGroup" label="公式字号">
          <button id="VisualTeX.WordVsto.FontSizeDecrease" label="减小" imageMso="FontSizeDecrease" getEnabled="GetFormulaFontSizeEnabled" onAction="OnDecreaseFormulaFontSize" />
          <comboBox id="VisualTeX.WordVsto.FontSize" label="字号" sizeString="初号（42 磅）" getText="GetFormulaFontSizeText" getEnabled="GetFormulaFontSizeEnabled" onChange="OnFormulaFontSizeChanged">
            <item id="VisualTeX.WordVsto.FontSizeChu" label="初号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoChu" label="小初" />
            <item id="VisualTeX.WordVsto.FontSizeYi" label="一号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoYi" label="小一" />
            <item id="VisualTeX.WordVsto.FontSizeEr" label="二号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoEr" label="小二" />
            <item id="VisualTeX.WordVsto.FontSizeSan" label="三号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoSan" label="小三" />
            <item id="VisualTeX.WordVsto.FontSizeSi" label="四号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoSi" label="小四" />
            <item id="VisualTeX.WordVsto.FontSizeWu" label="五号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoWu" label="小五" />
            <item id="VisualTeX.WordVsto.FontSizeLiu" label="六号" />
            <item id="VisualTeX.WordVsto.FontSizeXiaoLiu" label="小六" />
            <item id="VisualTeX.WordVsto.FontSizeQi" label="七号" />
            <item id="VisualTeX.WordVsto.FontSizeBa" label="八号" />
            <item id="VisualTeX.WordVsto.FontSize8" label="8" />
            <item id="VisualTeX.WordVsto.FontSize9" label="9" />
            <item id="VisualTeX.WordVsto.FontSize10" label="10" />
            <item id="VisualTeX.WordVsto.FontSize10_5" label="10.5" />
            <item id="VisualTeX.WordVsto.FontSize11" label="11" />
            <item id="VisualTeX.WordVsto.FontSize12" label="12" />
            <item id="VisualTeX.WordVsto.FontSize14" label="14" />
            <item id="VisualTeX.WordVsto.FontSize16" label="16" />
            <item id="VisualTeX.WordVsto.FontSize18" label="18" />
            <item id="VisualTeX.WordVsto.FontSize20" label="20" />
            <item id="VisualTeX.WordVsto.FontSize24" label="24" />
            <item id="VisualTeX.WordVsto.FontSize28" label="28" />
            <item id="VisualTeX.WordVsto.FontSize36" label="36" />
            <item id="VisualTeX.WordVsto.FontSize48" label="48" />
            <item id="VisualTeX.WordVsto.FontSize72" label="72" />
          </comboBox>
          <button id="VisualTeX.WordVsto.FontSizeIncrease" label="增大" imageMso="FontSizeIncrease" getEnabled="GetFormulaFontSizeEnabled" onAction="OnIncreaseFormulaFontSize" />
          <comboBox id="VisualTeX.WordVsto.InlineFontSize" label="行内" sizeString="初号（42 磅）" screentip="行内公式字号" supertip="选择字号后，当前文档中所有行内公式立即改为这个字号，可撤销；之后插入的和 LaTeX 重绘、批量导入、格式转换生成的行内公式也使用这个字号。选“跟随正文”时，每个行内公式改为它旁边正文的字号，之后的新公式也跟随正文。" getText="GetFormulaKindFontSizeText" getEnabled="GetFormulaKindFontSizeEnabled" onChange="OnFormulaKindFontSizeChanged">
            <item id="VisualTeX.WordVsto.InlineFontSizeFollow" label="跟随正文" />
            <item id="VisualTeX.WordVsto.InlineFontSizeChu" label="初号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoChu" label="小初" />
            <item id="VisualTeX.WordVsto.InlineFontSizeYi" label="一号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoYi" label="小一" />
            <item id="VisualTeX.WordVsto.InlineFontSizeEr" label="二号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoEr" label="小二" />
            <item id="VisualTeX.WordVsto.InlineFontSizeSan" label="三号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoSan" label="小三" />
            <item id="VisualTeX.WordVsto.InlineFontSizeSi" label="四号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoSi" label="小四" />
            <item id="VisualTeX.WordVsto.InlineFontSizeWu" label="五号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoWu" label="小五" />
            <item id="VisualTeX.WordVsto.InlineFontSizeLiu" label="六号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeXiaoLiu" label="小六" />
            <item id="VisualTeX.WordVsto.InlineFontSizeQi" label="七号" />
            <item id="VisualTeX.WordVsto.InlineFontSizeBa" label="八号" />
            <item id="VisualTeX.WordVsto.InlineFontSize8" label="8" />
            <item id="VisualTeX.WordVsto.InlineFontSize9" label="9" />
            <item id="VisualTeX.WordVsto.InlineFontSize10" label="10" />
            <item id="VisualTeX.WordVsto.InlineFontSize10_5" label="10.5" />
            <item id="VisualTeX.WordVsto.InlineFontSize11" label="11" />
            <item id="VisualTeX.WordVsto.InlineFontSize12" label="12" />
            <item id="VisualTeX.WordVsto.InlineFontSize14" label="14" />
            <item id="VisualTeX.WordVsto.InlineFontSize16" label="16" />
            <item id="VisualTeX.WordVsto.InlineFontSize18" label="18" />
            <item id="VisualTeX.WordVsto.InlineFontSize20" label="20" />
            <item id="VisualTeX.WordVsto.InlineFontSize24" label="24" />
            <item id="VisualTeX.WordVsto.InlineFontSize28" label="28" />
            <item id="VisualTeX.WordVsto.InlineFontSize36" label="36" />
            <item id="VisualTeX.WordVsto.InlineFontSize48" label="48" />
            <item id="VisualTeX.WordVsto.InlineFontSize72" label="72" />
          </comboBox>
          <comboBox id="VisualTeX.WordVsto.DisplayFontSize" label="行间" sizeString="初号（42 磅）" screentip="行间公式字号" supertip="选择字号后，当前文档中所有行间公式（含编号公式，编号与公式同字号）立即改为这个字号，可撤销；之后插入的和 LaTeX 重绘、批量导入、格式转换生成的行间公式也使用这个字号。选“跟随正文”时，每个行间公式改为它前面正文的字号，之后的新公式也跟随正文。" getText="GetFormulaKindFontSizeText" getEnabled="GetFormulaKindFontSizeEnabled" onChange="OnFormulaKindFontSizeChanged">
            <item id="VisualTeX.WordVsto.DisplayFontSizeFollow" label="跟随正文" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeChu" label="初号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoChu" label="小初" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeYi" label="一号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoYi" label="小一" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeEr" label="二号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoEr" label="小二" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeSan" label="三号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoSan" label="小三" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeSi" label="四号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoSi" label="小四" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeWu" label="五号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoWu" label="小五" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeLiu" label="六号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeXiaoLiu" label="小六" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeQi" label="七号" />
            <item id="VisualTeX.WordVsto.DisplayFontSizeBa" label="八号" />
            <item id="VisualTeX.WordVsto.DisplayFontSize8" label="8" />
            <item id="VisualTeX.WordVsto.DisplayFontSize9" label="9" />
            <item id="VisualTeX.WordVsto.DisplayFontSize10" label="10" />
            <item id="VisualTeX.WordVsto.DisplayFontSize10_5" label="10.5" />
            <item id="VisualTeX.WordVsto.DisplayFontSize11" label="11" />
            <item id="VisualTeX.WordVsto.DisplayFontSize12" label="12" />
            <item id="VisualTeX.WordVsto.DisplayFontSize14" label="14" />
            <item id="VisualTeX.WordVsto.DisplayFontSize16" label="16" />
            <item id="VisualTeX.WordVsto.DisplayFontSize18" label="18" />
            <item id="VisualTeX.WordVsto.DisplayFontSize20" label="20" />
            <item id="VisualTeX.WordVsto.DisplayFontSize24" label="24" />
            <item id="VisualTeX.WordVsto.DisplayFontSize28" label="28" />
            <item id="VisualTeX.WordVsto.DisplayFontSize36" label="36" />
            <item id="VisualTeX.WordVsto.DisplayFontSize48" label="48" />
            <item id="VisualTeX.WordVsto.DisplayFontSize72" label="72" />
          </comboBox>
          <menu id="VisualTeX.WordVsto.OmmlMathFont" label="OMML 字体" imageMso="FontDialog" tag="menu" screentip="OMML 公式字体" supertip="Word 原生公式（OMML）使用的数学字体。选定字体后，VisualTeX 写入 OMML 前先把它设为文档数学字体，并立即统一当前文档已有公式的字体；“更新公式格式”也会统一。WPS 没有文档数学字体：所选字体用于 VisualTeX 插入或编辑的公式。" getEnabled="GetOmmlMathFontEnabled">
            <toggleButton id="VisualTeX.WordVsto.OmmlMathFontFollow" label="跟随文档（不更改）" tag="follow" screentip="跟随文档" supertip="不更改文档的数学字体（默认）。" getEnabled="GetOmmlMathFontEnabled" getPressed="GetOmmlMathFontPressed" onAction="OnOmmlMathFontChanged" />
            <toggleButton id="VisualTeX.WordVsto.OmmlMathFontCambria" label="Cambria Math" tag="cambria" screentip="Cambria Math" supertip="Word 默认的数学字体。" getEnabled="GetOmmlMathFontEnabled" getPressed="GetOmmlMathFontPressed" onAction="OnOmmlMathFontChanged" />
            <toggleButton id="VisualTeX.WordVsto.OmmlMathFontStix" getLabel="GetOmmlMathFontLabel" tag="stix" screentip="STIX Two Math（内置）" supertip="VisualTeX 自带的 STIX Two Math（官方 TrueType 版，Times 风格，另存为 PDF 时可嵌入）。" getEnabled="GetOmmlMathFontEnabled" getPressed="GetOmmlMathFontPressed" onAction="OnOmmlMathFontChanged" />
            <toggleButton id="VisualTeX.WordVsto.OmmlMathFontTermes" getLabel="GetOmmlMathFontLabel" tag="termes" screentip="TeX Gyre Termes Math（内置）" supertip="VisualTeX 自带的 TeX Gyre Termes Math（Times 风格，接近 LaTeX 的 newtxmath；TrueType 版，另存为 PDF 时可嵌入）。" getEnabled="GetOmmlMathFontEnabled" getPressed="GetOmmlMathFontPressed" onAction="OnOmmlMathFontChanged" />
            <toggleButton id="VisualTeX.WordVsto.OmmlMathFontLatinModern" getLabel="GetOmmlMathFontLabel" tag="latin-modern" screentip="Latin Modern Math（内置）" supertip="VisualTeX 自带的 Latin Modern Math（TrueType 版，另存为 PDF 时可嵌入）。" getEnabled="GetOmmlMathFontEnabled" getPressed="GetOmmlMathFontPressed" onAction="OnOmmlMathFontChanged" />
          </menu>
          <menu id="VisualTeX.WordVsto.ResetFormulaScale" label="恢复原始比例" size="large" screentip="恢复公式原始比例" supertip="检查并把被手动拉伸或缩放变形的 MathType / VisualTeX OLE 公式还原为 100% 原始排版比例并重新对齐基线；公式内容、字号、编号与交叉引用保持不变，可撤销。" tag="resetScale" getImage="GetRibbonImage" getEnabled="GetFormulaKindFontSizeEnabled">
            <button id="VisualTeX.WordVsto.ResetFormulaScaleSelection" label="还原所选公式为原始比例" onAction="OnResetFormulaScaleSelection" />
            <menuSeparator id="VisualTeX.WordVsto.ResetFormulaScaleSeparator" />
            <button id="VisualTeX.WordVsto.ResetFormulaScaleDocument" label="检查全文并还原为原始比例" onAction="OnResetFormulaScaleDocument" />
          </menu>
        </group>
        <group id="VisualTeX.WordVsto.CompatibilityRepairGroup" label="兼容修复">
          <button id="VisualTeX.WordVsto.RepairDisplayFormulas" label="修复行间公式" size="large" screentip="修复行间公式" tag="repairDisplay" getImage="GetRibbonImage" onAction="OnRepairDisplayFormulas" />
          <button id="VisualTeX.WordVsto.RepairInlineBaselines" label="修复公式偏移" size="large" screentip="扫描并修复行内公式垂直偏移" supertip="扫描全文中的 MathType / VisualTeX 行内 OLE；VisualTeX 公式优先按自身保存的渲染基线校准，MathType 公式按文档稳定基线检测上浮或下沉。确认后仅修复垂直偏移，不修改公式内容、字号、编号或引用。" tag="repairBaseline" getImage="GetRibbonImage" onAction="OnRepairInlineFormulaBaselines" />
          <button id="VisualTeX.WordVsto.RepairMathTypeDisplays" label="修复公式显示" size="large" screentip="用 MathType 自身排版重新生成公式图像" supertip="扫描全文 MathType 公式，用 VisualTeX 内置的 MathType 排版服务按公式原有数据重新生成显示图像，修复缺少 MathType 字体时生成的错误符号。只替换显示图像并按 MathType 基线重新对齐，公式数据、编号和引用保持不变。" tag="repairBaseline" getImage="GetRibbonImage" onAction="OnRepairMathTypeDisplays" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
""";

    private sealed class NumberedHostDeleteViewState
    {
        internal WordFormulaService.NumberedHostDeleteGuard Guard { get; set; } = null!;
        internal int VerticalPercentScrolled { get; set; }
        internal int HorizontalPercentScrolled { get; set; }
    }

    private Application? _application;
    private WordFormulaService? _formulaService;
    private OfficeUiDispatcher? _dispatcher;
    // Created off Word's UI thread: loading the HTTP stack and the companion
    // configuration was ~0.3 s of the add-in's start, which WPS holds against it.
    private Task<VisualTeXSessionClient>? _sessionClientTask;
    private OfficeAutomationAgent? _automationAgent;
    private WordDoubleClickHook? _doubleClickHook;
    private WordCopyPasteHook? _copyPasteHook;
    private OfficeFormulaShortcutKeyboardHook? _keyboardHook;
    private readonly HashSet<OfficeFormulaShortcut> _reportedShortcutConflicts = new();
    private WordDeleteKeyHook? _deleteKeyHook;
    private readonly object _copyPasteGate = new();
    private WordFormulaService.WordFormulaCopySnapshot? _formulaCopySnapshot;
    private uint _formulaCopyClipboardSequence;
    private int _copyPasteRepairGeneration;
    private int _copyPasteWatchGeneration;
    private int _copyPasteSelectionRepairPending;
    private long _lastSuccessfulPasteRepairStartedAt;
    private long _lastSuccessfulPasteRepairCompletedAt;
    private UndoRecord? _activePasteUndoRecord;
    private WordFormulaService.WordFormulaCopySnapshot? _activePasteUndoSnapshot;
    private int _activePasteUndoGeneration;
    private NumberedHostDeleteViewState? _numberedHostDeleteViewState;
    private static readonly object BulkAcceptanceLogGate = new();
    private readonly SemaphoreSlim _operationGate = new(1, 1);
    private readonly object _activeSessionOperationGate = new();
    private readonly object _nativeOleTargetGate = new();
    private readonly object _mouseDoubleClickGate = new();
    private CancellationTokenSource? _lifetime;
    private string _lastDoubleClickIdentity = string.Empty;
    private DateTimeOffset _lastDoubleClickAt;
    private string? _activeSessionId;
    private CancellationTokenSource? _activeSessionCancellation;
    private bool _nativeOleTargetActive;
    private bool _nativeOleTargetIsMathType;
    private int _nativeOleTargetLeft;
    private int _nativeOleTargetTop;
    private int _nativeOleTargetRight;
    private int _nativeOleTargetBottom;
    private int _nativeOleTargetRangeStart = -1;
    private int _nativeOleTargetRangeEnd = -1;
    private int _pendingNativeMathTypeRangeStart = -1;
    private int _pendingNativeMathTypeRangeEnd = -1;
    private int _claimedNativeMathTypeRangeStart = -1;
    private int _claimedNativeMathTypeRangeEnd = -1;
    private DateTimeOffset _claimedNativeMathTypeAt;
    private bool _mouseDoubleClickPointActive;
    private int _mouseDoubleClickX;
    private int _mouseDoubleClickY;
    private DateTimeOffset _mouseDoubleClickAt;
    private int _formulaFontInvalidationPending;
    private double _cachedSelectedFormulaFontSize = double.NaN;
    private string? _cachedEquationNumberFormatId;
    private int _lastFormulaRibbonOwnerStart = int.MinValue;
    private int _lastFormulaRibbonOwnerEnd = int.MinValue;
    private int _normalizingTypingCaret;
    private int _typingCaretNormalizationPending;
    private int _typingCaretNormalizationGeneration;
    private int _formulaFormatMutationDepth;
    private int _formulaFontReadsDeferredDuringMutation;
    private bool _acceptanceSelectionDiagnostics;
    private int _acceptanceSelectionChangeCount;
    private int _acceptanceFormulaStateReadCount;
    private int _acceptanceDeferredCaretPassCount;
    private int _acceptanceEquationFormatReadCount;
    private object? _ribbonUi;
    private Office.COMAddIn? _comAddIn;

    // No ribbon in a host the user did not install the add-in for (OfficeHostSelection).
    public string GetCustomUI(string ribbonId)
    {
        var startup = new OfficeHostSelection.StartupSteps();
        // WPS Writer gets Word's tab laid out for WPS (WordRibbonWps.cs).
        var ribbon = !OfficeHostSelection.IsCurrentHostEnabled()
            ? string.Empty
            : OfficeHostEnvironment.IsWps
                ? BuildWpsRibbonXml(OfficePluginLanguage.IsEnglish)
                : OfficePluginLanguage.IsEnglish ? RibbonXmlEnglish : RibbonXml;
        startup.Mark("ribbonXml");
        startup.Record(OfficeHostEnvironment.IsWps ? "WpsWriterRibbon" : "WordRibbon");
        return ribbon;
    }

    public void OnConnection(
        object application,
        ext_ConnectMode connectMode,
        object addInInstance,
        ref Array custom)
    {
        WordInlineObjectGeometry.Diagnostics = WordDoubleClickHook.TraceMessage;
        // Real VSTO-flow acceptances host the current source assembly manually
        // while Word may also auto-load the installed COM add-in into the same
        // application. Keep that installed instance inert only in acceptance so
        // one physical double-click cannot be handled by two event subscribers.
        // Production Word startup never sets this environment variable.
        if (addInInstance is Office.COMAddIn
            && string.Equals(
                Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                "1",
                StringComparison.Ordinal))
        {
            WordDoubleClickHook.TraceMessage(
                "installed-addin-suppressed-for-manual-acceptance");
            return;
        }
        var startup = new OfficeHostSelection.StartupSteps();
        var hostName = OfficeHostEnvironment.IsWps ? "WpsWriter" : "Word";
        OfficeHostSelection.RecordLoad(hostName);
        startup.Mark("recordLoad");
        // Microsoft Office or WPS left out at installation: stay inert in this host.
        if (!OfficeHostSelection.IsCurrentHostEnabled())
        {
            WordDoubleClickHook.TraceMessage("addin-disabled-for-host");
            return;
        }

        _application = (Application)application;
        var loadedAssembly = typeof(ThisAddIn).Assembly;
        WordDoubleClickHook.TraceMessage(
            $"word-addin-loaded pid={Process.GetCurrentProcess().Id} assembly={loadedAssembly.Location} mvid={loadedAssembly.ManifestModule.ModuleVersionId}");
        _comAddIn = addInInstance as Office.COMAddIn;
        if (_comAddIn is not null)
        {
            try { _comAddIn.Object = this; } catch { }
        }
        startup.Mark("addInObject");
        var officeMathFontReady = WordOfficeMathFontLoader.TryEnsureLoaded(
            out var officeMathFontError);
        startup.Mark("mathFont");
        _formulaService = new WordFormulaService(_application);
        startup.Mark("formulaService");
        WordOmmlMathFontSetting.Install();
        startup.Mark("ommlMathFontSetting");
        _dispatcher = new OfficeUiDispatcher();
        WpsOleDisplayRefresh.Attach(_application, _dispatcher.Post);
        startup.Mark("dispatcher");
        _acceptanceSelectionDiagnostics = string.Equals(
            Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
            "1",
            StringComparison.Ordinal);
        _lifetime = new CancellationTokenSource();
        var lifetime = _lifetime.Token;
        // Agent access (docs/office-mcp): the add-in polls the companion for read commands.
        var dispatcher = _dispatcher;
        var automationHost = new WordAutomationHost(_application, _formulaService, ExecuteAutomationWrite);
        _sessionClientTask = Task.Run(() => new VisualTeXSessionClient());
        _ = _sessionClientTask.ContinueWith(task =>
        {
            if (task.Status != TaskStatus.RanToCompletion || lifetime.IsCancellationRequested) return;
            _ = PrewarmCompanionAsync(task.Result, lifetime);
            var agent = new OfficeAutomationAgent(
                task.Result,
                automationHost,
                operation => dispatcher.InvokeAsync(operation),
                WordDoubleClickHook.TraceMessage);
            _automationAgent = agent;
            agent.Start();
            if (lifetime.IsCancellationRequested) try { agent.Dispose(); } catch { }
        }, TaskScheduler.Default);
        startup.Mark("sessionClient");
        _application.WindowBeforeDoubleClick += OnWindowBeforeDoubleClick;
        _application.WindowSelectionChange += OnWindowSelectionChange;
        _application.WindowActivate += OnWindowActivate;
        _application.DocumentOpen += OnDocumentOpen;
        _application.DocumentBeforeSave += OnDocumentBeforeSave;
        startup.Mark("events");
        // One read of the window for every hook: WPS answers ActiveWindow slowly
        // while it is still starting; one read per hook cost ~0.4 s there.
        int? ownerHwnd = null;
        Window? ownerWindow = null;
        try
        {
            ownerWindow = _application.ActiveWindow;
            if (ownerWindow is not null) ownerHwnd = ownerWindow.Hwnd;
        }
        catch { }
        finally { ReleaseComObject(ownerWindow); }
        startup.Mark("activeWindow");
        string? doubleClickError = null;
        try
        {
            _doubleClickHook = new WordDoubleClickHook(
                ShouldInterceptNativeOleDoubleClick,
                OnNativeWordDoubleClick);
            if (ownerHwnd is int hwnd) _doubleClickHook.BindOwnerWindow(hwnd);
            _doubleClickHook.Start();
        }
        catch (Exception error)
        {
            try { _doubleClickHook?.Dispose(); } catch { }
            _doubleClickHook = null;
            doubleClickError = error.Message;
        }
        startup.Mark("doubleClickHook");
        try
        {
            _copyPasteHook = new WordCopyPasteHook(OnWordClipboardGesture);
            if (ownerHwnd is int hwnd) _copyPasteHook.BindOwnerWindow(hwnd);
            _copyPasteHook.Start();
        }
        catch (Exception error)
        {
            try { _copyPasteHook?.Dispose(); } catch { }
            _copyPasteHook = null;
            WordDoubleClickHook.TraceMessage(
                $"copy-paste-hook-start-failed {error.GetType().Name}: {error.Message}");
        }
        startup.Mark("copyPasteHook");
        try
        {
            _keyboardHook = new OfficeFormulaShortcutKeyboardHook(
                OfficeHostEnvironment.IsWps ? OfficeFormulaShortcutHost.WpsWriter : OfficeFormulaShortcutHost.Word,
                OnWordFormulaShortcut,
                OnWordPasteKeyGesture,
                WordDoubleClickHook.TraceMessage);
            if (ownerHwnd is int hwnd) _keyboardHook.BindOwnerWindow(hwnd);
            _keyboardHook.Start();
        }
        catch (Exception error)
        {
            try { _keyboardHook?.Dispose(); } catch { }
            _keyboardHook = null;
            WordDoubleClickHook.TraceMessage(
                $"paste-key-hook-start-failed {error.GetType().Name}: {error.Message}");
        }
        startup.Mark("keyboardHook");
        try
        {
            _deleteKeyHook = new WordDeleteKeyHook(OnWordDeleteKeyGesture);
            if (ownerHwnd is int hwnd) _deleteKeyHook.BindOwnerWindow(hwnd);
            _deleteKeyHook.Start();
        }
        catch (Exception error)
        {
            try { _deleteKeyHook?.Dispose(); } catch { }
            _deleteKeyHook = null;
            WordDoubleClickHook.TraceMessage(
                $"delete-key-hook-start-failed {error.GetType().Name}: {error.Message}");
        }
        startup.Mark("deleteKeyHook");
        SetStatus(!officeMathFontReady
            ? $"VisualTeX 已就绪，但 Word 数学字体不可用：{officeMathFontError}"
            : doubleClickError is null
                ? "VisualTeX Word VSTO 已就绪。"
                : $"VisualTeX 已就绪，但 OLE 双击监听不可用：{doubleClickError}");
        startup.Mark("status");
        startup.Record(hostName);
    }

    public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) => Dispose();
    public void OnAddInsUpdate(ref Array custom) { }
    public void OnStartupComplete(ref Array custom) { }
    public void OnBeginShutdown(ref Array custom) => Dispose();

    public void OnRibbonLoad(object ribbonUi)
    {
        _ribbonUi = ribbonUi;
        Volatile.Write(ref _cachedSelectedFormulaFontSize, double.NaN);
        _cachedEquationNumberFormatId = null;
        InvalidateFormulaFontControls();
        InvalidateEquationNumberFormatControls();
    }
    public object? GetRibbonImage(Office.IRibbonControl control) =>
        RibbonIconProvider.GetImage(control?.Tag);
    public string GetFormulaFontSizeText(Office.IRibbonControl control)
    {
        try
        {
            var size = GetCachedSelectedFormulaFontSize();
            return size.HasValue
                ? FormulaFontSize.FormatDisplay(size.Value, OfficePluginLanguage.IsEnglish)
                : string.Empty;
        }
        catch { return string.Empty; }
    }
    public bool GetFormulaFontSizeEnabled(Office.IRibbonControl control)
    {
        if (Volatile.Read(ref _formulaFormatMutationDepth) > 0) return false;
        try
        {
            // A selected OLE is an inspection candidate even when its host
            // identity is unavailable. Only the explicit command may read and
            // validate its MTEF; enabling this control does not claim the OLE.
            return GetCachedSelectedFormulaFontSize().HasValue
                || _formulaService?.IsSelectedOleFormulaCommandCandidate() == true;
        }
        catch { return false; }
    }
    public void OnFormulaFontSizeChanged(Office.IRibbonControl control, string value) =>
        ApplyFormulaFontSize(ParseFontSize(value));
    public void OnDecreaseFormulaFontSize(object control)
    {
        try
        {
            var current = _formulaService?.ReadSelectedFormulaFontSizeForCommand()
                ?? throw new InvalidOperationException(T("请先选择一个公式。", "Select a formula first."));
            ApplyFormulaFontSize(FormulaFontSize.PreviousPreset(current));
        }
        catch (Exception error)
        {
            SetStatus(OfficePluginLanguage.FormatOperationError(
                error,
                "无法设置公式字号",
                "Unable to set formula font size"));
        }
    }
    public void OnIncreaseFormulaFontSize(object control)
    {
        try
        {
            var current = _formulaService?.ReadSelectedFormulaFontSizeForCommand()
                ?? throw new InvalidOperationException(T("请先选择一个公式。", "Select a formula first."));
            ApplyFormulaFontSize(FormulaFontSize.NextPreset(current));
        }
        catch (Exception error)
        {
            SetStatus(OfficePluginLanguage.FormatOperationError(
                error,
                "无法设置公式字号",
                "Unable to set formula font size"));
        }
    }
    public void OnInsertInline(object control) =>
        BeginSession("create", "inline", null);
    public void OnInsertDisplay(object control) =>
        BeginSession("create", "block", null);
    public void OnInsertInlineOmml(object control) =>
        BeginSession("create", "inline", FormulaOleContract.WordOmmlMode);
    public void OnInsertDisplayOmml(object control) =>
        BeginSession("create", "block", FormulaOleContract.WordOmmlMode);
    private bool OnWordFormulaShortcut(OfficeFormulaShortcut shortcut,
        OfficeFormulaShortcut? previous, OfficeFormulaShortcutCommand command)
    {
        if (!WordFormulaShortcutPolicy.CanExecute(_application, shortcut, previous, out var conflict))
        {
            if (conflict.HasValue) ReportWordShortcutConflict(conflict.Value);
            return false;
        }
        // The record lists Word's conflicts for the Word settings; WPS Writer has its own.
        if (!OfficeHostEnvironment.IsWps) WordShortcutConflictRecord.Clear(shortcut);
        return BeginSession("create",
            command.Kind == OfficeFormulaShortcutKind.Inline ? "inline" : "block",
            command.Format == OfficeFormulaShortcutFormat.Omml
                ? FormulaOleContract.WordOmmlMode : null);
    }

    // Runs inside the keyboard hook: record for the settings page, and explain
    // once per chord in this Word session through the (posted) status bar.
    private void ReportWordShortcutConflict(WordShortcutConflict conflict)
    {
        var wps = OfficeHostEnvironment.IsWps;
        if (!wps) WordShortcutConflictRecord.Write(conflict);
        lock (_reportedShortcutConflicts)
        {
            if (!_reportedShortcutConflicts.Add(conflict.Shortcut)) return;
        }
        var chord = conflict.Shortcut.Format();
        var name = conflict.Command;
        if (wps)
        {
            SetStatus(T(
                $"VisualTeX：{chord} 已被 WPS 文字的「{name}」占用，已交给 WPS 处理。请在 VisualTeX 设置的 WPS 文字快捷键里换一个未占用的组合。",
                $"VisualTeX: {chord} is used by the WPS Writer command “{name}”, so WPS handled it. Choose an unused shortcut for WPS Writer in VisualTeX settings."));
            return;
        }
        var owner = conflict.Category switch
        {
            WdKeyCategory.wdKeyCategoryDisable => T("Word（此键在 Word 中被设为禁用）", "Word (the key is disabled in Word)"),
            WdKeyCategory.wdKeyCategoryPrefix => T("Word 两段式快捷键的第一段", "the first stroke of a Word key sequence"),
            WdKeyCategory.wdKeyCategoryMacro => T($"Word 宏「{name}」", $"the Word macro “{name}”"),
            WdKeyCategory.wdKeyCategoryFont => T($"Word 字体「{name}」", $"the Word font “{name}”"),
            WdKeyCategory.wdKeyCategoryStyle => T($"Word 样式「{name}」", $"the Word style “{name}”"),
            WdKeyCategory.wdKeyCategoryAutoText => T($"Word 自动图文集「{name}」", $"the Word AutoText “{name}”"),
            WdKeyCategory.wdKeyCategorySymbol => T($"Word 插入符号「{name}」", $"the Word symbol “{name}”"),
            _ => string.IsNullOrWhiteSpace(name)
                ? T("Word 命令", "a Word command")
                : T($"Word 命令「{name}」", $"the Word command “{name}”"),
        };
        SetStatus(T(
            $"VisualTeX：{chord} 已被 {owner}占用，已交给 Word 处理。请在 VisualTeX 设置里换一个未占用的快捷键。",
            $"VisualTeX: {chord} is used by {owner}, so Word handled it. Choose an unused shortcut in VisualTeX settings."));
    }
    public void OnEditSelected(object control) => BeginSession("edit", null, null);
    public void OnConvertSelected(object control) =>
        BeginSession(
            "edit",
            null,
            FormulaOleContract.NativeOleMode,
            conversionOnly: true);
    public void OnConvertSelectedToOmml(object control) =>
        BeginSession(
            "edit",
            null,
            FormulaOleContract.WordOmmlMode,
            conversionOnly: true);
    public void OnUpdateEquationNumbers(object control) => _ = UpdateEquationNumbersAsync();
    public void OnUpdateEquationFormat(object control) => _ = UpdateEquationFormatAsync();
    public void OnRepairInlineFormulaBaselines(object control) => _ = RepairInlineFormulaBaselinesAsync();
    public void OnRepairDisplayFormulas(object control) => _ = RepairDisplayFormulasAsync();
    public void OnRepairMathTypeDisplays(object control) => _ = RepairMathTypeDisplaysAsync();
    public bool GetEquationNumberFormatPressed(Office.IRibbonControl control)
    {
        try
        {
            var current = _cachedEquationNumberFormatId;
            if (string.IsNullOrWhiteSpace(current))
            {
                if (_acceptanceSelectionDiagnostics)
                    Interlocked.Increment(ref _acceptanceEquationFormatReadCount);
                current = _formulaService?.GetEquationNumberFormatId()
                    ?? EquationNumberFormat.ContinuousId;
                _cachedEquationNumberFormatId = current;
            }
            if (string.Equals(control?.Tag, "custom", StringComparison.Ordinal))
                return current.StartsWith(EquationNumberFormat.CustomPrefix, StringComparison.Ordinal);
            return string.Equals(current, control?.Tag, StringComparison.Ordinal);
        }
        catch { return false; }
    }

    // "Custom...", or "Custom (（1-1）)..." while the document has a custom format.
    public string GetCustomNumberFormatLabel(Office.IRibbonControl control)
    {
        try
        {
            var current = _cachedEquationNumberFormatId ?? _formulaService?.GetEquationNumberFormatId();
            var format = EquationNumberFormat.Resolve(current);
            if (format.IsCustom)
                return OfficePluginLanguage.Text("自定义（", "Custom (") + format.Pattern.Format(1, 1, 1)
                    + OfficePluginLanguage.Text("）…", ")…");
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        return OfficePluginLanguage.Text("自定义…", "Custom…");
    }

    // The custom format box, opened with the document's format as MathType writes it; OK sets the format typed.
    public void OnCustomEquationNumberFormat(Office.IRibbonControl control, bool pressed)
    {
        string? chosen = null;
        try
        {
            var current = _formulaService?.GetEquationNumberFormatId();
            using var dialog = new CustomNumberFormatDialog(EquationNumberFormat.Resolve(current).Pattern.Text);
            Window? window = null;
            System.Windows.Forms.DialogResult result;
            try
            {
                window = _application?.ActiveWindow;
                result = window is null
                    ? dialog.ShowDialog()
                    : dialog.ShowDialog(new NativeWindowOwner(new IntPtr(window.Hwnd)));
            }
            catch (COMException)
            {
                result = dialog.ShowDialog();
            }
            finally { ReleaseComObject(window); }
            if (result == System.Windows.Forms.DialogResult.OK) chosen = dialog.Format;
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        InvalidateEquationNumberFormatControls();
        if (chosen is not null)
            _ = SetEquationNumberFormatAsync(EquationNumberFormat.CustomPrefix + chosen);
    }

    public void OnEquationNumberFormatChanged(
        Office.IRibbonControl control,
        bool pressed)
    {
        if (!pressed)
        {
            InvalidateEquationNumberFormatControls();
            return;
        }
        _ = SetEquationNumberFormatAsync(control?.Tag);
    }

    // OMML Font menu: a per-user choice (HKCU). Not "follow": every OMML write
    // makes the font the document math font (WordOmmlMathFontPolicy.ForWrite).
    private static readonly string[] OmmlMathFontControlIds =
    {
        "VisualTeX.WordVsto.OmmlMathFont",
        "VisualTeX.WordVsto.OmmlMathFontFollow",
        "VisualTeX.WordVsto.OmmlMathFontCambria",
        "VisualTeX.WordVsto.OmmlMathFontStix",
        "VisualTeX.WordVsto.OmmlMathFontTermes",
        "VisualTeX.WordVsto.OmmlMathFontLatinModern",
    };

    public bool GetOmmlMathFontPressed(Office.IRibbonControl control)
    {
        try
        {
            return string.Equals(
                WordOmmlMathFontPolicy.Id(WordOmmlMathFontSetting.EffectiveChoice),
                control?.Tag,
                StringComparison.Ordinal);
        }
        catch { return false; }
    }

    public bool GetOmmlMathFontEnabled(Office.IRibbonControl control)
    {
        var tag = control?.Tag;
        if (string.IsNullOrEmpty(tag) || tag == "menu") return true;
        try { return WordOmmlMathFontSetting.IsAvailable(WordOmmlMathFontPolicy.Parse(tag)); }
        catch { return false; }
    }

    public string GetOmmlMathFontLabel(Office.IRibbonControl control)
    {
        var choice = WordOmmlMathFontPolicy.Parse(control?.Tag);
        var available = true;
        try { available = WordOmmlMathFontSetting.IsAvailable(choice); } catch { available = false; }
        return choice switch
        {
            OmmlMathFontChoice.StixTwoMath => available
                ? T("STIX Two Math（内置）", "STIX Two Math (bundled)")
                : T("STIX Two Math（内置字体未加载）", "STIX Two Math (bundled font not loaded)"),
            OmmlMathFontChoice.TexGyreTermesMath => available
                ? T("TeX Gyre Termes Math（内置）", "TeX Gyre Termes Math (bundled)")
                : T("TeX Gyre Termes Math（内置字体未加载）", "TeX Gyre Termes Math (bundled font not loaded)"),
            OmmlMathFontChoice.LatinModernMath => available
                ? T("Latin Modern Math（内置）", "Latin Modern Math (bundled)")
                : T("Latin Modern Math（内置字体未加载）", "Latin Modern Math (bundled font not loaded)"),
            OmmlMathFontChoice.CambriaMath => "Cambria Math",
            _ => T("跟随文档（不更改）", "Follow Document (No Change)"),
        };
    }

    public void OnOmmlMathFontChanged(Office.IRibbonControl control, bool pressed)
    {
        // Clicking the selected item again re-applies it (to another document, say).
        _ = pressed;
        ApplyOmmlMathFontChoice(WordOmmlMathFontPolicy.Parse(control?.Tag));
    }

    /// <summary>
    /// WPS's tab shows the OMML font as a drop-down with the current font in its box (like WPS's own font box),
    /// in the order of Word's menu.
    /// </summary>
    private static readonly OmmlMathFontChoice[] OmmlMathFontListOrder =
    {
        OmmlMathFontChoice.FollowDocument,
        OmmlMathFontChoice.CambriaMath,
        OmmlMathFontChoice.StixTwoMath,
        OmmlMathFontChoice.TexGyreTermesMath,
        OmmlMathFontChoice.LatinModernMath,
    };

    public int GetOmmlMathFontItemCount(Office.IRibbonControl control) => OmmlMathFontListOrder.Length;

    public string GetOmmlMathFontItemLabel(Office.IRibbonControl control, int index)
    {
        if (index < 0 || index >= OmmlMathFontListOrder.Length) return string.Empty;
        // The names of Word's menu, without its "bundled" note (the box shows the current one).
        var choice = OmmlMathFontListOrder[index];
        var name = choice switch
        {
            OmmlMathFontChoice.CambriaMath => "Cambria Math",
            OmmlMathFontChoice.StixTwoMath => "STIX Two Math",
            OmmlMathFontChoice.TexGyreTermesMath => "TeX Gyre Termes Math",
            OmmlMathFontChoice.LatinModernMath => "Latin Modern Math",
            _ => T("跟随文档", "Follow Document"),
        };
        if (choice == OmmlMathFontChoice.FollowDocument) return name;
        var available = true;
        try { available = WordOmmlMathFontSetting.IsAvailable(choice); } catch { available = false; }
        return available ? name : name + T("（未加载）", " (not loaded)");
    }

    public int GetOmmlMathFontSelectedIndex(Office.IRibbonControl control)
    {
        try { return Math.Max(0, Array.IndexOf(OmmlMathFontListOrder, WordOmmlMathFontSetting.EffectiveChoice)); }
        catch { return 0; }
    }

    public void OnOmmlMathFontSelected(Office.IRibbonControl control, string selectedId, int selectedIndex)
    {
        _ = selectedId;
        if (selectedIndex < 0 || selectedIndex >= OmmlMathFontListOrder.Length) return;
        ApplyOmmlMathFontChoice(OmmlMathFontListOrder[selectedIndex]);
    }

    private void ApplyOmmlMathFontChoice(OmmlMathFontChoice choice)
    {
        WordOmmlMathFontSetting.RefreshAvailability();
        // WPS's tab calls the setting "WPS 公式字体" (WordRibbonWps.cs).
        var setting = OfficeHostEnvironment.IsWps ? T("WPS 公式字体", "WPS equation font") : T("OMML 字体", "OMML font");
        if (!WordOmmlMathFontSetting.IsAvailable(choice))
        {
            var family = WordOmmlMathFontPolicy.FontFamily(choice) ?? string.Empty;
            SetStatus(T(
                $"{setting}：{family} 不可用（字体未安装；重新安装 VisualTeX 的 Office 集成可恢复），未更改设置。",
                $"{setting}: {family} is not available (the font is not installed; reinstalling VisualTeX's Office integration restores it); the setting is unchanged."));
            InvalidateOmmlMathFontControls();
            return;
        }
        WordOmmlMathFontSetting.Save(choice);
        InvalidateOmmlMathFontControls();
        if (choice == OmmlMathFontChoice.FollowDocument)
        {
            SetStatus(OfficeHostEnvironment.IsWps
                ? T("WPS 公式字体：跟随文档，VisualTeX 写入的 WPS 公式使用 Cambria Math。",
                    "WPS equation font: follow the document; WPS equations VisualTeX writes use Cambria Math.")
                : T("OMML 字体：跟随文档，VisualTeX 不再更改文档的数学字体。",
                    "OMML font: follow the document; VisualTeX no longer changes the document math font."));
            return;
        }
        if (OfficeHostEnvironment.IsWps)
        {
            // WPS has no document math font, and its Find does not search inside
            // equations: the font goes into every equation VisualTeX writes or edits.
            var family = WordOmmlMathFontPolicy.FontFamily(choice) ?? string.Empty;
            SetStatus(T(
                $"WPS 公式字体：{family}。VisualTeX 之后插入或编辑的 WPS 公式使用它；已有公式在编辑后改用它。",
                $"WPS equation font: {family}. WPS equations VisualTeX inserts or edits from now on use it; an existing equation changes when it is edited."));
            return;
        }
        _ = ApplyOmmlMathFontAsync();
    }

    private async Task ApplyOmmlMathFontAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        if (dispatcher is null || service is null) return;
        try
        {
            var result = await dispatcher.InvokeAsync(() => service.ApplyOmmlMathFontToActiveDocument())
                .ConfigureAwait(false);
            var font = WordOmmlMathFontSetting.EffectiveFont ?? string.Empty;
            if (result is null)
            {
                SetStatus(T(
                    $"OMML 字体：{font}（新写入的 OMML 公式将使用它）。",
                    $"OMML font: {font} (used for OMML equations VisualTeX writes)."));
                return;
            }
            WriteRedrawAcceptanceLog(
                $"omml-math-font-applied font={result.MathFont} previous={result.PreviousMathFont ?? "-"} equations={result.Equations}");
            SetStatus(T(
                $"OMML 字体：文档数学字体为 {result.MathFont}"
                    + (result.PreviousMathFont is null ? string.Empty : $"（原 {result.PreviousMathFont}）")
                    + $"，已统一 {result.Equations} 个公式的字体。",
                $"OMML font: the document math font is {result.MathFont}"
                    + (result.PreviousMathFont is null ? string.Empty : $" (was {result.PreviousMathFont})")
                    + $"; {result.Equations} equation(s) brought in line."));
        }
        catch (Exception error)
        {
            SetStatus(T($"应用 OMML 字体失败：{error.Message}", $"Applying the OMML font failed: {error.Message}"));
            await ShowWordOperationErrorAsync(dispatcher, "应用 OMML 字体", error).ConfigureAwait(false);
        }
    }

    private void InvalidateOmmlMathFontControls()
    {
        var ribbon = _ribbonUi;
        if (ribbon is null) return;
        dynamic ui = ribbon;
        // WPS's tab has only the drop-down (the first id), Word's the menu and its items.
        foreach (var id in OmmlMathFontControlIds)
        {
            try { ui.InvalidateControl(id); }
            catch { }
        }
    }

    public void OnBulkImport(object control) => _ = BulkImportAsync();
    public void OnRedrawSelectionToOmml(object control) =>
        _ = RedrawLatexAsync(wholeDocument: false, FormulaOleContract.WordOmmlMode);
    public void OnRedrawSelectionToOle(object control) =>
        _ = RedrawLatexAsync(wholeDocument: false, FormulaOleContract.NativeOleMode);
    public void OnRedrawDocumentToOmml(object control) =>
        _ = RedrawLatexAsync(wholeDocument: true, FormulaOleContract.WordOmmlMode);
    public void OnRedrawDocumentToOle(object control) =>
        _ = RedrawLatexAsync(wholeDocument: true, FormulaOleContract.NativeOleMode);
    public void OnRedrawSelectionToMathType(object control) =>
        _ = RedrawLatexAsync(wholeDocument: false, FormulaOleContract.MathTypeOleMode);
    public void OnRedrawDocumentToMathType(object control) =>
        _ = RedrawLatexAsync(wholeDocument: true, FormulaOleContract.MathTypeOleMode);
    public void OnRedrawSelectionOleToLatex(object control) =>
        _ = ConvertFormulaObjectsToLatexAsync(
            wholeDocument: false,
            FormulaOleContract.NativeOleMode);
    public void OnRedrawSelectionOmmlToLatex(object control) =>
        _ = ConvertFormulaObjectsToLatexAsync(
            wholeDocument: false,
            FormulaOleContract.WordOmmlMode);
    public void OnRedrawDocumentOleToLatex(object control) =>
        _ = ConvertFormulaObjectsToLatexAsync(
            wholeDocument: true,
            FormulaOleContract.NativeOleMode);
    public void OnRedrawDocumentOmmlToLatex(object control) =>
        _ = ConvertFormulaObjectsToLatexAsync(
            wholeDocument: true,
            FormulaOleContract.WordOmmlMode);
    public void OnRedrawSelectionMathTypeToLatex(object control) =>
        _ = ConvertFormulaObjectsToLatexAsync(
            wholeDocument: false,
            FormulaOleContract.MathTypeOleMode);
    public void OnRedrawDocumentMathTypeToLatex(object control) =>
        _ = ConvertFormulaObjectsToLatexAsync(
            wholeDocument: true,
            FormulaOleContract.MathTypeOleMode);
    public void OnDeleteSelected(object control) => _ = DeleteSelectedAsync();
    public void OnInsertEquationReference(object control) => _ = InsertEquationReferenceAsync();
    public void OnOpenDesktop(object control)
    {
        try
        {
            (SessionClient ?? throw new InvalidOperationException("VisualTeX Session client is unavailable."))
                .OpenDesktop();
            SetStatus(T("VisualTeX 已打开。", "VisualTeX is open."));
        }
        catch (Exception error)
        {
            SetStatus(OfficePluginLanguage.FormatOperationError(
                error,
                "无法打开 VisualTeX",
                "Unable to open VisualTeX"));
        }
    }

    private static double ParseFontSize(string value) =>
        FormulaFontSize.Parse(value, OfficePluginLanguage.IsEnglish);

    // A bulk import's formula: the Ribbon's inline/display size when one is set, else the text's.
    private static float BulkRunFontSize(WordBulkRun run, float textFontSizePt) =>
        FormulaFontSize.Normalize(WordFormulaFontSizeSetting.Resolve(
            string.Equals(run.DisplayMode, "block", StringComparison.Ordinal),
            textFontSizePt));

    private void ApplyFormulaFontSize(double value)
    {
        try
        {
            var applied = (_formulaService
                    ?? throw new InvalidOperationException("Word formula service is unavailable."))
                .SetSelectedFormulaFontSize(value);
            Volatile.Write(ref _cachedSelectedFormulaFontSize, applied);
            WordDoubleClickHook.TraceMessage($"ribbon-font-size-completed requested={value} applied={applied}");
            SetStatus(T(
                $"公式字号已设置为 {FormulaFontSize.Describe(applied)}。",
                $"Formula font size set to {FormulaFontSize.Describe(applied, english: true)}."));
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage($"ribbon-font-size-failed requested={value} error={error}");
            var message = OfficePluginLanguage.FormatOperationError(
                error,
                "无法设置公式字号",
                "Unable to set formula font size");
            OfficeAutomationRun.Current?.Fail(message);
            SetStatus(message);
        }
        finally { InvalidateFormulaFontControls(); }
    }

    private float? GetCachedSelectedFormulaFontSize()
    {
        // Ribbon can ask for its value while a COM call pumps Word events inside
        // an edit. No selection/OMath inspection is safe until that write ends.
        if (Volatile.Read(ref _formulaFormatMutationDepth) > 0)
        {
            Interlocked.Increment(ref _formulaFontReadsDeferredDuringMutation);
            return null;
        }
        // Keep the baseline positive-only Ribbon cache. Prose is now rejected
        // by the service's local range probe, so it needs no persistent negative
        // cache that could outlive Word's native selection notifications.
        var cached = Volatile.Read(ref _cachedSelectedFormulaFontSize);
        if (!double.IsNaN(cached)) return (float)cached;
        var size = _formulaService?.GetSelectedFormulaFontSize();
        Volatile.Write(
            ref _cachedSelectedFormulaFontSize,
            size.HasValue ? size.Value : double.NaN);
        return size;
    }

    private void ScheduleFormulaFontControlsInvalidation(
        Selection selection,
        bool contextChanged = false)
    {
        var dispatcher = _dispatcher;
        if (dispatcher is null || Volatile.Read(ref _formulaFormatMutationDepth) > 0) return;
        var generation = Volatile.Read(ref _typingCaretNormalizationGeneration);

        if (!TryResolveFormulaRibbonOwnerBounds(selection, out var ownerStart, out var ownerEnd))
        {
            var hadOwner = _lastFormulaRibbonOwnerStart != int.MinValue;
            _lastFormulaRibbonOwnerStart = int.MinValue;
            _lastFormulaRibbonOwnerEnd = int.MinValue;
            // Unknown semantic size is not disabled state: an OLE command can
            // remain enabled without a payload read. Invalidate when its target
            // is left or the window/document context changes, but keep ordinary
            // prose-to-prose movement free of redundant Ribbon refreshes.
            if (!contextChanged && !hadOwner
                && double.IsNaN(Volatile.Read(ref _cachedSelectedFormulaFontSize)))
                return;
            Volatile.Write(ref _cachedSelectedFormulaFontSize, double.NaN);
            InvalidateFormulaFontControls();
            return;
        }

        if (!contextChanged
            && ownerStart == _lastFormulaRibbonOwnerStart
            && ownerEnd == _lastFormulaRibbonOwnerEnd
            && !double.IsNaN(Volatile.Read(ref _cachedSelectedFormulaFontSize)))
            return;
        _lastFormulaRibbonOwnerStart = ownerStart;
        _lastFormulaRibbonOwnerEnd = ownerEnd;
        Volatile.Write(ref _cachedSelectedFormulaFontSize, double.NaN);
        if (Interlocked.Exchange(ref _formulaFontInvalidationPending, 1) != 0)
            return;
        dispatcher.Post(() =>
        {
            using var perf = WordSelectionPerformance.Start("deferred-ribbon-font");
            Interlocked.Exchange(ref _formulaFontInvalidationPending, 0);
            if (generation != Volatile.Read(ref _typingCaretNormalizationGeneration)
                || Volatile.Read(ref _formulaFormatMutationDepth) > 0)
                return;
            // A queued refresh may execute after the caret left the formula.
            // The current owner sentinel is sufficient; no negative result cache.
            if (_lastFormulaRibbonOwnerStart == int.MinValue) return;
            try
            {
                if (_acceptanceSelectionDiagnostics)
                    Interlocked.Increment(ref _acceptanceFormulaStateReadCount);
                var size = _formulaService?.GetSelectedFormulaFontSize();
                Volatile.Write(
                    ref _cachedSelectedFormulaFontSize,
                    size.HasValue ? size.Value : double.NaN);
            }
            catch
            {
                Volatile.Write(ref _cachedSelectedFormulaFontSize, double.NaN);
            }
            InvalidateFormulaFontControls();
        });
    }

    private static bool TryResolveFormulaRibbonOwnerBounds(
        Selection selection,
        out int ownerStart,
        out int ownerEnd)
    {
        ownerStart = int.MinValue;
        ownerEnd = int.MinValue;
        Range? selectionRange = null;
        Document? document = null;
        Range? probe = null;
        InlineShapes? shapes = null;
        InlineShape? shape = null;
        Range? shapeRange = null;
        Tables? tables = null;
        Table? table = null;
        Rows? tableRows = null;
        Columns? tableColumns = null;
        Cell? centerCell = null;
        Range? centerRange = null;
        Cell? numberCell = null;
        Range? numberRange = null;
        Fields? numberFields = null;
        Field? numberField = null;
        Range? numberCode = null;
        OMaths? maths = null;
        OMath? math = null;
        Range? mathRange = null;
        Range? content = null;
        try
        {
            selectionRange = selection.Range;
            shapes = selectionRange.InlineShapes;
            if (shapes.Count == 1)
            {
                shape = shapes[1];
                shapeRange = shape.Range;
                ownerStart = shapeRange.Start;
                ownerEnd = shapeRange.End;
                return true;
            }

            document = selectionRange.Document;

            // A numbered OMML 1x3 contains many nested OMath ranges. A collapsed
            // caret can therefore appear to move between different inner OMaths
            // even though the user is still in the same formula. Resolve the
            // stable center-cell Display OMath first so Ribbon state is read only
            // once when entering this managed equation host.
            // Ribbon owner discovery is structural. Information() requests a
            // full layout pass after an edit even for an ordinary prose caret.
            if (WordNumberedDisplayLayout.RangeIsWhollyWithinTable(selectionRange))
            {
                tables = selectionRange.Tables;
                if (tables.Count == 1)
                {
                    table = tables[1];
                    tableRows = table.Rows;
                    tableColumns = table.Columns;
                    if (tableRows.Count == 1 && tableColumns.Count == 3)
                    {
                        numberCell = table.Cell(1, 3);
                        numberRange = numberCell.Range;
                        numberFields = numberRange.Fields;
                        if (numberFields.Count == 1)
                        {
                            numberField = numberFields[1];
                            numberCode = numberField.Code;
                            var codeText = numberCode.Text ?? string.Empty;
                            if (codeText.IndexOf(
                                    "SEQ VisualTeXEquation",
                                    StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                centerCell = table.Cell(1, 2);
                                centerRange = centerCell.Range;
                                maths = centerRange.OMaths;
                                if (maths.Count == 1)
                                {
                                    math = maths[1];
                                    mathRange = math.Range;
                                    ownerStart = mathRange.Start;
                                    ownerEnd = mathRange.End;
                                    return true;
                                }
                            }
                        }
                    }
                }
                ReleaseComObject(mathRange); mathRange = null;
                ReleaseComObject(math); math = null;
                ReleaseComObject(maths); maths = null;
            }

            content = document.Content;
            var contentStart = content.Start;
            var contentEnd = content.End;
            var probeStart = Math.Max(contentStart, selectionRange.Start - 1);
            var probeEnd = Math.Min(
                contentEnd,
                Math.Max(selectionRange.End + 1, selectionRange.Start + 1));
            probe = document.Range(probeStart, probeEnd);
            maths = probe.OMaths;
            var bestSpan = -1;
            for (var index = 1; index <= maths.Count; index++)
            {
                ReleaseComObject(mathRange);
                mathRange = null;
                ReleaseComObject(math);
                math = maths[index];
                mathRange = math.Range;
                if (selectionRange.Start < mathRange.Start - 1
                    || selectionRange.Start > mathRange.End + 1)
                    continue;
                var span = mathRange.End - mathRange.Start;
                if (span <= bestSpan) continue;
                bestSpan = span;
                ownerStart = mathRange.Start;
                ownerEnd = mathRange.End;
            }
            return bestSpan >= 0;
        }
        catch
        {
            ownerStart = int.MinValue;
            ownerEnd = int.MinValue;
            return false;
        }
        finally
        {
            ReleaseComObject(mathRange);
            ReleaseComObject(math);
            ReleaseComObject(maths);
            ReleaseComObject(numberCode);
            ReleaseComObject(numberField);
            ReleaseComObject(numberFields);
            ReleaseComObject(numberRange);
            ReleaseComObject(numberCell);
            ReleaseComObject(centerRange);
            ReleaseComObject(centerCell);
            ReleaseComObject(tableColumns);
            ReleaseComObject(tableRows);
            ReleaseComObject(table);
            ReleaseComObject(tables);
            ReleaseComObject(shapeRange);
            ReleaseComObject(shape);
            ReleaseComObject(shapes);
            ReleaseComObject(probe);
            ReleaseComObject(content);
            ReleaseComObject(document);
            ReleaseComObject(selectionRange);
        }
    }

    private void InvalidateFormulaFontControls()
    {
        var ribbon = _ribbonUi;
        if (ribbon is null) return;
        try
        {
            dynamic ui = ribbon;
            ui.InvalidateControl("VisualTeX.WordVsto.FontSize");
            ui.InvalidateControl("VisualTeX.WordVsto.FontSizeDecrease");
            ui.InvalidateControl("VisualTeX.WordVsto.FontSizeIncrease");
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    private void InvalidateEquationNumberFormatControls()
    {
        var ribbon = _ribbonUi;
        if (ribbon is null) return;
        try
        {
            dynamic ui = ribbon;
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormat");
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormatContinuous");
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormatHeading1Dot");
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormatHeading1Dash");
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormatHeading2Dot");
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormatHeading2Dash");
            ui.InvalidateControl("VisualTeX.WordVsto.NumberFormatCustom");
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    private void ScheduleTypingCaretNormalization()
    {
        var dispatcher = _dispatcher;
        if (dispatcher is null
            || Interlocked.Exchange(ref _typingCaretNormalizationPending, 1) != 0)
            return;
        var generation = Volatile.Read(ref _typingCaretNormalizationGeneration);
        if (_acceptanceSelectionDiagnostics)
            Interlocked.Increment(ref _acceptanceDeferredCaretPassCount);
        dispatcher.Post(() =>
        {
            using var perf = WordSelectionPerformance.Start("deferred-caret");
            Interlocked.Exchange(ref _typingCaretNormalizationPending, 0);
            if (generation != Volatile.Read(ref _typingCaretNormalizationGeneration)
                || Volatile.Read(ref _formulaFormatMutationDepth) > 0)
                return;
            var service = _formulaService;
            var application = _application;
            if (service is null || application is null) return;
            Selection? currentSelection = null;
            try
            {
                currentSelection = application.Selection;
                if (Interlocked.CompareExchange(ref _normalizingTypingCaret, 1, 0) != 0)
                    return;
                try
                {
                    // SelectionChange can arrive one Word UI turn before the new
                    // right-cell paragraph/field boundary is fully materialized.
                    // Reuse this existing single deferred caret pass as a targeted
                    // retry; it never enumerates documents or sibling formulas.
                    var redirected = WordNumberedTableDisplay
                        .TryRedirectManagedNativeOmmlNumberEndEnter(currentSelection);
                    if (!redirected)
                        service.NormalizeTypingCaretAfterInlineFormula(currentSelection);
                    else
                        ClearNativeOleTarget();
                }
                finally { Interlocked.Exchange(ref _normalizingTypingCaret, 0); }
            }
            catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            finally { ReleaseComObject(currentSelection); }
        });
    }

    private void BeginFormulaFormatMutation(bool copyPasteRepair = false)
    {
        if (!copyPasteRepair)
        {
            _numberedHostDeleteViewState = null;
            // Explicit Ribbon inserts/edits are not clipboard pastes. Cancel any
            // queued copy probe before the new objects become visible.
            Interlocked.Increment(ref _copyPasteRepairGeneration);
            Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
        }
        Interlocked.Increment(ref _typingCaretNormalizationGeneration);
        Interlocked.Increment(ref _formulaFormatMutationDepth);
    }

    private void EndFormulaFormatMutation(bool copyPasteRepair = false)
    {
        var depth = Interlocked.Decrement(ref _formulaFormatMutationDepth);
        if (depth < 0)
            Interlocked.Exchange(ref _formulaFormatMutationDepth, 0);
        if (depth > 0) return;
        var deferred = Interlocked.Exchange(ref _formulaFontReadsDeferredDuringMutation, 0);
        if (deferred > 0)
            WordDoubleClickHook.TraceMessage($"formula-mutation-ribbon-reads-deferred count={deferred}");
        var generation = Volatile.Read(ref _typingCaretNormalizationGeneration);
        // End can run on a continuation thread. Refresh once on Word's dispatcher
        // after the completed write, cancelling it if another write has started.
        _dispatcher?.Post(() =>
        {
            if (generation != Volatile.Read(ref _typingCaretNormalizationGeneration)
                || Volatile.Read(ref _formulaFormatMutationDepth) > 0)
                return;
            if (!copyPasteRepair)
            {
                WordFormulaService.WordFormulaCopySnapshot? copy;
                lock (_copyPasteGate) { copy = _formulaCopySnapshot; }
                if (copy is not null) _formulaService?.RefreshCopySnapshotAfterExplicitMutation(copy);
            }
            _lastFormulaRibbonOwnerStart = int.MinValue;
            _lastFormulaRibbonOwnerEnd = int.MinValue;
            Volatile.Write(ref _cachedSelectedFormulaFontSize, double.NaN);
            InvalidateFormulaFontControls();
        });
    }

    private void OnWordPasteKeyGesture()
    {
        var application = _application;
        if (application is null) return;

        WordFormulaService.WordFormulaCopySnapshot? snapshot;
        uint clipboardSequence;
        lock (_copyPasteGate)
        {
            snapshot = _formulaCopySnapshot;
            clipboardSequence = _formulaCopyClipboardSequence;
        }
        if (snapshot is null || clipboardSequence == 0) return;
        if (WordCopyPasteHook.CurrentClipboardSequence != clipboardSequence) return;

        // MathType keeps its mature native paste behavior. OMML and VisualTeX now
        // share one explicit Word Custom UndoRecord covering native Paste + local
        // identity/number repair.
        if (!snapshot.UsesHostCore
            && !string.Equals(
                snapshot.ObjectMode,
                FormulaOleContract.NativeOleMode,
                StringComparison.Ordinal))
            return;

        // Native OMML paste is now deliberately mutation-free on the VisualTeX
        // side. Word copies the complete m:eqArr/#(SEQ) host and owns its own
        // Paste/Undo record. Keeping a Custom UndoRecord open across Word's
        // delayed professional-math normalization is actively harmful: Word can
        // close it asynchronously before our read-only validation runs.
        if (snapshot.UsesHostCore
            && snapshot.CoreHostKind == WordFormulaHostKind.Omml)
        {
            _formulaService?.ArmHostCorePaste(snapshot);
            WordDoubleClickHook.TraceMessage(
                "paste-native-omml-armed-with-word-undo");
            return;
        }

        if (_activePasteUndoRecord is not null) return;

        UndoRecord? record = null;
        try
        {
            record = application.UndoRecord;
            if (record.IsRecordingCustomRecord || record.CustomRecordLevel > 0)
            {
                WordDoubleClickHook.TraceMessage(
                    $"paste-undo-not-started reason=existing-custom-record level={record.CustomRecordLevel}");
                return;
            }

            // This callback runs from a WH_KEYBOARD hook installed on Word's own
            // UI thread, before the native Ctrl+V / Shift+Insert command executes.
            // Opening the record here is what makes Word's Paste and the later
            // identity/number repair one native Ctrl+Z operation. We do not replace
            // or synthesize the user's paste command.
            record.StartCustomRecord("VisualTeX Paste Formula");

            // Capture the exact pre-paste Selection only after this transaction is
            // known to exist. The post-paste caret will delimit the sole physical
            // region the host core is allowed to inspect.
            if (snapshot.UsesHostCore)
                _formulaService?.ArmHostCorePaste(snapshot);

            _activePasteUndoRecord = record;
            _activePasteUndoSnapshot = snapshot;
            record = null;
            var generation = Interlocked.Increment(ref _activePasteUndoGeneration);
            WordDoubleClickHook.TraceMessage(
                $"paste-undo-started mode={snapshot.ObjectMode} clipboardSequence={clipboardSequence} generation={generation}");
            ScheduleActivePasteUndoTimeout(snapshot, generation);
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage(
                $"paste-undo-start-failed {error.GetType().Name}:{error.Message}");
        }
        finally { ReleaseComObject(record); }
    }

    private void ScheduleActivePasteUndoTimeout(
        WordFormulaService.WordFormulaCopySnapshot snapshot,
        int generation)
    {
        var lifetime = _lifetime;
        var dispatcher = _dispatcher;
        if (lifetime is null || dispatcher is null || lifetime.IsCancellationRequested)
            return;
        var token = lifetime.Token;
        _ = Task.Delay(2000, token).ContinueWith(
            task =>
            {
                if (task.IsCanceled || token.IsCancellationRequested) return;
                dispatcher.Post(() =>
                {
                    if (generation != Volatile.Read(ref _activePasteUndoGeneration))
                        return;
                    if (snapshot.UsesHostCore
                        && snapshot.CoreHostKind == WordFormulaHostKind.VisualTeX
                        && snapshot.CorePendingVisualTeXPhysicalPasteObserved)
                    {
                        // Word has already materialized the exact copied
                        // VisualTeX InlineShape.  A slow OLE server must never turn
                        // that successful native paste into an automatic Undo.
                        // Close only our custom record; keep the pending snapshot
                        // alive so a later selection change can finish the
                        // authoritative FormulaId re-key once COM is ready.
                        EndActivePasteUndoRecord(
                            snapshot,
                            "watchdog-timeout-physical-paste-preserved");
                    }
                    else if (snapshot.UsesHostCore)
                    {
                        RollbackActivePasteUndoRecord(
                            snapshot,
                            "watchdog-timeout");
                    }
                    else
                    {
                        EndActivePasteUndoRecord(
                            snapshot,
                            "watchdog-timeout");
                    }
                });
            },
            CancellationToken.None,
            TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
    }

    private void EndActivePasteUndoRecord(
        WordFormulaService.WordFormulaCopySnapshot? snapshot,
        string reason)
    {
        if (_activePasteUndoRecord is null) return;
        if (snapshot is not null
            && !ReferenceEquals(snapshot, _activePasteUndoSnapshot))
            return;

        var record = _activePasteUndoRecord;
        _activePasteUndoRecord = null;
        _activePasteUndoSnapshot = null;
        Interlocked.Increment(ref _activePasteUndoGeneration);
        try
        {
            if (record.IsRecordingCustomRecord || record.CustomRecordLevel > 0)
                record.EndCustomRecord();
            WordDoubleClickHook.TraceMessage(
                $"paste-undo-ended reason={reason}");
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage(
                $"paste-undo-end-failed reason={reason} {error.GetType().Name}:{error.Message}");
        }
        finally { ReleaseComObject(record); }
    }

    private void RollbackActivePasteUndoRecord(
        WordFormulaService.WordFormulaCopySnapshot snapshot,
        string reason)
    {
        if (!snapshot.UsesHostCore)
        {
            EndActivePasteUndoRecord(snapshot, reason);
            return;
        }

        if (_activePasteUndoRecord is null)
        {
            _formulaService?.CancelHostCorePaste(snapshot);
            WordDoubleClickHook.TraceMessage(
                $"paste-undo-rollback-skipped reason={reason} no-active-record");
            return;
        }
        if (!ReferenceEquals(
                snapshot,
                _activePasteUndoSnapshot))
            return;

        var record = _activePasteUndoRecord;
        _activePasteUndoRecord = null;
        _activePasteUndoSnapshot = null;
        Interlocked.Increment(
            ref _activePasteUndoGeneration);
        try
        {
            if (record.IsRecordingCustomRecord
                || record.CustomRecordLevel > 0)
                record.EndCustomRecord();
        }
        catch (Exception endError)
        {
            _formulaService?.CancelHostCorePaste(snapshot);
            WordDoubleClickHook.TraceMessage(
                $"paste-undo-rollback-end-failed reason={reason} "
                + $"{endError.GetType().Name}:{endError.Message}");
            return;
        }
        finally
        {
            ReleaseComObject(record);
        }

        string? rollbackError = null;
        var rolledBack = false;
        if (_formulaService is not null)
        {
            rolledBack =
                _formulaService.RollbackHostCorePaste(
                    snapshot,
                    out rollbackError);
        }
        WordDoubleClickHook.TraceMessage(
            rolledBack
                ? $"paste-undo-rolled-back reason={reason}"
                : $"paste-undo-rollback-failed reason={reason} error={rollbackError}");
    }

    private void OnWordClipboardGesture(WordClipboardGestureEvent gesture)
    {
        if (gesture.Gesture != WordClipboardGesture.Copy) return;
        var dispatcher = _dispatcher;
        var service = _formulaService;
        if (dispatcher is null || service is null) return;

        dispatcher.Post(() =>
        {
            try
            {
                var snapshot = service.CaptureSelectedFormulaForCopy();
                WordFormulaService.WordFormulaCopySnapshot? existingSnapshot;
                lock (_copyPasteGate) { existingSnapshot = _formulaCopySnapshot; }
                if (snapshot is null && existingSnapshot is not null
                    && (IsClipboardChangeFromRecentPasteRepair(gesture.ObservedTimestamp)
                        || service.HasPotentialCopiedInsertion(existingSnapshot)))
                {
                    // Word's delayed OLE rendering can advance the clipboard
                    // sequence during Paste, before our repair has run. Keep the
                    // captured source only for a verifiable local insertion; the
                    // repair still checks the physical FormulaId/native content.
                    var continuedSequence = WordCopyPasteHook.CurrentClipboardSequence;
                    lock (_copyPasteGate)
                    {
                        if (ReferenceEquals(_formulaCopySnapshot, existingSnapshot))
                            _formulaCopyClipboardSequence = continuedSequence;
                    }
                    var continuedWatchGeneration =
                        Interlocked.Increment(ref _copyPasteWatchGeneration);
                    ScheduleCopiedFormulaInsertionWatch(
                        existingSnapshot,
                        continuedSequence,
                        continuedWatchGeneration,
                        existingSnapshot.KnownDocumentEnd,
                        attempt: 0);
                    WordDoubleClickHook.TraceMessage(
                        $"copy-snapshot-sequence-continued mode={existingSnapshot.ObjectMode} "
                        + $"clipboardSequence={continuedSequence}");
                    TrySchedulePastedFormulaRepairFromSelectionChange();
                    return;
                }

                lock (_copyPasteGate)
                {
                    _formulaCopySnapshot = snapshot;
                    _formulaCopyClipboardSequence = snapshot is null
                        ? 0
                        : gesture.ClipboardSequence;
                }
                var watchGeneration = Interlocked.Increment(ref _copyPasteWatchGeneration);
                if (snapshot is not null)
                {
                    Interlocked.Exchange(ref _lastSuccessfulPasteRepairStartedAt, 0);
                    Interlocked.Exchange(ref _lastSuccessfulPasteRepairCompletedAt, 0);
                    ScheduleCopiedFormulaInsertionWatch(
                        snapshot,
                        gesture.ClipboardSequence,
                        watchGeneration,
                        snapshot.KnownDocumentEnd,
                        attempt: 0);
                }
                Interlocked.Increment(ref _copyPasteRepairGeneration);
                Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
                WordDoubleClickHook.TraceMessage(
                    snapshot is null
                        ? $"copy-snapshot-cleared clipboardSequence={gesture.ClipboardSequence}"
                        : $"copy-snapshot-captured mode={snapshot.ObjectMode} "
                            + $"source={snapshot.SourceStart}:{snapshot.SourceEnd} "
                            + $"numbered={snapshot.Metadata.Numbered} "
                            + $"inline={snapshot.KnownInlineShapeCount} omml={snapshot.KnownOmmlCount} "
                            + $"clipboardSequence={gesture.ClipboardSequence}");
            }
            catch (Exception error)
            {
                lock (_copyPasteGate)
                {
                    _formulaCopySnapshot = null;
                    _formulaCopyClipboardSequence = 0;
                }
                Interlocked.Increment(ref _copyPasteWatchGeneration);
                Interlocked.Increment(ref _copyPasteRepairGeneration);
                Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
                WordDoubleClickHook.TraceMessage(
                    $"copy-snapshot-failed {error.GetType().Name}: {error.Message}");
            }
        });
    }

    private void ScheduleCopiedFormulaInsertionWatch(
        WordFormulaService.WordFormulaCopySnapshot snapshot,
        uint clipboardSequence,
        int generation,
        int lastDocumentEnd,
        int attempt)
    {
        // Fast cadence only around the user's immediate Copy/Paste gesture, then
        // back off to one O(1) Content.End read per second. The watch is bounded;
        // WindowSelectionChange remains available for much later Paste operations.
        if (attempt >= 320) return;
        var lifetime = _lifetime;
        var dispatcher = _dispatcher;
        if (lifetime is null || dispatcher is null || lifetime.IsCancellationRequested)
            return;
        var delayMilliseconds = attempt < 42
            ? 120
            : attempt < 72
                ? 350
                : 1000;
        var token = lifetime.Token;
        _ = Task.Delay(delayMilliseconds, token).ContinueWith(
            task =>
            {
                if (task.IsCanceled || token.IsCancellationRequested) return;
                dispatcher.Post(() =>
                {
                    if (generation != Volatile.Read(ref _copyPasteWatchGeneration))
                        return;
                    lock (_copyPasteGate)
                    {
                        if (!ReferenceEquals(_formulaCopySnapshot, snapshot)
                            || _formulaCopyClipboardSequence != clipboardSequence)
                            return;
                    }
                    if (WordCopyPasteHook.CurrentClipboardSequence != clipboardSequence)
                        return;
                    var service = _formulaService;
                    if (service is null)
                        return;
                    var currentDocumentEnd = service.ReadCopyWatchDocumentEnd(snapshot);
                    if (currentDocumentEnd < 0)
                        return;
                    if (currentDocumentEnd != lastDocumentEnd)
                    {
                        if (service.HasPotentialCopiedInsertion(snapshot))
                        {
                            WordDoubleClickHook.TraceMessage(
                                $"paste-watch-detected mode={snapshot.ObjectMode} "
                                + $"documentEnd={lastDocumentEnd}->{currentDocumentEnd} attempt={attempt}");
                            TrySchedulePastedFormulaRepairFromSelectionChange();
                        }
                        lastDocumentEnd = currentDocumentEnd;
                    }
                    ScheduleCopiedFormulaInsertionWatch(
                        snapshot,
                        clipboardSequence,
                        generation,
                        lastDocumentEnd,
                        attempt + 1);
                });
            },
            CancellationToken.None,
            TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
    }

    private bool IsClipboardChangeFromRecentPasteRepair(long observedTimestamp)
    {
        var startedAt = Interlocked.Read(ref _lastSuccessfulPasteRepairStartedAt);
        var completedAt = Interlocked.Read(ref _lastSuccessfulPasteRepairCompletedAt);
        if (startedAt <= 0 || completedAt < startedAt) return false;
        var graceTicks = (long)(Stopwatch.Frequency * 0.5d);
        return observedTimestamp >= startedAt
            && observedTimestamp <= completedAt + graceTicks;
    }

    private void TrySchedulePastedFormulaRepairFromSelectionChange()
    {
        WordFormulaService.WordFormulaCopySnapshot? snapshot;
        uint clipboardSequence;
        lock (_copyPasteGate)
        {
            snapshot = _formulaCopySnapshot;
            clipboardSequence = _formulaCopyClipboardSequence;
        }
        if (snapshot is null || clipboardSequence == 0) return;

        var currentClipboardSequence = WordCopyPasteHook.CurrentClipboardSequence;
        if (currentClipboardSequence != clipboardSequence)
        {
            if (_formulaService?.HasPotentialCopiedInsertion(snapshot) == true)
            {
                lock (_copyPasteGate)
                {
                    if (!ReferenceEquals(_formulaCopySnapshot, snapshot)) return;
                    _formulaCopyClipboardSequence = currentClipboardSequence;
                }
                clipboardSequence = currentClipboardSequence;
            }
            else
            {
                lock (_copyPasteGate)
                {
                    if (ReferenceEquals(_formulaCopySnapshot, snapshot))
                    {
                        _formulaCopySnapshot = null;
                        _formulaCopyClipboardSequence = 0;
                    }
                }
                Interlocked.Increment(ref _copyPasteWatchGeneration);
                Interlocked.Increment(ref _copyPasteRepairGeneration);
                Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
                return;
            }
        }
        if (Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 1) != 0)
            return;

        var generation = Interlocked.Increment(ref _copyPasteRepairGeneration);
        SchedulePastedFormulaRepair(
            snapshot,
            clipboardSequence,
            generation,
            attempt: 0);
    }

    private int _nativeCrossReferenceRepairPending;

    // Word's own Cross-reference dialog leaves the caret after the REF it inserted. A REF it bound to a whole numbered
    // equation is made a reference to the equation's number once Word is idle
    // (WordFormulaService.RepairNativeEquationCrossReferences). Here only the paragraph's field count is read.
    private void TryScheduleNativeCrossReferenceRepair(Selection selection)
    {
        var dispatcher = _dispatcher;
        if (dispatcher is null || _formulaService is null) return;
        try
        {
            if (!WordFormulaService.SelectionParagraphHasFields(selection)) return;
        }
        catch (Exception ignored)
        {
            IgnoredErrors.Ignore(ignored);
            return;
        }
        if (Interlocked.Exchange(ref _nativeCrossReferenceRepairPending, 1) != 0) return;
        dispatcher.Post(() =>
        {
            Interlocked.Exchange(ref _nativeCrossReferenceRepairPending, 0);
            var service = _formulaService;
            var application = _application;
            if (service is null || application is null || Volatile.Read(ref _formulaFormatMutationDepth) > 0) return;
            Document? document = null;
            Selection? current = null;
            BeginFormulaFormatMutation(copyPasteRepair: true);
            try
            {
                document = application.ActiveDocument;
                if (document is null || document.ReadOnly) return;
                current = application.Selection;
                var repaired = service.RepairNativeEquationCrossReferences(document, current);
                if (repaired > 0)
                {
                    WordDoubleClickHook.TraceMessage($"native-cross-reference-repaired count={repaired}");
                    SetStatus(T("Word 交叉引用已改为引用公式编号。", "The Word cross-reference now refers to the equation number."));
                }
            }
            catch (Exception error)
            {
                WordDoubleClickHook.TraceMessage($"native-cross-reference-repair-failed error={error}");
            }
            finally
            {
                EndFormulaFormatMutation(copyPasteRepair: true);
                ReleaseComObject(current);
                ReleaseComObject(document);
            }
        });
    }

    private void SchedulePastedFormulaRepair(
        WordFormulaService.WordFormulaCopySnapshot snapshot,
        uint clipboardSequence,
        int generation,
        int attempt)
    {
        var dispatcher = _dispatcher;
        if (dispatcher is null) return;
        dispatcher.Post(() =>
        {
            if (generation != Volatile.Read(ref _copyPasteRepairGeneration))
            {
                Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
                return;
            }
            lock (_copyPasteGate)
            {
                if (!ReferenceEquals(_formulaCopySnapshot, snapshot))
                {
                    Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
                    return;
                }
            }
            var service = _formulaService;
            if (service is null || Volatile.Read(ref _formulaFormatMutationDepth) > 0)
            {
                RetryPastedFormulaRepair(snapshot, clipboardSequence, generation, attempt);
                return;
            }

            WordFormulaService.PastedFormulaRepairResult result;
            var repairStartedAt = Stopwatch.GetTimestamp();
            BeginFormulaFormatMutation(copyPasteRepair: true);
            try
            {
                result = service.RepairPastedFormula(snapshot);
            }
            catch (Exception error)
            {
                Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
                if (snapshot.UsesHostCore
                    && snapshot.CoreHostKind == WordFormulaHostKind.VisualTeX
                    && snapshot.CorePendingVisualTeXPhysicalPasteObserved)
                {
                    // The exact copied InlineShape is already present. Identity
                    // repair is secondary bookkeeping and must never erase a
                    // successful user paste if a legacy/slow OLE server rejects a
                    // follow-up metadata write. Keep the snapshot armed so later
                    // selection activity can retry the repair.
                    EndActivePasteUndoRecord(
                        snapshot,
                        "repair-error-physical-paste-preserved");
                }
                else if (snapshot.UsesHostCore)
                {
                    RollbackActivePasteUndoRecord(
                        snapshot,
                        "repair-error");
                }
                else
                {
                    EndActivePasteUndoRecord(
                        snapshot,
                        "repair-error");
                }
                WordDoubleClickHook.TraceMessage(
                    $"paste-repair-failed mode={snapshot.ObjectMode} "
                    + $"attempt={attempt} error={error.GetType().Name}:{error.Message}");
                return;
            }
            finally { EndFormulaFormatMutation(copyPasteRepair: true); }

            if (result == WordFormulaService.PastedFormulaRepairResult.NotReady)
            {
                RetryPastedFormulaRepair(snapshot, clipboardSequence, generation, attempt);
                return;
            }
            if (result == WordFormulaService.PastedFormulaRepairResult.Repaired)
            {
                var repairCompletedAt = Stopwatch.GetTimestamp();
                Interlocked.Exchange(ref _lastSuccessfulPasteRepairStartedAt, repairStartedAt);
                Interlocked.Exchange(ref _lastSuccessfulPasteRepairCompletedAt, repairCompletedAt);
                lock (_copyPasteGate)
                {
                    if (ReferenceEquals(_formulaCopySnapshot, snapshot))
                        _formulaCopyClipboardSequence = WordCopyPasteHook.CurrentClipboardSequence;
                }
                EndActivePasteUndoRecord(snapshot, "repair-complete");
            }
            else if (result == WordFormulaService.PastedFormulaRepairResult.NotApplicable)
            {
                // A tracked formula can legitimately be pasted into a context that
                // does not need identity repair. The native paste still belongs to
                // this custom record, but it must be closed immediately so later
                // user typing is never captured by the paste transaction watchdog.
                if (snapshot.UsesHostCore)
                    RollbackActivePasteUndoRecord(
                        snapshot,
                        "repair-not-applicable");
                else
                    EndActivePasteUndoRecord(
                        snapshot,
                        "repair-not-applicable");
            }
            Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
            WordDoubleClickHook.TraceMessage(
                $"paste-repair-complete mode={snapshot.ObjectMode} result={result} attempt={attempt}");
        });
    }

    private void RetryPastedFormulaRepair(
        WordFormulaService.WordFormulaCopySnapshot snapshot,
        uint clipboardSequence,
        int generation,
        int attempt)
    {
        if (attempt >= 6)
        {
            Interlocked.Exchange(ref _copyPasteSelectionRepairPending, 0);
            if (snapshot.UsesHostCore
                && snapshot.CoreHostKind == WordFormulaHostKind.VisualTeX
                && snapshot.CorePendingVisualTeXPhysicalPasteObserved)
            {
                EndActivePasteUndoRecord(
                    snapshot,
                    "repair-timeout-physical-paste-preserved");
                WordDoubleClickHook.TraceMessage(
                    $"paste-repair-timeout-preserved mode={snapshot.ObjectMode} "
                    + $"attempts={attempt + 1}");
                return;
            }

            if (snapshot.UsesHostCore)
                RollbackActivePasteUndoRecord(
                    snapshot,
                    "repair-timeout");
            else
                EndActivePasteUndoRecord(
                    snapshot,
                    "repair-timeout");
            WordDoubleClickHook.TraceMessage(
                $"paste-repair-timeout mode={snapshot.ObjectMode} attempts={attempt + 1}");
            return;
        }
        var lifetime = _lifetime;
        if (lifetime is null || lifetime.IsCancellationRequested) return;
        var token = lifetime.Token;
        _ = Task.Delay(90, token).ContinueWith(
            task =>
            {
                if (task.IsCanceled || token.IsCancellationRequested) return;
                SchedulePastedFormulaRepair(
                    snapshot,
                    clipboardSequence,
                    generation,
                    attempt + 1);
            },
            CancellationToken.None,
            TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
    }

    private void OnWindowActivate(Document document, Window window)
    {
        try { _doubleClickHook?.BindOwnerWindow(window.Hwnd); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        try { _copyPasteHook?.BindOwnerWindow(window.Hwnd); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        try { _keyboardHook?.BindOwnerWindow(window.Hwnd); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        try { _deleteKeyHook?.BindOwnerWindow(window.Hwnd); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        WordFormulaService.WordFormulaCopySnapshot? copySnapshot = null;
        uint copySequence = 0;
        lock (_copyPasteGate)
        {
            copySnapshot = _formulaCopySnapshot;
            copySequence = _formulaCopyClipboardSequence;
        }
        if (copySnapshot is not null && copySequence != 0)
        {
            if (WordCopyPasteHook.CurrentClipboardSequence == copySequence)
            {
                try
                {
                    _formulaService?.TrackCopySnapshotDocument(copySnapshot);
                    var watchGeneration =
                        Interlocked.Increment(ref _copyPasteWatchGeneration);
                    ScheduleCopiedFormulaInsertionWatch(
                        copySnapshot,
                        copySequence,
                        watchGeneration,
                        copySnapshot.KnownDocumentEnd,
                        attempt: 0);
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            else
            {
                lock (_copyPasteGate)
                {
                    if (_formulaCopyClipboardSequence == copySequence)
                    {
                        _formulaCopySnapshot = null;
                        _formulaCopyClipboardSequence = 0;
                        Interlocked.Increment(ref _copyPasteWatchGeneration);
                    }
                }
            }
        }
        ClearNativeOleTarget();
        _cachedEquationNumberFormatId = null;
        Volatile.Write(ref _cachedSelectedFormulaFontSize, double.NaN);
        _lastFormulaRibbonOwnerStart = int.MinValue;
        _lastFormulaRibbonOwnerEnd = int.MinValue;
        InvalidateEquationNumberFormatControls();
        Selection? selection = null;
        try
        {
            selection = _application?.Selection;
            if (selection is not null)
                ScheduleFormulaFontControlsInvalidation(selection, contextChanged: true);
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        finally { ReleaseComObject(selection); }

        // Returning from the VisualTeX Office editor does not necessarily move
        // Word's Selection, so WindowSelectionChange may never fire. Word can
        // still rebuild the collapsed caret's character format from the adjacent
        // MathType OLE field run when this window becomes active again. Reuse the
        // existing deferred O(1) caret normalization after activation so the first
        // real keystroke inherits nearby prose rather than Equation.DSMT4.
        ScheduleTypingCaretNormalization();
    }

    private void OnDocumentOpen(Document document)
    {
        _cachedEquationNumberFormatId = null;
        InvalidateEquationNumberFormatControls();

        // Save/reopen correctness is a persistence invariant. Opening a document
        // must not mutate or globally "repair" OMML/VisualTeX numbering. Explicit
        // migration/refresh commands remain available for legacy documents.
        // WPS is the exception: it damages Word's equation numbers when it reads the
        // file (WordFieldCode.RepairWpsEquationInstructions). Restoring them is not an
        // edit of the user's: the saved state stays and nothing is left to undo.
        if (OfficeHostEnvironment.IsWps)
        {
            try
            {
                var saved = document.Saved;
                var repaired = WordFieldCode.RepairWpsEquationInstructions(document);
                if (repaired > 0)
                {
                    document.UndoClear();
                    document.Saved = saved;
                }
                WordDoubleClickHook.TraceMessage($"wps-equation-fields open repaired={repaired}");
            }
            catch (Exception error)
            {
                WordDoubleClickHook.TraceMessage("wps-equation-fields open failed " + error.Message);
            }
        }
    }

    private void OnDocumentBeforeSave(
        Document document,
        ref bool saveAsUi,
        ref bool cancel)
    {
        // OMML/VisualTeX persistence is established when the mutation commits.
        // Saving a document must not enumerate or repair formula hosts.
        // WPS: equation numbers pasted or opened before the add-in loaded still hold
        // WPS's U+2217, which saving would write into the file for Word to read.
        if (OfficeHostEnvironment.IsWps)
        {
            try
            {
                var repaired = WordFieldCode.RepairWpsEquationInstructions(document);
                WordDoubleClickHook.TraceMessage($"wps-equation-fields save repaired={repaired}");
            }
            catch (Exception error)
            {
                WordDoubleClickHook.TraceMessage("wps-equation-fields save failed " + error.Message);
            }
        }
    }

    private NumberedHostDeleteViewState? CaptureNumberedHostDeleteViewState(Selection selection)
    {
        var service = _formulaService;
        var application = _application;
        if (service is null || application is null) return null;
        var guard = service.CaptureNumberedHostDeleteGuard(selection);
        if (guard is null) return null;
        Window? window = null;
        Pane? pane = null;
        try
        {
            window = application.ActiveWindow;
            pane = window.ActivePane;
            return new NumberedHostDeleteViewState
            {
                Guard = guard,
                VerticalPercentScrolled = pane.VerticalPercentScrolled,
                HorizontalPercentScrolled = pane.HorizontalPercentScrolled,
            };
        }
        catch
        {
            return null;
        }
        finally
        {
            ReleaseComObject(pane);
            ReleaseComObject(window);
        }
    }

    private bool TryRestoreNumberedHostDeleteViewport(
        Selection selection,
        NumberedHostDeleteViewState? capturedState = null)
    {
        var state = capturedState ?? _numberedHostDeleteViewState;
        var service = _formulaService;
        var application = _application;
        if (state is null || service is null || application is null
            || !service.IsCompletedNumberedHostDeletion(selection, state.Guard))
            return false;

        if (ReferenceEquals(_numberedHostDeleteViewState, state))
            _numberedHostDeleteViewState = null;
        Window? window = null;
        Pane? pane = null;
        try
        {
            window = application.ActiveWindow;
            pane = window.ActivePane;
            pane.VerticalPercentScrolled = state.VerticalPercentScrolled;
            pane.HorizontalPercentScrolled = state.HorizontalPercentScrolled;
            WordDoubleClickHook.TraceMessage(
                $"numbered-host-delete-view-restored formulaId={state.Guard.FormulaId} "
                + $"caret={selection.Start} vertical={state.VerticalPercentScrolled} "
                + $"horizontal={state.HorizontalPercentScrolled}");
            return true;
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage(
                $"numbered-host-delete-view-restore-failed formulaId={state.Guard.FormulaId} "
                + $"error={error.GetType().Name}:{error.Message}");
            return false;
        }
        finally
        {
            ReleaseComObject(pane);
            ReleaseComObject(window);
        }
    }

    private void OnWordDeleteKeyGesture()
    {
        NumberedHostDeleteViewState? capturedState = null;
        Selection? currentSelection = null;
        try
        {
            var application = _application;
            if (application is not null)
            {
                currentSelection = application.Selection;
                capturedState = CaptureNumberedHostDeleteViewState(currentSelection);
                if (capturedState is not null)
                    _numberedHostDeleteViewState = capturedState;
            }
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage(
                $"numbered-host-delete-key-live-capture-failed error={error.GetType().Name}:{error.Message}");
        }
        finally { ReleaseComObject(currentSelection); }

        capturedState ??= _numberedHostDeleteViewState;
        if (capturedState is null) return;
        WordDoubleClickHook.TraceMessage(
            $"numbered-host-delete-key-armed formulaId={capturedState.Guard.FormulaId} "
            + $"selection={capturedState.Guard.SelectionStart}:{capturedState.Guard.SelectionEnd} "
            + $"liveCapture={(ReferenceEquals(capturedState, _numberedHostDeleteViewState) ? "true" : "false")}");
        ScheduleNumberedHostDeleteViewportVerification(capturedState, attempt: 0);
    }

    private void ScheduleNumberedHostDeleteViewportVerification(
        NumberedHostDeleteViewState capturedState,
        int attempt)
    {
        if (attempt >= 6) return;
        var dispatcher = _dispatcher;
        var lifetime = _lifetime;
        if (dispatcher is null || lifetime is null || lifetime.IsCancellationRequested) return;
        var token = lifetime.Token;
        _ = Task.Delay(attempt == 0 ? 25 : 40, token).ContinueWith(
            task =>
            {
                if (task.IsCanceled || token.IsCancellationRequested) return;
                dispatcher.Post(() =>
                {
                    var application = _application;
                    if (application is null) return;
                    Selection? currentSelection = null;
                    try
                    {
                        currentSelection = application.Selection;
                        if (TryRestoreNumberedHostDeleteViewport(currentSelection, capturedState))
                            return;
                    }
                    catch (Exception error)
                    {
                        WordDoubleClickHook.TraceMessage(
                            $"numbered-host-delete-view-verify-failed attempt={attempt} "
                            + $"error={error.GetType().Name}:{error.Message}");
                    }
                    finally { ReleaseComObject(currentSelection); }
                    ScheduleNumberedHostDeleteViewportVerification(capturedState, attempt + 1);
                });
            },
            CancellationToken.None,
            TaskContinuationOptions.ExecuteSynchronously,
            TaskScheduler.Default);
    }

    private void OnWindowSelectionChange(Selection selection)
    {
        using var perf = WordSelectionPerformance.Start("selection-change");
        if (Volatile.Read(ref _normalizingTypingCaret) != 0) return;
        NoteReferenceInsertionPoint(selection);
        if (_acceptanceSelectionDiagnostics)
            Interlocked.Increment(ref _acceptanceSelectionChangeCount);
        if (Volatile.Read(ref _formulaFormatMutationDepth) > 0)
        {
            Interlocked.Increment(ref _formulaFontReadsDeferredDuringMutation);
            ClearNativeOleTarget();
            return;
        }
        // The guard must precede the Ribbon owner probe as well as normalization:
        // owner discovery itself reads OMaths/Cells and can reenter an incomplete
        // table write. The deferred callback also checks the mutation generation.
        ScheduleFormulaFontControlsInvalidation(selection);
        perf?.Mark("ribbon-owner");
        var service = _formulaService;
        var application = _application;
        if (service is null || application is null)
        {
            ClearNativeOleTarget();
            return;
        }
        var previousDeleteViewState = _numberedHostDeleteViewState;
        var restoredDeletedHostViewport = TryRestoreNumberedHostDeleteViewport(selection);
        if (!restoredDeletedHostViewport)
        {
            if (previousDeleteViewState is not null
                && service.IsPendingNumberedHostDeletionTransition(
                    selection,
                    previousDeleteViewState.Guard))
            {
                WordDoubleClickHook.TraceMessage(
                    $"numbered-host-delete-view-guard-retained formulaId={previousDeleteViewState.Guard.FormulaId} "
                    + $"caret={selection.Start}");
            }
            else
            {
                _numberedHostDeleteViewState = CaptureNumberedHostDeleteViewState(selection);
                if (_numberedHostDeleteViewState is not null)
                    WordDoubleClickHook.TraceMessage(
                        $"numbered-host-delete-view-guard-captured formulaId={_numberedHostDeleteViewState.Guard.FormulaId} "
                        + $"selection={_numberedHostDeleteViewState.Guard.SelectionStart}:{_numberedHostDeleteViewState.Guard.SelectionEnd} "
                        + $"vertical={_numberedHostDeleteViewState.VerticalPercentScrolled}");
            }
        }
        TrySchedulePastedFormulaRepairFromSelectionChange();
        TryScheduleNativeCrossReferenceRepair(selection);

        Range? range = null;
        Window? window = null;
        try
        {
            var redirectedNumberEndEnter = false;
            if (Interlocked.CompareExchange(ref _normalizingTypingCaret, 1, 0) == 0)
            {
                try
                {
                    // Pressing Enter at the end of a direct-SEQ 1x3 number does not
                    // leave the table in Word: Word splits the right cell and drags
                    // the SEQ/VTEq* tree into a second cell paragraph. Repair only
                    // that exact structural state, then place the caret in an ordinary
                    // body paragraph after the table. This is O(1) for normal clicks;
                    // no OMML metadata is touched unless the right cell has already
                    // acquired an extra empty paragraph.
                    redirectedNumberEndEnter =
                        WordNumberedTableDisplay
                            .TryRedirectManagedNativeOmmlNumberEndEnter(selection);
                    if (!redirectedNumberEndEnter)
                        service.NormalizeTypingCaretAfterInlineFormula(selection);
                }
                finally { Interlocked.Exchange(ref _normalizingTypingCaret, 0); }
            }
            perf?.Mark("caret-normalization");
            if (redirectedNumberEndEnter)
            {
                ClearNativeOleTarget();
                return;
            }
            // Do not inspect OMML metadata here. Word fires SelectionChange while
            // entering its native equation editor, and touching the OMath at that
            // point can disturb the caret state. MathType is even more sensitive:
            // activating its IDataObject on a single click can synchronously open
            // the external OLE server. Cache MathType's rectangle using only its
            // ProgID/CLSID and defer content import until the actual double-click.
            // Cache MathType geometry regardless of the preference value. The
            // first physical click selects the Equation.DSMT4 OLE; defer any content
            // import until the actual double-click and retain only its range/rect.
            var isMathTypeOle = service.IsSelectedMathTypeOle();
            perf?.Mark("ole-kind");
            OfficeSelection? selected = null;
            if (!isMathTypeOle)
            {
                if (!service.IsSelectedNativeOle())
                {
                    ClearNativeOleTarget();
                    return;
                }
                // A single click only caches the physical OLE rectangle, just
                // like MathType. Metadata import and copy-identity repair still
                // run in ReadSelection when an actual edit/double-click begins.
                // Do not activate the companion OLE server merely to select it.
            }

            // The deferred caret retry exists only for Word's OLE selection→caret
            // transition. Ordinary prose and native OMML clicks already completed
            // their synchronous O(1) checks above and must not queue a second COM
            // pass after every mouse click.
            ScheduleTypingCaretNormalization();

            range = selection.Range;
            window = application.ActiveWindow;
            window.GetPoint(
                out var left,
                out var top,
                out var width,
                out var height,
                range);
            if (width <= 0 || height <= 0)
            {
                ClearNativeOleTarget();
                return;
            }
            const int padding = 4;
            lock (_nativeOleTargetGate)
            {
                _nativeOleTargetLeft = left - padding;
                _nativeOleTargetTop = top - padding;
                _nativeOleTargetRight = left + width + padding;
                _nativeOleTargetBottom = top + height + padding;
                _nativeOleTargetRangeStart = range.Start;
                _nativeOleTargetRangeEnd = range.End;
                _nativeOleTargetIsMathType = isMathTypeOle;
                _nativeOleTargetActive = true;
            }
            WordDoubleClickHook.TraceMessage(
                $"cache-active formulaId={selected?.FormulaId ?? "<mathType-pending>"} "
                + $"objectMode={(isMathTypeOle ? FormulaOleContract.MathTypeOleMode : selected?.ObjectMode)} "
                + $"rect={left - padding},{top - padding},{left + width + padding},{top + height + padding}");
        }
        catch
        {
            ClearNativeOleTarget();
        }
        finally
        {
            ReleaseComObject(window);
            ReleaseComObject(range);
        }
    }

    private void OnWindowBeforeDoubleClick(Selection selection, ref bool cancel)
    {
        try
        {
            // MathType OLE double-click has two explicit owners. When VisualTeX
            // editing is enabled, the hook observes the native OLE and this Word
            // event is a synchronous fallback that opens VisualTeX. When disabled,
            // VisualTeX must not cancel, suppress, replay or asynchronously inspect
            // the double-click: Word and MathType receive the native gesture alone.
            var selectedMathTypeOle = _formulaService?.IsSelectedMathTypeOle() == true;
            if (selectedMathTypeOle)
            {
                if (!MathTypeDoubleClickPreference.VisualTeXEditsMathType())
                {
                    // The hook object merely being alive does not prove that it
                    // claimed this physical double-click. After inserting another
                    // formula its cached rectangle can still refer to the newly
                    // created Equation.DSMT4; a direct double-click on an older
                    // formula then passes through the hook. Cancelling Word here in
                    // that state creates a black hole: neither Word nor the hook
                    // opens MathType. Cancel only when this selected equation
                    // overlaps the short-lived range claim recorded by the hook for
                    // the current gesture. Otherwise release Word's native behavior.
                    var hookOwnsCurrentGesture =
                        _doubleClickHook is not null
                        && HasRecentClaimedNativeMathTypeGesture(selection);
                    cancel = hookOwnsCurrentGesture;
                    if (!cancel) ClearNativeOleTarget();
                    WordDoubleClickHook.TraceMessage(
                        cancel
                            ? "window-before-double-click-mathtype-native-owned-by-hook"
                            : "window-before-double-click-mathtype-released-to-native-editor-unclaimed");
                    return;
                }

                // Do not make successful MathType double-click editing depend on
                // the low-level mouse hook completing its second-click callback.
                // Some real Word sessions keep the hook object alive but fail to
                // deliver that callback; the old code still cancelled Word's native
                // double-click here and then returned, leaving the user with no
                // editor at all. WindowBeforeDoubleClick already proves that Word
                // resolved the click onto the selected Equation.DSMT4 object, so
                // use it as a deterministic fallback (and, in practice, primary
                // completion path). The hook may have started the same session a
                // few milliseconds earlier; TryBeginDoubleClickSession deduplicates
                // by FormulaId for one second, so the two routes cannot open two
                // editors.
                var selectedMathType = _formulaService?.ReadSelection(selection);
                if (selectedMathType?.Metadata is null
                    || string.IsNullOrWhiteSpace(selectedMathType.FormulaId)
                    || !string.Equals(
                        selectedMathType.ObjectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal)
                    || !WordDoubleClickRouting.ShouldOpenVisualTeX(selectedMathType))
                {
                    // If the object cannot be safely imported into VisualTeX, do
                    // not swallow Word's normal MathType activation.
                    cancel = false;
                    ClearNativeOleTarget();
                    WordDoubleClickHook.TraceMessage(
                        "window-before-double-click-mathtype-fallback-to-native");
                    return;
                }

                cancel = true;
                ClearNativeOleTarget();
                var started = TryBeginDoubleClickSession(selectedMathType);
                WordDoubleClickHook.TraceMessage(
                    $"window-before-double-click-mathtype-visualtex started={started} hookPresent={_doubleClickHook is not null}");
                return;
            }
            // The hook records the point of every double-click it pairs. When it
            // recorded none, it judged a press to be off the page; Word raising
            // this event proves both presses reached the document, so the
            // pointer position Word is handling now stands in for it.
            var hasMousePoint = TryGetRecentMouseDoubleClickPoint(
                out var screenX,
                out var screenY);
            var hookMissed = !hasMousePoint && _doubleClickHook is not null;
            var hasCursorPoint = GetPhysicalCursorPos(out var cursor);
            var selected = _formulaService?.ReadSelection(selection);
            if (selected?.Metadata is null || string.IsNullOrWhiteSpace(selected.FormulaId))
            {
                if (hookMissed && hasCursorPoint)
                {
                    // A native OMML equation is found from the point once Word
                    // has handled the double-click, as the hook callback does.
                    WordDoubleClickHook.TraceMessage(
                        $"window-before-double-click-hook-missed x={cursor.X} y={cursor.Y}");
                    QueueCoordinateDoubleClick(cursor.X, cursor.Y);
                }
                return;
            }

            var shouldOpenVisualTeX = WordDoubleClickRouting.ShouldOpenVisualTeX(selected);
            // A remembered hook point can belong to an earlier gesture; then the
            // current pointer position decides.
            var pointHitsFormula = _doubleClickHook is null
                || hasMousePoint
                    && _formulaService?.IsFormulaAtScreenPoint(selected, screenX, screenY) == true
                || hasCursorPoint
                    && _formulaService?.IsFormulaAtScreenPoint(selected, cursor.X, cursor.Y) == true;
            WordDoubleClickHook.TraceMessage(
                $"window-before-double-click formulaId={selected.FormulaId} "
                + $"objectMode={selected.ObjectMode ?? "<null>"} "
                + $"shouldOpenVisualTeX={shouldOpenVisualTeX} "
                + $"hasMousePoint={hasMousePoint} hookMissed={hookMissed} "
                + $"pointHitsFormula={pointHitsFormula}");
            if (!shouldOpenVisualTeX || !pointHitsFormula) return;

            cancel = true;
            ClearNativeOleTarget();
            TryBeginDoubleClickSession(selected);
        }
        catch (Exception error)
        {
            SetStatus($"VisualTeX 双击检测失败：{error.Message}");
        }
    }

    private WordDoubleClickHook.NativeOleDecision ShouldInterceptNativeOleDoubleClick(
        int screenX,
        int screenY)
    {
        RememberMouseDoubleClickPoint(screenX, screenY);
        lock (_nativeOleTargetGate)
        {
            var hitsCachedOle = _nativeOleTargetActive
                && screenX >= _nativeOleTargetLeft
                && screenX <= _nativeOleTargetRight
                && screenY >= _nativeOleTargetTop
                && screenY <= _nativeOleTargetBottom;
            if (!hitsCachedOle)
                return WordDoubleClickHook.NativeOleDecision.PassThrough;

            if (_nativeOleTargetIsMathType)
            {
                if (!MathTypeDoubleClickPreference.VisualTeXEditsMathType())
                {
                    // Word 2021 can consume a released Equation.DSMT4 double-click
                    // without opening MathType or raising WindowBeforeDoubleClick.
                    // Suppress only the second button-down so Word cannot start a
                    // competing OLE activation; the callback below schedules exactly
                    // one native Open verb on a later Office UI turn. Freeze the
                    // cached Word range now: numbered MathType paragraphs can move
                    // Selection onto their REF/field text after the first click, so
                    // the later callback must not rediscover identity from Selection.
                    _pendingNativeMathTypeRangeStart = _nativeOleTargetRangeStart;
                    _pendingNativeMathTypeRangeEnd = _nativeOleTargetRangeEnd;
                    _claimedNativeMathTypeRangeStart = _nativeOleTargetRangeStart;
                    _claimedNativeMathTypeRangeEnd = _nativeOleTargetRangeEnd;
                    _claimedNativeMathTypeAt = DateTimeOffset.UtcNow;
                    return WordDoubleClickHook.NativeOleDecision.OpenNativeOle;
                }

                // MathType must never enter the old black-hole state where the
                // low-level hook suppresses Word's second button-down and then an
                // asynchronous callback fails to open VisualTeX. Observe and
                // dispatch the MathType OLE here, but let Word receive the click so
                // WindowBeforeDoubleClick can synchronously cancel native MathType
                // activation and start the same edit Session as a redundant path.
                return WordDoubleClickHook.NativeOleDecision.ObserveNativeOle;
            }

            // VisualTeX's own native OLE still needs the historical suppression:
            // allowing Word to receive its complete double-click can activate the
            // embedded server before VisualTeX has a chance to open the editor.
            return WordDoubleClickHook.NativeOleDecision.InterceptNativeOle;
        }
    }

    private void OnNativeWordDoubleClick(
        bool interceptedNativeOle,
        int screenX,
        int screenY)
    {
        WordDoubleClickHook.TraceMessage(
            $"addin-callback-received interceptedNativeOle={interceptedNativeOle} "
            + $"x={screenX} y={screenY}");
        var dispatcher = _dispatcher;
        var service = _formulaService;
        if (dispatcher is null || service is null) return;
        _ = dispatcher.InvokeAsync(() =>
        {
            try
            {
                if (interceptedNativeOle
                    && !MathTypeDoubleClickPreference.VisualTeXEditsMathType())
                {
                    int targetStart;
                    int targetEnd;
                    lock (_nativeOleTargetGate)
                    {
                        targetStart = _pendingNativeMathTypeRangeStart;
                        targetEnd = _pendingNativeMathTypeRangeEnd;
                        if (targetStart >= 0 && targetEnd > targetStart)
                        {
                            _pendingNativeMathTypeRangeStart = -1;
                            _pendingNativeMathTypeRangeEnd = -1;
                        }
                    }
                    if (targetStart >= 0 && targetEnd > targetStart)
                    {
                        ClearNativeOleTarget();
                        QueueNativeMathTypeEditorOpen(
                            dispatcher,
                            service,
                            targetStart,
                            targetEnd,
                            screenX,
                            screenY);
                        return true;
                    }
                    // `interceptedNativeOle` also covers VisualTeX.Formula.1. A
                    // disabled MathType preference must never swallow VisualTeX's
                    // own OLE double-click just because both use the same low-level
                    // hook callback. Only a frozen Equation.DSMT4 range proves that
                    // this callback belongs to native MathType; otherwise continue
                    // through the ordinary VisualTeX OLE edit route below.
                    WordDoubleClickHook.TraceMessage(
                        "addin-native-mathtype-open-not-applicable continue-native-ole-route");
                }

                var selected = interceptedNativeOle
                    ? service.ReadSelection()
                    : service.ReadVisualTeXOmmlAtScreenPoint(
                        screenX,
                        screenY,
                        reason => SetStatus($"VisualTeX Word 双击检测失败：{reason}"));
                WordDoubleClickHook.TraceMessage(
                    $"addin-coordinate-selection formulaId={selected?.FormulaId ?? "<null>"} "
                    + $"objectMode={selected?.ObjectMode ?? "<null>"}");
                if (!WordDoubleClickRouting.ShouldOpenVisualTeX(selected))
                    return false;

                if (interceptedNativeOle)
                {
                    var supportedOleMode = string.Equals(
                            selected!.ObjectMode,
                            FormulaOleContract.NativeOleMode,
                            StringComparison.Ordinal)
                        || string.Equals(
                            selected.ObjectMode,
                            FormulaOleContract.MathTypeOleMode,
                            StringComparison.Ordinal);
                    if (!supportedOleMode
                        || !service.IsFormulaAtScreenPoint(
                            selected,
                            screenX,
                            screenY))
                    {
                        WordDoubleClickHook.TraceMessage(
                            "addin-coordinate-selection-rejected-native-ole-miss");
                        return false;
                    }
                }
                else if (!string.Equals(
                             selected!.ObjectMode,
                             FormulaOleContract.WordOmmlMode,
                             StringComparison.Ordinal))
                {
                    return false;
                }

                var started = TryBeginDoubleClickSession(selected);
                WordDoubleClickHook.TraceMessage($"addin-session-started={started}");
                return started;
            }
            catch (Exception error)
            {
                SetStatus($"VisualTeX Word 双击检测失败：{error.Message}");
                return false;
            }
        });
    }

    // Same delay as the hook callback for OMML: let Word finish the double-click
    // before the equation is looked up from the point.
    private void QueueCoordinateDoubleClick(int screenX, int screenY)
    {
        ThreadPool.QueueUserWorkItem(_ =>
        {
            Thread.Sleep(90);
            OnNativeWordDoubleClick(false, screenX, screenY);
        });
    }

    private static void QueueNativeMathTypeEditorOpen(
        OfficeUiDispatcher dispatcher,
        WordFormulaService service,
        int targetStart,
        int targetEnd,
        int screenX,
        int screenY)
    {
        const int delayMilliseconds = 300;
        WordDoubleClickHook.TraceMessage(
            $"addin-native-mathtype-open-scheduled delayMs={delayMilliseconds} "
            + $"range={targetStart}:{targetEnd} x={screenX} y={screenY}");
        ThreadPool.QueueUserWorkItem(_ =>
        {
            Thread.Sleep(delayMilliseconds);
            dispatcher.Post(() =>
            {
                try
                {
                    // The user may change the preference while Word's message queue
                    // settles, but Selection is deliberately irrelevant here. A
                    // numbered MathType paragraph can move Selection onto its REF or
                    // field text after the first click even though the double-click
                    // unquestionably hit the OLE. Re-resolve the frozen range and
                    // verify the original screen point before invoking the native verb.
                    if (MathTypeDoubleClickPreference.VisualTeXEditsMathType())
                    {
                        WordDoubleClickHook.TraceMessage(
                            "addin-native-mathtype-open-skipped preference-changed");
                        return;
                    }

                    var openedNative = service.OpenMathTypeNativeEditorAtRange(
                        targetStart,
                        targetEnd,
                        screenX,
                        screenY);
                    WordDoubleClickHook.TraceMessage(
                        $"addin-native-mathtype-open started={openedNative}");
                }
                catch (Exception error)
                {
                    WordDoubleClickHook.TraceMessage(
                        $"addin-native-mathtype-open-error {error.GetType().Name}: {error.Message}");
                }
            });
        });
    }

    private bool TryBeginDoubleClickSession(OfficeSelection? selected)
    {
        var formulaId = selected?.FormulaId;
        if (string.IsNullOrWhiteSpace(formulaId)
            || !WordDoubleClickRouting.ShouldOpenVisualTeX(selected))
            return false;

        // MathType OLE is third-party owned, so ReadMetadata() deliberately creates
        // a fresh transient FormulaId on every read. The low-level mouse hook and
        // WindowBeforeDoubleClick can therefore observe the same Equation.DSMT4
        // object with two different FormulaIds a few milliseconds apart. Deduplicate
        // MathType by its stable Word range ObjectId; VisualTeX-owned OLE/OMML keeps
        // using the durable FormulaId identity.
        var identity = string.Equals(
                selected!.ObjectMode,
                FormulaOleContract.MathTypeOleMode,
                StringComparison.Ordinal)
            && !string.IsNullOrWhiteSpace(selected.ObjectId)
            ? $"mathtype:{selected.ObjectId}"
            : $"formula:{formulaId}";
        var now = DateTimeOffset.UtcNow;
        if (string.Equals(identity, _lastDoubleClickIdentity, StringComparison.Ordinal)
            && now - _lastDoubleClickAt < TimeSpan.FromSeconds(1))
            return false;
        _lastDoubleClickIdentity = identity;
        _lastDoubleClickAt = now;
        BeginSession("edit", null, null, capturedSelection: selected);
        return true;
    }

    private bool HasRecentClaimedNativeMathTypeGesture(Selection selection)
    {
        int targetStart;
        int targetEnd;
        DateTimeOffset claimedAt;
        lock (_nativeOleTargetGate)
        {
            targetStart = _claimedNativeMathTypeRangeStart;
            targetEnd = _claimedNativeMathTypeRangeEnd;
            claimedAt = _claimedNativeMathTypeAt;
        }
        if (targetStart < 0
            || targetEnd <= targetStart
            || DateTimeOffset.UtcNow - claimedAt > TimeSpan.FromSeconds(1))
            return false;

        Range? range = null;
        try
        {
            range = selection.Range;
            if (range.Start == range.End)
                return range.Start >= targetStart && range.Start <= targetEnd;
            return range.Start < targetEnd && range.End > targetStart;
        }
        catch { return false; }
        finally { ReleaseComObject(range); }
    }

    private void RememberMouseDoubleClickPoint(int screenX, int screenY)
    {
        lock (_mouseDoubleClickGate)
        {
            _mouseDoubleClickX = screenX;
            _mouseDoubleClickY = screenY;
            _mouseDoubleClickAt = DateTimeOffset.UtcNow;
            _mouseDoubleClickPointActive = true;
        }
    }

    private bool TryGetRecentMouseDoubleClickPoint(
        out int screenX,
        out int screenY)
    {
        lock (_mouseDoubleClickGate)
        {
            screenX = _mouseDoubleClickX;
            screenY = _mouseDoubleClickY;
            if (!_mouseDoubleClickPointActive
                || DateTimeOffset.UtcNow - _mouseDoubleClickAt
                    > TimeSpan.FromSeconds(1))
            {
                _mouseDoubleClickPointActive = false;
                return false;
            }
            return true;
        }
    }

    private void ClearNativeOleTarget()
    {
        lock (_nativeOleTargetGate)
        {
            _nativeOleTargetActive = false;
            _nativeOleTargetIsMathType = false;
            _nativeOleTargetLeft = 0;
            _nativeOleTargetTop = 0;
            _nativeOleTargetRight = 0;
            _nativeOleTargetBottom = 0;
            _nativeOleTargetRangeStart = -1;
            _nativeOleTargetRangeEnd = -1;
        }
    }

    // The session client, waiting for its background creation if it is still running.
    private VisualTeXSessionClient? SessionClient
    {
        get
        {
            var task = _sessionClientTask;
            if (task is null) return null;
            try { return task.GetAwaiter().GetResult(); }
            catch { return null; }
        }
    }

    private static void DisposeSessionClient(Task<VisualTeXSessionClient>? task)
    {
        if (task is null) return;
        _ = task.ContinueWith(created =>
        {
            if (created.Status == TaskStatus.RanToCompletion) created.Result.Dispose();
        }, TaskScheduler.Default);
    }

    private static async Task PrewarmCompanionAsync(
        VisualTeXSessionClient client,
        CancellationToken cancellationToken)
    {
        try
        {
            await client.EnsureHealthyAsync(cancellationToken).ConfigureAwait(false);
            var ommlReadPrewarm = Task.Run(
                WordOmmlDocuments.PrewarmOmmlReadPipeline,
                cancellationToken);
            // Pay the reusable Office editor WebView cold-start cost while Word
            // itself is starting, not on the user's first Edit Formula click.
            // The companion remains WebView-free until Word explicitly requests
            // this prewarm, preserving office-background/bootstrap startup.
            await client.PrewarmEditorAsync(cancellationToken).ConfigureAwait(false);
            await client.PrewarmConverterAsync(cancellationToken).ConfigureAwait(false);
            await ommlReadPrewarm.ConfigureAwait(false);
        }
        catch (Exception ignored)
        {
            // Startup must remain non-blocking. The first explicit Office action
            // retries the full diagnostic/startup path and reports any failure.
            IgnoredErrors.Ignore(ignored);
        }
    }

    private bool BeginSession(
        string mode,
        string? displayMode,
        string? requestedObjectMode,
        OfficeSelection? capturedSelection = null,
        bool conversionOnly = false)
    {
        var lifetime = _lifetime;
        if (lifetime is null || lifetime.IsCancellationRequested)
        {
            SetStatus("VisualTeX Word 插件正在重新初始化，请稍后再试。");
            WordDoubleClickHook.TraceMessage("ribbon-session-rejected-addin-lifetime-unavailable");
            return false;
        }
        if (string.Equals(mode, "create", StringComparison.Ordinal)
            && capturedSelection is null)
        {
            try
            {
                capturedSelection = _formulaService?.ReadCreateSelection()
                    ?? throw new InvalidOperationException("Word formula service is unavailable.");
            }
            catch (Exception error)
            {
                SetStatus($"无法读取当前插入位置：{error.Message}");
                WordDoubleClickHook.TraceMessage(
                    $"ribbon-create-selection-capture-failed: {error}");
                return false;
            }
        }
        _ = ObserveRibbonSessionTaskAsync(RunSessionAsync(
            mode,
            displayMode,
            requestedObjectMode,
            capturedSelection,
            conversionOnly,
            lifetime.Token));
        return true;
    }

    private async Task ObserveRibbonSessionTaskAsync(Task task)
    {
        try { await task.ConfigureAwait(false); }
        catch (OperationCanceledException ignored)
        {
            // Add-in shutdown can cancel before RunSessionAsync acquires its gate.
            IgnoredErrors.Ignore(ignored);
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage($"ribbon-session-unobserved-failure: {error}");
            SetStatus($"VisualTeX Word 插件操作失败：{error.Message}");
        }
    }

    private void RegisterActiveSessionOperation(CancellationTokenSource operationCancellation)
    {
        lock (_activeSessionOperationGate)
        {
            _activeSessionCancellation = operationCancellation;
            _activeSessionId = null;
        }
    }

    private void SetActiveSessionOperationId(
        CancellationTokenSource operationCancellation,
        string sessionId)
    {
        lock (_activeSessionOperationGate)
        {
            if (!ReferenceEquals(_activeSessionCancellation, operationCancellation)) return;
            _activeSessionId = sessionId;
        }
    }

    private void ClearActiveSessionOperation(CancellationTokenSource operationCancellation)
    {
        lock (_activeSessionOperationGate)
        {
            if (!ReferenceEquals(_activeSessionCancellation, operationCancellation)) return;
            _activeSessionCancellation = null;
            _activeSessionId = null;
        }
    }

    private bool CancelStaleActiveSessionOperation(string expectedSessionId)
    {
        CancellationTokenSource? cancellation = null;
        lock (_activeSessionOperationGate)
        {
            if (!string.Equals(_activeSessionId, expectedSessionId, StringComparison.Ordinal)
                || _activeSessionCancellation is null)
                return false;
            cancellation = _activeSessionCancellation;
        }
        try { cancellation.Cancel(); }
        catch (ObjectDisposedException ignored) { IgnoredErrors.Ignore(ignored); }
        return true;
    }

    private static bool IsMissingSessionError(Exception error) =>
        error.Message.IndexOf("(404)", StringComparison.OrdinalIgnoreCase) >= 0;

    private async Task<bool> TryRecoverBusySessionAsync(CancellationToken cancellationToken)
    {
        string? activeSessionId;
        lock (_activeSessionOperationGate) activeSessionId = _activeSessionId;
        var client = SessionClient;
        if (string.IsNullOrWhiteSpace(activeSessionId) || client is null)
        {
            SetStatus("VisualTeX 正在准备编辑窗口，请稍候再试。");
            return false;
        }

        OfficeSessionDocument? activeSession = null;
        try
        {
            using var probeTimeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            probeTimeout.CancelAfter(TimeSpan.FromSeconds(2));
            activeSession = await client.GetSessionAsync(activeSessionId!, probeTimeout.Token)
                .ConfigureAwait(false);
        }
        catch (Exception error) when (IsMissingSessionError(error))
        {
            WordDoubleClickHook.TraceMessage(
                $"ribbon-stale-session-missing sessionId={activeSessionId}");
            if (!CancelStaleActiveSessionOperation(activeSessionId!)) return false;
            SetStatus("检测到已失效的 VisualTeX 编辑任务，正在自动恢复当前操作…");
            return await _operationGate.WaitAsync(
                    TimeSpan.FromSeconds(4),
                    cancellationToken)
                .ConfigureAwait(false);
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            SetStatus("已有 VisualTeX 编辑任务正在响应，请稍候再试。");
            return false;
        }
        catch (Exception error)
        {
            SetStatus($"已有 VisualTeX 编辑任务，但状态检查失败：{error.Message}");
            return false;
        }

        if (activeSession.Status is "completed" or "cancelled" or "failed")
        {
            WordDoubleClickHook.TraceMessage(
                $"ribbon-stale-session-terminal sessionId={activeSessionId} status={activeSession.Status}");
            if (!CancelStaleActiveSessionOperation(activeSessionId!)) return false;
            SetStatus("检测到已结束但未释放的 VisualTeX 编辑任务，正在自动恢复当前操作…");
            return await _operationGate.WaitAsync(
                    TimeSpan.FromSeconds(4),
                    cancellationToken)
                .ConfigureAwait(false);
        }

        if (string.Equals(activeSession.Status, "committing", StringComparison.Ordinal))
        {
            SetStatus("VisualTeX 正在把上一条公式写入 Word，请稍候再试。");
            return false;
        }

        try
        {
            GrantVisualTeXForegroundActivation();
            using var openTimeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            openTimeout.CancelAfter(TimeSpan.FromSeconds(3));
            await client.OpenEditorAsync(activeSessionId!, openTimeout.Token).ConfigureAwait(false);
            SetStatus("已有 VisualTeX 编辑任务，已将编辑窗口切换到前台。");
        }
        catch (Exception error) when (IsMissingSessionError(error))
        {
            WordDoubleClickHook.TraceMessage(
                $"ribbon-stale-session-disappeared-before-open sessionId={activeSessionId}");
            if (!CancelStaleActiveSessionOperation(activeSessionId!)) return false;
            SetStatus("检测到编辑任务已失效，正在自动恢复当前操作…");
            return await _operationGate.WaitAsync(
                    TimeSpan.FromSeconds(4),
                    cancellationToken)
                .ConfigureAwait(false);
        }
        catch (Exception error)
        {
            // The Session still exists, so never cancel it merely because its
            // window failed to foreground: it may contain unsaved user edits.
            SetStatus($"已有编辑任务，但无法置前窗口：{error.Message}");
        }
        return false;
    }

    private async Task RunSessionAsync(
        string mode,
        string? requestedDisplayMode,
        string? requestedObjectMode,
        OfficeSelection? capturedSelection,
        bool conversionOnly,
        CancellationToken cancellationToken,
        AutomationSessionInput? automation = null)
    {
        var lifetimeCancellationToken = cancellationToken;
        var operationGateAcquired = await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                cancellationToken)
            .ConfigureAwait(false);
        if (!operationGateAcquired && automation is not null)
        {
            OfficeAutomationRun.Current?.Fail(T("VisualTeX 正在执行其他 Word 操作。", "VisualTeX is busy with another Word operation."));
            return;
        }
        if (!operationGateAcquired)
        {
            operationGateAcquired = await TryRecoverBusySessionAsync(cancellationToken)
                .ConfigureAwait(false);
            if (!operationGateAcquired) return;
        }

        var operationCancellation =
            CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        RegisterActiveSessionOperation(operationCancellation);
        cancellationToken = operationCancellation.Token;

        var traceOpenPerformanceToHook = !string.IsNullOrWhiteSpace(
            Environment.GetEnvironmentVariable("VISUALTEX_WORD_HOOK_TRACE_PATH"));
        var openPerformance = string.Equals(
                Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                "1",
                StringComparison.Ordinal)
            || traceOpenPerformanceToHook
            ? Stopwatch.StartNew()
            : null;
        long openPerformanceCheckpoint = 0;
        void TraceOpenPerformance(string stage)
        {
            if (openPerformance is null) return;
            var elapsed = openPerformance.ElapsedMilliseconds;
            var message =
                $"[perf] OpenSession.{stage}: +{elapsed - openPerformanceCheckpoint}ms ({elapsed}ms total)";
            Console.WriteLine("    " + message);
            if (traceOpenPerformanceToHook)
                WordDoubleClickHook.TraceMessage(message);
            openPerformanceCheckpoint = elapsed;
        }

        string? sessionId = null;
        string? imagePath = null;
        string? svgPath = null;
        string? emfPath = null;
        string? mathMl = null;
        try
        {
            var dispatcher = _dispatcher ?? throw new InvalidOperationException("Word dispatcher is unavailable.");
            var service = _formulaService ?? throw new InvalidOperationException("Word formula service is unavailable.");
            var client = SessionClient ?? throw new InvalidOperationException("VisualTeX Session client is unavailable.");
            SetStatus(T("正在连接 VisualTeX 本地服务…", "Connecting to the local VisualTeX service…"));
            await client.EnsureHealthyAsync(cancellationToken).ConfigureAwait(false);
            TraceOpenPerformance("health");
            var selection = capturedSelection
                ?? await dispatcher.InvokeAsync(service.ReadSelection).ConfigureAwait(false);
            TraceOpenPerformance("read-selection");
            if (selection.ReadOnly)
                throw new UnauthorizedAccessException("当前 Word 文档为只读状态。");
            if (mode == "edit" && selection.Metadata is null)
                throw new InvalidOperationException("没有选中公式。请先选中一个 VisualTeX 公式、Word 原生公式或 MathType 公式。");

            // A create command may be invoked while the previous formula is
            // still selected. Only edit commands are allowed to seed the new
            // Session from that selection; every create Session starts blank.
            var metadata = mode == "edit"
                ? NormalizeEditableMetadata(selection.Metadata)
                : null;
            var targetObjectMode = requestedObjectMode
                ?? (mode == "create"
                    ? WordEquationNumberFormat.GetDefaultCreateObjectMode()
                    : selection.ObjectMode)
                ?? FormulaOleContract.NativeOleMode;
            var requiresObjectModeChange = mode == "edit"
                && !string.Equals(
                    selection.ObjectMode,
                    targetObjectMode,
                    StringComparison.Ordinal);
            var lines = automation?.Lines is { Count: > 0 } automationLines
                ? automationLines.Select(latex => new FormulaLine { Id = Guid.NewGuid().ToString(), Latex = latex }).ToList()
                : metadata?.Lines ?? new List<FormulaLine>
                {
                    new() { Id = Guid.NewGuid().ToString(), Latex = string.Empty },
                };
            var effectiveDisplayMode =
                requestedDisplayMode ?? metadata?.DisplayMode ?? "inline";
            // A new formula: the size the request names, else the Ribbon's 行内 / 行间 size for its kind, else
            // the text size at the caret (跟随正文). An edited formula keeps its own size.
            var fontSizePt = automation?.FontSizePt
                ?? metadata?.FontSizePt
                ?? (mode == "create"
                    ? WordFormulaFontSizeSetting.Get(
                        string.Equals(effectiveDisplayMode, "block", StringComparison.OrdinalIgnoreCase))
                    : null)
                ?? await dispatcher.InvokeAsync(service.ReadCurrentTypingFontSize)
                    .ConfigureAwait(false);
            var mathTypeNumberPosition = mode == "create"
                ? await dispatcher.InvokeAsync(service.GetMathTypeNumberPositionPreference)
                    .ConfigureAwait(false)
                : string.Equals(
                        selection.ObjectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal)
                    ? await dispatcher.InvokeAsync(
                            () => service.GetMathTypeNumberPositionForRange(selection.ObjectId))
                        .ConfigureAwait(false)
                    : "right";
            var request = new CreateVstoSessionRequest
            {
                Mode = mode,
                Host = "word",
                FormulaId = metadata?.FormulaId,
                SourceDocumentId = selection.DocumentId,
                // Preserve the Word range captured when the editor opens for both
                // create and edit sessions. Office 2019 can move the live Selection
                // back into the preceding equation table while the external editor
                // owns focus; resolving the insertion point only at commit time then
                // inserts the new formula into the old numbered structure.
                SourceObjectId = selection.ObjectId,
                Title = metadata?.Title ?? "Word Formula",
                Lines = lines,
                ActiveLineId = lines.FirstOrDefault()?.Id,
                CodeFormat = metadata?.CodeFormat ?? "latex",
                DisplayMode = effectiveDisplayMode,
                ObjectMode = targetObjectMode,
                Numbered = effectiveDisplayMode == "block"
                    && (automation?.Numbered
                        ?? (mode == "create"
                            ? WordEquationNumberFormat.GetDefaultDisplayEquationNumbered()
                            : metadata?.Numbered ?? false)),
                MathTypeNumberPosition = mathTypeNumberPosition,
                FontSizePt = FormulaFontSize.Normalize(fontSizePt),
                OriginalMetadata = metadata,
                AutoCommitOnClose = true,
            };
            TraceOpenPerformance("build-request");
            var session = await client.CreateSessionAsync(request, cancellationToken).ConfigureAwait(false);
            TraceOpenPerformance("create-session");
            sessionId = session.Id;
            SetActiveSessionOperationId(operationCancellation, session.Id);
            if (conversionOnly)
            {
                await client.OpenConverterAsync(session.Id, cancellationToken)
                    .ConfigureAwait(false);
                SetStatus(T("正在直接转换 Word 公式格式…", "Converting the Word equation format directly…"));
            }
            else
            {
                GrantVisualTeXForegroundActivation();
                await client.OpenEditorAsync(session.Id, cancellationToken)
                    .ConfigureAwait(false);
                TraceOpenPerformance("open-editor-window");
                SetStatus(T("VisualTeX 编辑器已打开。", "The VisualTeX editor is open."));
            }
            session = await client.WaitForCommitAsync(
                session.Id,
                TimeSpan.FromMinutes(30),
                cancellationToken).ConfigureAwait(false);
            TraceOpenPerformance("commit-received");
            // an agent's choices do not become the user's defaults
            if (automation is null && session.Mode == "create" && session.DisplayMode == "block")
                WordEquationNumberFormat.SetDefaultDisplayEquationNumbered(session.Numbered);
            if (automation is null
                && session.Mode == "create"
                && (string.Equals(
                        session.ObjectMode,
                        FormulaOleContract.NativeOleMode,
                        StringComparison.Ordinal)
                    || string.Equals(
                        session.ObjectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal)))
                WordEquationNumberFormat.SetDefaultCreateObjectMode(session.ObjectMode);
            if (automation is null
                && session.Mode == "create"
                && session.Numbered
                && string.Equals(session.DisplayMode, "block", StringComparison.Ordinal)
                && string.Equals(
                    session.ObjectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal))
                WordEquationNumberFormat.SetDefaultMathTypeNumberPosition(
                    session.MathTypeNumberPosition);
            if (session.Status == "cancelled" || session.ExplicitCancel)
            {
                SetStatus(T("已取消，Word 文档未修改。", "Cancelled. The Word document was not changed."));
                OfficeAutomationRun.Current?.Fail(T("已取消，Word 文档未修改。", "Cancelled. The Word document was not changed."));
                return;
            }
            if (session.Status == "failed")
                throw new InvalidOperationException(
                    string.IsNullOrWhiteSpace(session.Error)
                        ? T("VisualTeX 报告该公式失败，但没有说明原因。",
                            "VisualTeX reported that this formula failed but gave no reason.")
                        : OfficeErrorText.DescribeItemError(session.Error));
            if (session.Mode == "edit"
                && automation?.Lines is null
                && automation?.Numbered is null
                && !session.Dirty
                && (!requiresObjectModeChange || session.ExportResult is null))
            {
                await client.CompleteAsync(session.Id, cancellationToken).ConfigureAwait(false);
                SetStatus(requiresObjectModeChange
                    ? T("未执行对象格式转换。", "The object format was not converted.")
                    : T("公式内容未变化。", "The formula did not change."));
                return;
            }

            var export = session.ExportResult
                ?? throw new InvalidOperationException("VisualTeX Session has no export result.");
            if (string.Equals(
                    session.ObjectMode,
                    FormulaOleContract.WordOmmlMode,
                    StringComparison.Ordinal)
                || string.Equals(
                    session.ObjectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal))
            {
                var requiredMathMl = export.MathMl;
                if (string.IsNullOrWhiteSpace(requiredMathMl)
                    || !requiredMathMl!.TrimStart().StartsWith("<math", StringComparison.Ordinal))
                    throw new InvalidDataException(
                        $"VisualTeX Session has no valid MathML result for {session.ObjectMode}.");
                mathMl = requiredMathMl;
                if (string.Equals(
                        session.ObjectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal))
                {
                    svgPath = client.MaterializeSvg(session);
                    var preview = OfficeOlePreview.CreateInkSafeVectorPreviewFromSvg(
                        svgPath,
                        export.Width,
                        export.Height,
                        export.Baseline,
                        safetyPaddingPixels: MathTypePreviewHorizontalSafetyInsetPixels);
                    emfPath = preview.EmfPath;
                    // MathType fallback SVGs replace MathJax's original TeX glyphs
                    // with Times outlines after MathJax has already chosen its SVG
                    // viewBox.  Re-measure the actual GDI+ outlines before creating
                    // the offline Equation.DSMT4 presentation; otherwise wider Times
                    // letters can be clipped or visually squeezed into the old TeX
                    // geometry on machines without a native MathPage renderer.
                    export.Width = preview.WidthPixels;
                    export.Height = preview.HeightPixels;
                    export.Baseline = preview.BaselinePixels;
                }
            }
            else if (string.Equals(
                         session.ObjectMode,
                         FormulaOleContract.NativeOleMode,
                         StringComparison.Ordinal))
            {
                imagePath = client.MaterializePng(session);
                svgPath = client.MaterializeSvg(session);
                var originalImagePath = imagePath;
                var preview = OfficeOlePreview.CreateInkSafePreviewFromSvg(
                    svgPath,
                    export.Width,
                    export.Height,
                    export.Baseline,
                    fallbackPngPath: originalImagePath);
                if (!string.Equals(
                        preview.PngPath,
                        originalImagePath,
                        StringComparison.OrdinalIgnoreCase))
                    TryDeleteFile(originalImagePath);
                emfPath = preview.EmfPath;
                imagePath = preview.PngPath;
                // Keep the OLE physical frame, vector/raster previews and
                // mathematical baseline on one geometry after final GDI+ font
                // outline measurement.
                export.Width = preview.WidthPixels;
                export.Height = preview.HeightPixels;
                export.Baseline = preview.BaselinePixels;
            }
            else
            {
                imagePath = client.MaterializePng(session);
            }
            TraceOpenPerformance("previews");
            // Word can fire WindowSelectionChange synchronously while an edit moves
            // an OLE formula into/out of the numbered 1x3 host.  SelectionChange
            // performs formula-identity repair, which is correct for user copy/paste
            // but must not inspect a formula in the middle of this structural write:
            // the VTO_ identity bookmark and the live InlineShape can temporarily
            // occupy different ranges while ConvertToTable is committing.  Reuse
            // the same mutation guard as format conversion so event callbacks stay
            // read-free until the formula write has fully settled.
            BeginFormulaFormatMutation();
            try
            {
                var applied = await dispatcher.InvokeAsync(() => WithApplyStageMetrics(traceOpenPerformanceToHook, () =>
                {
                if (!service.IsActiveSourceDocument(session.SourceDocumentId))
                    throw new InvalidOperationException("活动 Word 文档已切换，未写入公式。");
                if (string.Equals(
                        session.ObjectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal))
                {
                    if (mathMl is null)
                        throw new InvalidOperationException(
                            "VisualTeX MathType OLE MathML payload is unavailable.");
                    if (emfPath is null)
                        throw new InvalidOperationException(
                            "VisualTeX MathType OLE vector preview is unavailable.");
                    return service.ApplyMathTypeTargetHostSession(
                        session,
                        selection.ObjectMode,
                        mathMl,
                        emfPath);
                }
                if (string.Equals(
                        session.ObjectMode,
                        FormulaOleContract.WordOmmlMode,
                        StringComparison.Ordinal))
                {
                    if (mathMl is null)
                        throw new InvalidOperationException(
                            "VisualTeX Word OMML MathML payload is unavailable.");
                    return service.ApplyOmmlVisualTeXHostSession(
                        session,
                        selection.ObjectMode,
                        mathMl,
                        pngPath: null,
                        emfPath: null);
                }
                if (string.Equals(
                        session.ObjectMode,
                        FormulaOleContract.NativeOleMode,
                        StringComparison.Ordinal))
                {
                    if (emfPath is null || imagePath is null)
                        throw new InvalidOperationException(
                            "VisualTeX native OLE previews are unavailable.");
                    return service.ApplyOmmlVisualTeXHostSession(
                        session,
                        selection.ObjectMode,
                        mathMl: null,
                        pngPath: imagePath,
                        emfPath: emfPath);
                }
                if (imagePath is null)
                    throw new InvalidOperationException(
                        "VisualTeX picture preview is unavailable.");
                    return session.Mode == "edit"
                        ? service.Replace(session, imagePath)
                        : service.Insert(session, imagePath);
                })).ConfigureAwait(false);
                TraceOpenPerformance("applied");
                if (OfficeAutomationRun.Current is { } automationRun) automationRun.Result = applied;
            }
            finally
            {
                EndFormulaFormatMutation();
            }
            await client.CompleteAsync(session.Id, cancellationToken).ConfigureAwait(false);
            TraceOpenPerformance("completed");
            if (string.Equals(
                    session.ObjectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal))
                SetStatus(session.Mode == "edit"
                    ? T("MathType OLE 公式已原位更新，仍可继续用 MathType 编辑。",
                        "The MathType OLE equation was updated in place and can still be edited with MathType.")
                    : T("MathType OLE 公式已插入，可继续用 MathType 或 VisualTeX 编辑。",
                        "The MathType OLE equation was inserted and can be edited with MathType or VisualTeX."));
            else if (requiresObjectModeChange
                && string.Equals(
                    session.ObjectMode,
                    FormulaOleContract.WordOmmlMode,
                    StringComparison.Ordinal))
                SetStatus(T("已转换为 Word 原生 OMML：可在 Word 中直接编辑，也可继续用 VisualTeX 编辑。",
                    "Converted to a native Word OMML equation: edit it directly in Word or with VisualTeX."));
            else if (requiresObjectModeChange
                && string.Equals(
                    session.ObjectMode,
                    FormulaOleContract.NativeOleMode,
                    StringComparison.Ordinal))
                SetStatus(T("已转换为原生 OLE：可双击使用 VisualTeX 编辑，并随 Word 文档保存。",
                    "Converted to a native OLE object: double-click to edit it with VisualTeX; it is saved with the Word document."));
            else
                SetStatus(session.Mode == "edit"
                    ? T("Word 公式已更新。", "The Word formula was updated.")
                    : T("Word 公式已插入。", "The Word formula was inserted."));
        }
        catch (OperationCanceledException)
            when (lifetimeCancellationToken.IsCancellationRequested
                || operationCancellation.IsCancellationRequested)
        {
            // Only Word closing or this operation's own cancellation is
            // "cancelled"; any other OperationCanceledException is an error.
            OfficeAutomationRun.Current?.Fail(T("VisualTeX 操作已取消。", "The VisualTeX operation was cancelled."));
            if (lifetimeCancellationToken.IsCancellationRequested)
                SetStatus(T("VisualTeX 操作已取消。", "The VisualTeX operation was cancelled."));
            else
                WordDoubleClickHook.TraceMessage(
                    $"ribbon-stale-session-local-waiter-cancelled sessionId={sessionId ?? "<pending>"}");
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage(
                $"ribbon-session-failed sessionId={sessionId ?? "<pending>"} mode={mode} "
                + $"error={error.GetType().FullName}: {error}");
            var failureMessage = OfficePluginLanguage.FormatOperationError(
                error,
                "VisualTeX Word 写入失败",
                "VisualTeX Word formula write failed");
            OfficeAutomationRun.Current?.Fail(failureMessage);
            if (sessionId is not null && SessionClient is not null)
            {
                try
                {
                    await SessionClient.FailAsync(sessionId, failureMessage, CancellationToken.None)
                        .ConfigureAwait(false);
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            SetStatus(failureMessage);
            // The editor window has closed by now and the status bar is easy to
            // miss (WPS shows none): a formula that was not written is said so.
            var dispatcher = _dispatcher;
            if (automation is null && dispatcher is not null)
                await ShowWordOperationErrorAsync(
                        dispatcher,
                        mode == "edit" ? T("更新公式", "formula update") : T("插入公式", "formula insertion"),
                        error)
                    .ConfigureAwait(false);
        }
        finally
        {
            if (emfPath is not null)
            {
                try { File.Delete(emfPath); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            if (svgPath is not null)
            {
                try { File.Delete(svgPath); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            if (imagePath is not null)
            {
                try { File.Delete(imagePath); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            ClearActiveSessionOperation(operationCancellation);
            operationCancellation.Dispose();
            _operationGate.Release();
            WordDoubleClickHook.TraceMessage(
                $"ribbon-session-operation-released sessionId={sessionId ?? "<pending>"}");
        }
    }

    /// <summary>
    /// Runs a document write on the UI thread; with the trace on, its stage timings (WordOperationMetrics, inclusive,
    /// nested stages overlap) are written to the hook trace as [perf] ApplySession lines.
    /// </summary>
    private static T WithApplyStageMetrics<T>(bool trace, Func<T> write)
    {
        if (!trace) return write();
        var watch = Stopwatch.StartNew();
        using var metrics = new WordOperationMetrics();
        try { return write(); }
        finally
        {
            watch.Stop();
            WordDoubleClickHook.TraceMessage($"[perf] ApplySession.write: {watch.Elapsed.TotalMilliseconds:0.0}ms");
            foreach (var entry in metrics.Entries.OrderByDescending(item => item.Value.Milliseconds))
                WordDoubleClickHook.TraceMessage(
                    $"[perf] ApplySession.stage {entry.Key}: calls={entry.Value.Calls} inclusive={entry.Value.Milliseconds:0.0}ms");
        }
    }

    private static FormulaMetadata? NormalizeEditableMetadata(FormulaMetadata? source)
    {
        if (source is null) return null;
        var metadata = FormulaMetadataCodec.Decode(FormulaMetadataCodec.Encode(source))
            ?? throw new InvalidDataException("Unable to clone VisualTeX formula metadata.");
        if (metadata.Lines.Count == 0) return metadata;

        // The Office Session API accepts only canonical UUID text for line ids.
        // Older metadata and one former native-OMML adapter could contain the
        // same UUID in "N" form (32 hex digits without dashes). Normalize the
        // editable clone at the Session boundary instead of rejecting or
        // rewriting the persisted source metadata merely because it is opened.
        var usedLineIds = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var line in metadata.Lines)
        {
            string canonical;
            if (Guid.TryParse(
                    line.Id,
                    out var parsed))
            {
                canonical =
                    parsed.ToString("D");
            }
            else
            {
                canonical =
                    Guid.NewGuid().ToString("D");
            }

            while (!usedLineIds.Add(
                       canonical))
            {
                canonical =
                    Guid.NewGuid().ToString("D");
            }
            line.Id = canonical;
        }

        var last = metadata.Lines[metadata.Lines.Count - 1];
        var split = FormulaEquationTag.Extract(last.Latex);
        if (!string.Equals(last.Latex, split.Latex, StringComparison.Ordinal))
            last.Latex = split.Latex;
        metadata.EquationTag ??= split.EquationTag;
        metadata.Latex = string.Join("\n", metadata.Lines.Select(line => line.Latex));
        if (!string.Equals(metadata.DisplayMode, "block", StringComparison.Ordinal))
            metadata.EquationTag = null;
        metadata.Validate();
        return metadata;
    }

    private async Task RedrawLatexAsync(bool wholeDocument, string objectMode)
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var client = SessionClient;
        var lifetime = _lifetime;
        if (dispatcher is null
            || service is null
            || client is null
            || lifetime is null
            || lifetime.IsCancellationRequested)
            return;

        if (!await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T("VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Try again in a moment."));
            return;
        }

        var progress = await dispatcher.InvokeAsync(
            () => BeginOperationProgress(RedrawTitle, service)).ConfigureAwait(false);

        var rendered = new Dictionary<string, RenderedWordBulkFormulaTemplate>(
            StringComparer.Ordinal);
        var prepared = new Dictionary<string, PreparedWordBulkFormula>(
            StringComparer.Ordinal);
        var mathTypePreviews =
            new Dictionary<string, MathTypeNativePreviewRenderer.Result>(
                StringComparer.Ordinal);
        var mathTypeStandalone =
            new Dictionary<string, (
                MathTypeMtefCodec.RewriteResult Generated,
                byte[] CompoundFile,
                string SemanticSignature)>(StringComparer.Ordinal);
        var converterSessionIds = new List<string>();
        var renderFailures = new Dictionary<string, string>(StringComparer.Ordinal);
        var skippedTargets = new List<(WordLatexRedrawTarget Target, string Error)>();
        // A render batch that failed as a whole is reported once, with its
        // reason and the number of formulas it covered, not copied onto each.
        var batchFailures = new List<(string Reason, int FormulaCount)>();
        var batchFailedKeys = new HashSet<string>(StringComparer.Ordinal);
        var batchFailedTargetIds = new HashSet<string>(StringComparer.Ordinal);
        var batchFailureGate = new object();
        WordLatexRedrawPlan? redrawPlan = null;
        var maxRenderMilliseconds = 0L;
        var totalRenderMilliseconds = 0L;
        var redrawPhaseWatch = Stopwatch.StartNew();
        try
        {
            var phaseStartMilliseconds = redrawPhaseWatch.ElapsedMilliseconds;
            var plan = await dispatcher.InvokeAsync(
                    () => service.CaptureLatexRedrawPlan(wholeDocument))
                .ConfigureAwait(false);
            redrawPlan = plan;
            WriteRedrawAcceptanceLog(
                $"redraw-phase captureMs={redrawPhaseWatch.ElapsedMilliseconds - phaseStartMilliseconds} "
                + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds} "
                + string.Join(
                    " ",
                    plan.CaptureTimings.Select(item =>
                        $"capture.{item.Key}Ms={item.Value}")));
            var modeLabel = string.Equals(
                objectMode,
                FormulaOleContract.NativeOleMode,
                StringComparison.Ordinal)
                ? "VisualTeX OLE"
                : string.Equals(
                    objectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal)
                    ? "MathType"
                    : "Word OMML";
            var displayFormulaCount = plan.Targets.Count(target => string.Equals(
                target.DisplayMode,
                "block",
                StringComparison.Ordinal));
            var acceptanceMode = string.Equals(
                Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                "1",
                StringComparison.Ordinal);
            var allowRedrawNumbering = true;
            var numberDisplayFormulas = allowRedrawNumbering
                && acceptanceMode
                && IsEnabledEnvironmentOption(
                    "VISUALTEX_VSTO_REDRAW_NUMBER_DISPLAY_FORMULAS");
            if (OfficeAutomationRun.Current is { } automationRun)
            {
                // an agent chose the options with its request
                numberDisplayFormulas = allowRedrawNumbering && automationRun.NumberDisplayFormulas;
            }
            else if (!acceptanceMode)
            {
                // Capture has finished. Waiting for the user's choice is not
                // scanning, and its dialog must not compete with an owned HUD.
                progress.Dispose();
                var options = await dispatcher.InvokeAsync(() =>
                {
                    using var dialog = new LatexRedrawDialog(
                        wholeDocument,
                        plan.Targets.Count,
                        displayFormulaCount,
                        modeLabel,
                        service.GetEquationNumberFormatDisplayName(),
                        allowRedrawNumbering);
                    var accepted = dialog.ShowDialog(progress.Owner)
                        == System.Windows.Forms.DialogResult.OK;
                    return (
                        Accepted: accepted,
                        NumberDisplayFormulas: accepted
                            && dialog.NumberDisplayFormulas);
                }).ConfigureAwait(false);
                if (!options.Accepted)
                {
                    SetStatus(
                        wholeDocument
                            ? T("已取消全文 LaTeX 重绘，Word 文档未修改。",
                                "LaTeX redraw of the whole document was cancelled. The Word document was not changed.")
                            : T("已取消所选 LaTeX 重绘，Word 文档未修改。",
                                "LaTeX redraw of the selection was cancelled. The Word document was not changed."));
                    return;
                }
                numberDisplayFormulas = options.NumberDisplayFormulas;
                progress = await dispatcher.InvokeAsync(
                    () => BeginOperationProgress(RedrawTitle, service,
                        T("正在准备重绘…", "Preparing the redraw…"))).ConfigureAwait(false);
            }
            plan.NumberDisplayFormulas = allowRedrawNumbering && numberDisplayFormulas;
            var mathTypeNumberPosition = string.Equals(
                    objectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal)
                ? await dispatcher.InvokeAsync(
                        service.GetMathTypeNumberPositionPreference)
                    .ConfigureAwait(false)
                : "right";

            WriteRedrawAcceptanceLog(
                $"redraw-start scope={(wholeDocument ? "document" : "selection")} "
                + $"mode={objectMode} formulas={plan.Targets.Count} "
                + $"numberDisplayFormulas={plan.NumberDisplayFormulas}");
            SetStatus(T($"正在准备重绘 {plan.Targets.Count} 个 LaTeX 公式为 {modeLabel}…",
                $"Preparing to redraw {plan.Targets.Count} LaTeX formula(s) as {modeLabel}…"));
            phaseStartMilliseconds = redrawPhaseWatch.ElapsedMilliseconds;
            progress.Report(T("正在连接 VisualTeX…", "Connecting to VisualTeX…"));
            await client.EnsureHealthyAsync(lifetime.Token).ConfigureAwait(false);
            progress.Report(T("正在准备公式渲染器…", "Preparing the formula renderer…"));
            await client.PrewarmConverterAsync(lifetime.Token).ConfigureAwait(false);
            WriteRedrawAcceptanceLog(
                $"redraw-phase healthPrewarmMs={redrawPhaseWatch.ElapsedMilliseconds - phaseStartMilliseconds} "
                + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds}");

            // Redraw used to switch the single hidden converter WebView from one
            // Session to the next and wait after every switch. React could finish
            // the previous conversion after the URL/session state had already
            // advanced, causing the first formula's exportResult (especially its
            // MathML) to be written into later Sessions. Bulk import already avoids
            // that race by queuing explicit Session ids and patching each id
            // directly; use the same path for redraw.
            var formulaKeys = new Dictionary<string, string>(StringComparer.Ordinal);
            var pendingKeys = new HashSet<string>(StringComparer.Ordinal);
            var mathTypePreflightPrepared =
                new System.Collections.Concurrent.ConcurrentDictionary<
                    string,
                    (MathTypeMtefCodec.RewriteResult Generated,
                     byte[] CompoundFile,
                     string SemanticSignature)>(StringComparer.Ordinal);
            var mathTypePreflightFailures =
                new System.Collections.Concurrent.ConcurrentDictionary<
                    string,
                    (string Latex, string Error)>(StringComparer.Ordinal);
            var mathTypePreflightTasks = new List<Task>();
            var mathTypePreflightGate =
                new System.Threading.SemaphoreSlim(
                    Math.Min(4, Math.Max(1, Environment.ProcessorCount)));

            phaseStartMilliseconds = redrawPhaseWatch.ElapsedMilliseconds;
            var pendingRenders = new List<(
                string Key,
                WordBulkRun Run,
                WordLatexRedrawTarget Target,
                CreateVstoSessionRequest Request,
                int Index)>();
            for (var index = 0; index < plan.Targets.Count; index++)
            {
                lifetime.Token.ThrowIfCancellationRequested();
                var target = plan.Targets[index];
                var run = new WordBulkRun
                {
                    Id = target.Id,
                    IsFormula = true,
                    Latex = target.Latex,
                    DisplayMode = target.DisplayMode,
                };
                var key = string.Join(
                    "\u001F",
                    objectMode,
                    target.DisplayMode,
                    target.FontSizePt.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    target.Latex);
                formulaKeys.Add(target.Id, key);
                if (rendered.ContainsKey(key)
                    || renderFailures.ContainsKey(key)
                    || !pendingKeys.Add(key))
                    continue;
                pendingRenders.Add((
                    key,
                    run,
                    target,
                    CreateBulkFormulaConversionRequest(
                        run,
                        objectMode,
                        plan.DocumentId,
                        target.FontSizePt),
                    index));
            }
            WriteRedrawAcceptanceLog(
                $"redraw-phase createSessionsMs={redrawPhaseWatch.ElapsedMilliseconds - phaseStartMilliseconds} "
                + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds} sessions={pendingRenders.Count}");

            // VisualTeX and OMML redraws stream: Word writes each formula in
            // document order as soon as its render is ready while later chunks are
            // still rendering, instead of first waiting for the whole document.
            // MathType keeps the two-phase path: its MTEF preflight and native
            // preview batch validate every formula before Word is mutated.
            StreamingLatexRedrawFormulas? streamed = null;
            Task? streamProducer = null;
            using var streamCancel =
                CancellationTokenSource.CreateLinkedTokenSource(lifetime.Token);
            if (pendingRenders.Count > 0
                && !string.Equals(
                    objectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal))
            {
                var stream = streamed = new StreamingLatexRedrawFormulas(
                    objectMode,
                    plan.Targets.Select(target => target.Id));
                var targetsByKey = plan.Targets
                    .GroupBy(target => formulaKeys[target.Id], StringComparer.Ordinal)
                    .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.Ordinal);
                PreparedWordBulkFormula PreparedFromTemplate(
                    WordLatexRedrawTarget target,
                    RenderedWordBulkFormulaTemplate template)
                {
                    var run = new WordBulkRun
                    {
                        Id = target.Id,
                        IsFormula = true,
                        Latex = target.Latex,
                        DisplayMode = target.DisplayMode,
                    };
                    return new PreparedWordBulkFormula
                    {
                        Run = run,
                        Session = CloneBulkFormulaSession(
                            template.Session,
                            run,
                            plan.DocumentId,
                            target.FontSizePt,
                            objectMode,
                            mathTypeNumberPosition),
                        MathMl = template.MathMl,
                        PngPath = template.PngPath,
                        EmfPath = template.EmfPath,
                    };
                }
                WriteRedrawAcceptanceLog(
                    $"render-stream-start unique={pendingRenders.Count} total={plan.Targets.Count}");
                SetStatus(T($"正在渲染并写入 {plan.Targets.Count} 个公式…",
                    $"Rendering and writing {plan.Targets.Count} formula(s)…"));
                var streamWatch = Stopwatch.StartNew();
                streamProducer = Task.Run(async () =>
                {
                    Exception? producerFailure = null;
                    try
                    {
                        const int StreamChunkSize = 20;
                        Task<RenderBatchResult>? SubmitStreamChunk(int offset) =>
                            offset >= pendingRenders.Count
                                ? null
                                : client.RenderBatchAsync(
                                    pendingRenders
                                        .Skip(offset)
                                        .Take(StreamChunkSize)
                                        .Select(item => new RenderBatchItemRequest
                                        {
                                            Id = item.Run.Id,
                                            Request = item.Request,
                                        })
                                        .ToList(),
                                    TimeSpan.FromMinutes(3),
                                    streamCancel.Token);
                        var nextStreamChunk = SubmitStreamChunk(0);
                        for (var offset = 0; offset < pendingRenders.Count; offset += StreamChunkSize)
                        {
                            streamCancel.Token.ThrowIfCancellationRequested();
                            var chunk = pendingRenders
                                .Skip(offset)
                                .Take(StreamChunkSize)
                                .ToArray();
                            var chunkWait = Stopwatch.StartNew();
                            RenderBatchResult? batch = null;
                            Exception? chunkFailure = null;
                            try
                            {
                                batch = await nextStreamChunk!.ConfigureAwait(false);
                            }
                            catch (Exception) when (streamCancel.IsCancellationRequested)
                            {
                                // The user cancelled, or the writer has finished
                                // or stopped: nobody takes these formulas any more.
                                throw;
                            }
                            catch (Exception error)
                            {
                                // A timed-out, refused or released batch is an
                                // error of this batch, never a cancellation.
                                chunkFailure = error;
                            }
                            chunkWait.Stop();
                            nextStreamChunk = SubmitStreamChunk(offset + StreamChunkSize);
                            WriteRedrawAcceptanceLog(
                                $"render-chunk offset={offset} items={chunk.Length} waitMs={chunkWait.ElapsedMilliseconds}"
                                + (chunkFailure is null ? string.Empty : $" error={chunkFailure.GetType().Name}: {chunkFailure.Message}"));

                            if (chunkFailure is not null)
                            {
                                // One report line for the whole batch, with the
                                // number of formulas it covered.
                                var batchReason = OfficeErrorText.Describe(chunkFailure);
                                var affected = 0;
                                foreach (var pending in chunk)
                                {
                                    WriteRedrawAcceptanceLog(
                                        $"render-skipped index={pending.Index + 1} elapsedMs=0 "
                                        + $"fontSizePt={pending.Target.FontSizePt:0.##} display={pending.Target.DisplayMode} "
                                        + $"latex={pending.Target.Latex} error=batch: {batchReason}");
                                    foreach (var target in targetsByKey[pending.Key])
                                    {
                                        lock (batchFailureGate)
                                            batchFailedTargetIds.Add(target.Id);
                                        stream.Fail(target.Id, batchReason);
                                        affected++;
                                    }
                                }
                                lock (batchFailureGate)
                                    batchFailures.Add((batchReason, affected));
                                continue;
                            }

                            var materialized = MaterializeBulkFormulaTemplates(
                                client,
                                chunk
                                    .Select((item, position) => (item.Run, batch!.Items[position].Session))
                                    .ToList(),
                                objectMode);
                            for (var position = 0; position < chunk.Length; position++)
                            {
                                var pending = chunk[position];
                                var itemMilliseconds = materialized[position].Milliseconds;
                                var error = materialized[position].Error;
                                var detail = error is null
                                    ? null
                                    : error is WordFormulaRenderException renderError
                                        ? renderError.Reason
                                        : OfficeErrorText.Describe(error);
                                if (detail is not null)
                                {
                                    WriteRedrawAcceptanceLog(
                                        $"render-skipped index={pending.Index + 1} elapsedMs={itemMilliseconds} "
                                        + $"fontSizePt={pending.Target.FontSizePt:0.##} display={pending.Target.DisplayMode} "
                                        + $"latex={pending.Target.Latex} error={detail}");
                                    foreach (var target in targetsByKey[pending.Key])
                                        stream.Fail(target.Id, detail);
                                    continue;
                                }
                                var template = materialized[position].Template!;
                                // Only this producer writes these until the writer
                                // has finished and the producer has been awaited.
                                rendered[pending.Key] = template;
                                totalRenderMilliseconds += itemMilliseconds;
                                maxRenderMilliseconds = Math.Max(
                                    maxRenderMilliseconds,
                                    itemMilliseconds);
                                WriteRedrawAcceptanceLog(
                                    $"render index={pending.Index + 1} elapsedMs={itemMilliseconds} "
                                    + $"fontSizePt={pending.Target.FontSizePt:0.##} display={pending.Target.DisplayMode} "
                                    + $"latex={pending.Target.Latex}");
                                foreach (var target in targetsByKey[pending.Key])
                                    stream.Complete(target.Id, PreparedFromTemplate(target, template));
                            }
                        }
                        WriteRedrawAcceptanceLog(
                            $"redraw-phase renderStreamMs={streamWatch.ElapsedMilliseconds} "
                            + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds}");
                    }
                    catch (Exception error) when (!streamCancel.IsCancellationRequested)
                    {
                        // Keep the real reason for the formulas not yet rendered.
                        producerFailure = error;
                        WriteRedrawAcceptanceLog($"render-stream-failed error={error}");
                    }
                    finally
                    {
                        // A target the producer never reached is skipped by the
                        // writer, never awaited. Only the user's own cancellation
                        // is worded as cancelled.
                        var remainingReason = lifetime.IsCancellationRequested
                            ? T("重绘已取消，该公式没有渲染。",
                                "The redraw was cancelled before this formula was rendered.")
                            : producerFailure is not null
                                ? T("渲染因错误停止：", "Rendering stopped because of an error: ")
                                    + OfficeErrorText.Describe(producerFailure)
                                : T("重绘已停止，该公式没有渲染。",
                                    "The redraw stopped before this formula was rendered.");
                        var remaining = stream.FailRemaining(remainingReason);
                        if (producerFailure is not null && remaining.Count > 0)
                        {
                            lock (batchFailureGate)
                            {
                                foreach (var id in remaining)
                                    batchFailedTargetIds.Add(id);
                                batchFailures.Add((remainingReason, remaining.Count));
                            }
                        }
                    }
                });
            }

            if (streamed is null && pendingRenders.Count > 0)
            {
                phaseStartMilliseconds = redrawPhaseWatch.ElapsedMilliseconds;
                WriteRedrawAcceptanceLog(
                    $"render-batch-start unique={pendingRenders.Count} total={plan.Targets.Count}");
                SetStatus(T($"正在批量渲染 {pendingRenders.Count} 个不同的公式…",
                    $"Rendering {pendingRenders.Count} distinct formula(s)…"));

                // Render through ephemeral batch jobs, as format conversion does:
                // no Session file per formula, no fsync per save and no 16 ms
                // polling per formula. Each item keeps its own correlation id, so
                // one hidden converter can never hand a result to the wrong
                // formula. The next chunk is submitted before this chunk's
                // previews are materialized, so the companion keeps rendering
                // while the add-in writes the EMF/PNG files.
                const int RenderChunkSize = 20;
                Task<RenderBatchResult>? SubmitChunk(int offset) =>
                    offset >= pendingRenders.Count
                        ? null
                        : client.RenderBatchAsync(
                            pendingRenders
                                .Skip(offset)
                                .Take(RenderChunkSize)
                                .Select(item => new RenderBatchItemRequest
                                {
                                    Id = item.Run.Id,
                                    Request = item.Request,
                                })
                                .ToList(),
                            TimeSpan.FromMinutes(3),
                            lifetime.Token);

                var renderCompleted = 0;
                progress.Report(T("正在渲染公式…", "Rendering formulas…"), 0, pendingRenders.Count);
                var nextChunk = SubmitChunk(0);
                for (var offset = 0; offset < pendingRenders.Count; offset += RenderChunkSize)
                {
                    lifetime.Token.ThrowIfCancellationRequested();
                    var chunk = pendingRenders
                        .Skip(offset)
                        .Take(RenderChunkSize)
                        .ToArray();
                    var chunkWait = Stopwatch.StartNew();
                    RenderBatchResult? batch = null;
                    Exception? chunkFailure = null;
                    try
                    {
                        batch = await nextChunk!.ConfigureAwait(false);
                    }
                    catch (Exception error) when (!IsUserCancellation(error, lifetime.Token))
                    {
                        // A timed-out, refused or released batch is an error of
                        // this batch, never a cancellation.
                        chunkFailure = error;
                    }
                    chunkWait.Stop();
                    nextChunk = SubmitChunk(offset + RenderChunkSize);
                    WriteRedrawAcceptanceLog(
                        $"render-chunk offset={offset} items={chunk.Length} waitMs={chunkWait.ElapsedMilliseconds}"
                        + (chunkFailure is null ? string.Empty : $" error={chunkFailure.GetType().Name}: {chunkFailure.Message}"));

                    if (chunkFailure is not null)
                    {
                        // One report line for the whole batch, with the number
                        // of formulas it covered (identical formulas included).
                        var batchReason = OfficeErrorText.Describe(chunkFailure);
                        var chunkKeys = new HashSet<string>(
                            chunk.Select(item => item.Key),
                            StringComparer.Ordinal);
                        foreach (var pending in chunk)
                        {
                            batchFailedKeys.Add(pending.Key);
                            WriteRedrawAcceptanceLog(
                                $"render-skipped index={pending.Index + 1} elapsedMs=0 "
                                + $"fontSizePt={pending.Target.FontSizePt:0.##} display={pending.Target.DisplayMode} "
                                + $"latex={pending.Target.Latex} error=batch: {batchReason}");
                        }
                        batchFailures.Add((
                            batchReason,
                            plan.Targets.Count(target => chunkKeys.Contains(formulaKeys[target.Id]))));
                        renderCompleted += chunk.Length;
                        progress.Report(T("正在渲染公式…", "Rendering formulas…"), renderCompleted, pendingRenders.Count);
                        continue;
                    }

                    var materialized = MaterializeBulkFormulaTemplates(
                        client,
                        chunk
                            .Select((item, position) => (item.Run, batch!.Items[position].Session))
                            .ToList(),
                        objectMode);
                    for (var position = 0; position < chunk.Length; position++)
                    {
                        var pending = chunk[position];
                        var itemMilliseconds = materialized[position].Milliseconds;
                        try
                        {
                            if (materialized[position].Error is { } materializeError)
                                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(materializeError).Throw();
                            var template = materialized[position].Template!;
                            totalRenderMilliseconds += itemMilliseconds;
                            maxRenderMilliseconds = Math.Max(
                                maxRenderMilliseconds,
                                itemMilliseconds);
                            rendered.Add(pending.Key, template);
                            if (string.Equals(
                                    objectMode,
                                    FormulaOleContract.MathTypeOleMode,
                                    StringComparison.Ordinal))
                            {
                                var preflightKey = pending.Key;
                                var preflightMathMl = template.MathMl
                                    ?? throw new InvalidDataException(T(
                                        "VisualTeX 为该公式生成的结果缺少 MathML。",
                                        "VisualTeX's result for this formula has no MathML."));
                                var preflightInline = string.Equals(
                                    template.Session.DisplayMode,
                                    "inline",
                                    StringComparison.OrdinalIgnoreCase);
                                var preflightFontSizePt = template.Session.FontSizePt;
                                var preflightLatex = template.Session.ToMetadata().Latex;
                                mathTypePreflightTasks.Add(Task.Run(
                                    async () =>
                                    {
                                        await mathTypePreflightGate
                                            .WaitAsync(lifetime.Token)
                                            .ConfigureAwait(false);
                                        try
                                        {
                                            mathTypePreflightPrepared[preflightKey] =
                                                WordFormulaOle.PrepareStandaloneMathTypeOleData(
                                                    preflightMathMl,
                                                    preflightInline,
                                                    preflightFontSizePt,
                                                    preflightLatex);
                                        }
                                        catch (Exception error)
                                        {
                                            mathTypePreflightFailures[preflightKey] =
                                                (preflightLatex,
                                                 T("无法编码为 MathType 公式：", "Could not encode it as a MathType equation: ")
                                                    + OfficeErrorText.Describe(error));
                                        }
                                        finally
                                        {
                                            mathTypePreflightGate.Release();
                                        }
                                    },
                                    lifetime.Token));
                            }
                            WriteRedrawAcceptanceLog(
                                $"render index={pending.Index + 1} elapsedMs={itemMilliseconds} "
                                + $"fontSizePt={pending.Target.FontSizePt:0.##} display={pending.Target.DisplayMode} "
                                + $"latex={pending.Target.Latex}");
                        }
                        catch (Exception error) when (IsUserCancellation(error, lifetime.Token))
                        {
                            throw;
                        }
                        catch (Exception error)
                        {
                            var detail = error is WordFormulaRenderException renderError
                                ? renderError.Reason
                                : OfficeErrorText.Describe(error);
                            renderFailures[pending.Key] = detail;
                            WriteRedrawAcceptanceLog(
                                $"render-skipped index={pending.Index + 1} elapsedMs={itemMilliseconds} "
                                + $"fontSizePt={pending.Target.FontSizePt:0.##} display={pending.Target.DisplayMode} "
                                + $"latex={pending.Target.Latex} error={detail}");
                        }
                        progress.Report(T("正在渲染公式…", "Rendering formulas…"), ++renderCompleted, pendingRenders.Count);
                    }
                }
                WriteRedrawAcceptanceLog(
                    $"redraw-phase renderBatchMs={redrawPhaseWatch.ElapsedMilliseconds - phaseStartMilliseconds} "
                    + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds}");
            }

            if (string.Equals(
                    objectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal)
                && rendered.Count > 0)
            {
                // Each MathType preflight starts as soon as that formula's
                // converter Session finishes. This overlaps pure MTEF/CFB codec
                // work with the remaining frontend conversions while preserving
                // the rule that every formula is fully validated before Word is
                // mutated.
                var preflightAwaitStart = redrawPhaseWatch.ElapsedMilliseconds;
                progress.Report(T("正在生成并校验 MathType 数据…", "Generating and checking MathType data…"));
                await Task.WhenAll(mathTypePreflightTasks)
                    .ConfigureAwait(false);
                WriteRedrawAcceptanceLog(
                    $"redraw-phase mathtypePreflightAwaitMs={redrawPhaseWatch.ElapsedMilliseconds - preflightAwaitStart} "
                    + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds} tasks={mathTypePreflightTasks.Count}");

                foreach (var item in rendered)
                {
                    if (mathTypePreflightPrepared.TryGetValue(
                            item.Key,
                            out var standalone))
                    {
                        mathTypeStandalone[item.Key] = standalone;
                        continue;
                    }
                    if (!mathTypePreflightFailures.TryGetValue(
                            item.Key,
                            out var failure))
                        continue;
                    renderFailures[item.Key] = failure.Error;
                    WriteRedrawAcceptanceLog(
                        $"mathtype-preflight-skipped latex={failure.Latex} error={failure.Error}");
                }

                // Complete native layout before mutating Word. A missing private
                // service must not silently change the equation's layout engine.
                var nativePreviewAvailable = MathTypeNativePreviewRenderer.IsAvailable;
                if (!nativePreviewAvailable)
                {
                    throw new InvalidOperationException(MathTypeNativePreviewRenderer.UnavailableMessage);
                }
                else if (mathTypeStandalone.Count > 0)
                {
                    SetStatus(T($"正在批量生成 {mathTypeStandalone.Count} 个 MathType 原生预览…",
                        $"Generating {mathTypeStandalone.Count} native MathType previews…"));
                    var nativePreviewInputs =
                        mathTypeStandalone.ToDictionary(
                            item => item.Key,
                            item => item.Value.Generated.Mtef,
                            StringComparer.Ordinal);

                    var nativePreviewRoot = rendered.Values
                        .Select(template => string.IsNullOrWhiteSpace(template.EmfPath)
                            ? null
                            : Path.GetDirectoryName(template.EmfPath))
                        .FirstOrDefault(path => !string.IsNullOrWhiteSpace(path))
                        ?? Path.GetTempPath();
                    var nativePreviewWatch = Stopwatch.StartNew();
                    var renderedAllNativePreviews =
                        MathTypeNativePreviewRenderer.TryRenderBatchWithRetry(
                            nativePreviewInputs,
                            nativePreviewRoot,
                            out var nativePreviews);
                    var missingPreviewKeys = mathTypeStandalone.Keys
                        .Where(key => !nativePreviews.ContainsKey(key))
                        .ToArray();
                    string? LatexOf(string key) => plan.Targets.FirstOrDefault(target =>
                        formulaKeys.TryGetValue(target.Id, out var targetKey) && targetKey == key)?.Latex;
                    if (missingPreviewKeys.Length > 0
                        && !MathTypeNativePreviewRenderer.LastFailureWasFonts
                        && nativePreviews.Count > 0)
                    {
                        // The renderer works; only these formulas could not be
                        // drawn. They keep their LaTeX source and are reported,
                        // exactly like a formula that failed to render.
                        var previewFailures = MathTypeNativePreviewRenderer.LastFailures;
                        foreach (var key in missingPreviewKeys)
                        {
                            renderFailures[key] = previewFailures.TryGetValue(key, out var previewReason)
                                ? OfficePluginLanguage.SafeErrorMessage(previewReason)
                                : MathTypeNativePreviewRenderer.NoResultMessage;
                            mathTypeStandalone.Remove(key);
                            WriteRedrawAcceptanceLog(
                                $"mathtype-native-preview-skipped reason={renderFailures[key]} latex={LatexOf(key)}");
                        }
                        missingPreviewKeys = Array.Empty<string>();
                        renderedAllNativePreviews = true;
                    }
                    if (!renderedAllNativePreviews || missingPreviewKeys.Length > 0)
                    {
                        // The renderer itself is unusable (no MathType fonts,
                        // nothing rendered): no formula can be written.
                        foreach (var preview in nativePreviews.Values)
                            preview.Dispose();
                        nativePreviewWatch.Stop();
                        foreach (var failure in MathTypeNativePreviewRenderer.LastFailures)
                            WriteRedrawAcceptanceLog(
                                $"mathtype-native-preview-failed reason={failure.Value} latex={LatexOf(failure.Key)}");
                        throw new InvalidOperationException(
                            MathTypeNativePreviewRenderer.DescribeFailures(LatexOf));
                    }
                    else
                    {
                        foreach (var preview in nativePreviews)
                            mathTypePreviews.Add(preview.Key, preview.Value);
                        nativePreviewWatch.Stop();
                        WriteRedrawAcceptanceLog(
                            $"mathtype-native-preview-batch templates={nativePreviews.Count} "
                            + $"formulas={plan.Targets.Count} elapsedMs={nativePreviewWatch.ElapsedMilliseconds}");
                    }
                }
            }

            phaseStartMilliseconds = redrawPhaseWatch.ElapsedMilliseconds;
            // Streamed formulas are prepared by the render producer instead.
            for (var index = 0; streamed is null && index < plan.Targets.Count; index++)
            {
                var target = plan.Targets[index];
                var key = formulaKeys[target.Id];
                if (batchFailedKeys.Contains(key))
                {
                    // Counted once in batchFailures, with the batch's reason.
                    WriteRedrawAcceptanceLog(
                        $"render-skip-batch-failed index={index + 1} display={target.DisplayMode} "
                        + $"latex={target.Latex}");
                    continue;
                }
                if (renderFailures.TryGetValue(key, out var failure))
                {
                    skippedTargets.Add((target, failure));
                    WriteRedrawAcceptanceLog(
                        $"render-skip-cache-hit index={index + 1} display={target.DisplayMode} "
                        + $"latex={target.Latex} error={failure}");
                    continue;
                }
                if (!rendered.TryGetValue(key, out var template))
                    throw new InvalidDataException(T(
                        $"公式“{WordFormulaRenderException.Excerpt(target.Latex, 120)}”缺少批量渲染结果。",
                        $"The formula “{WordFormulaRenderException.Excerpt(target.Latex, 120)}” is missing its batch render result."));

                var run = new WordBulkRun
                {
                    Id = target.Id,
                    IsFormula = true,
                    Latex = target.Latex,
                    DisplayMode = target.DisplayMode,
                };
                var independentSession = CloneBulkFormulaSession(
                    template.Session,
                    run,
                    plan.DocumentId,
                    target.FontSizePt,
                    objectMode,
                    mathTypeNumberPosition);
                var mathTypePreview = mathTypePreviews.TryGetValue(key, out var preview)
                    ? preview
                    : null;
                var hasMathTypeStandalone =
                    mathTypeStandalone.TryGetValue(
                        key,
                        out var standalone);
                prepared.Add(target.Id, new PreparedWordBulkFormula
                {
                    Run = run,
                    Session = independentSession,
                    MathMl = template.MathMl,
                    PngPath = template.PngPath,
                    EmfPath = template.EmfPath,
                    MathTypeNativePreview = mathTypePreview,
                    MathTypeNativePreviewAttempted = string.Equals(
                        objectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal),
                    MathTypeStandaloneGenerated = hasMathTypeStandalone
                        ? standalone.Generated
                        : null,
                    MathTypeStandaloneCompoundFile = hasMathTypeStandalone
                        ? standalone.CompoundFile
                        : null,
                    MathTypeStandaloneSemanticSignature = hasMathTypeStandalone
                        ? standalone.SemanticSignature
                        : null,
                });
            }
            WriteRedrawAcceptanceLog(
                $"redraw-phase prepareTargetsMs={redrawPhaseWatch.ElapsedMilliseconds - phaseStartMilliseconds} "
                + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds} prepared={prepared.Count}");

            if (streamed is null && prepared.Count == 0)
            {
                var notRedrawn = skippedTargets.Count + batchFailures.Sum(item => item.FormulaCount);
                WriteRedrawAcceptanceLog(
                    $"redraw-complete formulas=0 unique=0 skipped={notRedrawn} "
                    + "renderAverageMs=0 renderMaxMs=0 insertTotalMs=0 insertMaxMs=0");
                SetStatus(T(
                    $"LaTeX 重绘未转换任何公式：{notRedrawn} 个公式无法重绘，均已保留原 LaTeX。",
                    $"LaTeX redraw converted no formulas: {notRedrawn} formula(s) could not be redrawn and keep their original LaTeX."));
                progress.Dispose();
                await ShowLatexRedrawFailuresAsync(
                        dispatcher,
                        skippedTargets,
                        batchFailures)
                    .ConfigureAwait(false);
                _ = CleanupConverterSessionsBestEffortAsync(
                    client,
                    converterSessionIds.ToArray(),
                    lifetime.Token);
                return;
            }

            if (streamed is null)
            {
                plan.Targets = plan.Targets
                    .Where(target => prepared.ContainsKey(target.Id))
                    .ToList();
                SetStatus(T("公式渲染完成，正在原位写入 Word…",
                    "Formulas rendered. Writing them into Word in place…"));
            }
            BeginFormulaFormatMutation();
            phaseStartMilliseconds = redrawPhaseWatch.ElapsedMilliseconds;
            WordLatexRedrawResult result;
            try
            {
                result = await dispatcher.InvokeAsync(
                        () => streamed is null
                            ? service.ApplyLatexRedrawPlan(plan, prepared)
                            : service.ApplyLatexRedrawPlan(plan, streamed))
                    .ConfigureAwait(false);
            }
            finally
            {
                EndFormulaFormatMutation();
                if (streamProducer is not null)
                {
                    // After a complete write every target was taken and the
                    // producer is done; after an aborted write stop rendering
                    // formulas nobody will take, then observe the outcome.
                    streamCancel.Cancel();
                    try
                    {
                        await streamProducer.ConfigureAwait(false);
                    }
                    catch (Exception error) when (error is not OperationCanceledException)
                    {
                        // The producer records its own failure for the formulas
                        // it did not reach; this only observes the task.
                        WriteRedrawAcceptanceLog($"render-stream-observed error={error.GetType().Name}: {error.Message}");
                    }
                    catch (OperationCanceledException ignored)
                    {
                        IgnoredErrors.Ignore(ignored);
                    }
                    streamed?.Dispose();
                }
            }
            foreach (var failure in result.Failures)
            {
                var failedTarget = plan.Targets.FirstOrDefault(
                    target => string.Equals(
                        target.Id,
                        failure.TargetId,
                        StringComparison.Ordinal));
                // A formula of a failed render batch is counted once, in
                // batchFailures, instead of repeating the batch's reason.
                if (failedTarget is not null
                    && !batchFailedTargetIds.Contains(failure.TargetId))
                    skippedTargets.Add((failedTarget, failure.Error));
                WriteRedrawAcceptanceLog(
                    $"apply-skipped targetId={failure.TargetId} "
                    + $"latex={failure.Latex} error={failure.Error}");
            }
            foreach (var warning in result.Warnings)
                WriteRedrawAcceptanceLog($"apply-warning {warning}");

            WriteRedrawAcceptanceLog(
                $"redraw-phase wordApplyMs={redrawPhaseWatch.ElapsedMilliseconds - phaseStartMilliseconds} "
                + $"elapsedMs={redrawPhaseWatch.ElapsedMilliseconds} "
                + $"sourceMutationTotalMs={result.TotalSourceMutationMilliseconds} "
                + $"insertTotalMs={result.TotalInsertMilliseconds} "
                + string.Join(
                    " ",
                    result.BatchTimings.Select(item =>
                        $"apply.{item.Key}Ms={item.Value}")));
            for (var timingIndex = 0;
                 timingIndex < result.InsertMilliseconds.Count;
                 timingIndex++)
            {
                if (timingIndex < result.SourceMutationMilliseconds.Count)
                {
                    WriteRedrawAcceptanceLog(
                        $"source-mutation-timing index={timingIndex + 1}/{result.InsertMilliseconds.Count} "
                        + $"elapsedMs={result.SourceMutationMilliseconds[timingIndex]}");
                }
                WriteRedrawAcceptanceLog(
                    $"insert-timing index={timingIndex + 1}/{result.InsertMilliseconds.Count} "
                    + $"elapsedMs={result.InsertMilliseconds[timingIndex]}");
                if (timingIndex < result.InsertMetricDetails.Count
                    && !string.IsNullOrWhiteSpace(
                        result.InsertMetricDetails[timingIndex]))
                {
                    WriteRedrawAcceptanceLog(
                        $"insert-metrics index={timingIndex + 1}/{result.InsertMilliseconds.Count} "
                        + result.InsertMetricDetails[timingIndex]);
                }
            }
            if (!string.IsNullOrWhiteSpace(result.FinalizationMetricDetail))
                WriteRedrawAcceptanceLog("finalization-metrics " + result.FinalizationMetricDetail);
            // Converter sessions are temporary render workspaces. The Word
            // transaction is already committed, so do not serialize one local
            // completion request per formula on the user-visible redraw path.
            // Format conversion uses the same batched best-effort cleanup model.
            _ = CleanupConverterSessionsBestEffortAsync(
                client,
                converterSessionIds.ToArray(),
                lifetime.Token);
            var uniqueRenderCount = Math.Max(1, rendered.Count);
            var averageRenderMilliseconds = totalRenderMilliseconds / uniqueRenderCount;
            WriteRedrawAcceptanceLog(
                $"redraw-complete formulas={result.FormulaCount} unique={rendered.Count} "
                + $"skipped={skippedTargets.Count} unnumberedInTables={result.UnnumberedInTables} "
                + $"renderAverageMs={averageRenderMilliseconds} renderMaxMs={maxRenderMilliseconds} "
                + $"insertTotalMs={result.TotalInsertMilliseconds} insertMaxMs={result.MaxInsertMilliseconds} "
                + $"sourceMutationTotalMs={result.TotalSourceMutationMilliseconds} "
                + $"sourceMutationMaxMs={(result.SourceMutationMilliseconds.Count == 0 ? 0 : result.SourceMutationMilliseconds.Max())}");
            var notRedrawnCount = skippedTargets.Count + batchFailures.Sum(item => item.FormulaCount);
            var performanceSuffix = maxRenderMilliseconds <= 250
                ? T($"渲染最大 {maxRenderMilliseconds} ms/公式",
                    $"slowest render {maxRenderMilliseconds} ms/formula")
                : T($"渲染最大 {maxRenderMilliseconds} ms/公式（本机超过 250 ms 目标）",
                    $"slowest render {maxRenderMilliseconds} ms/formula (above the 250 ms target on this PC)");
            var skippedSuffix = notRedrawnCount == 0
                ? string.Empty
                : T($"；{notRedrawnCount} 个无法重绘的公式已保留原 LaTeX",
                    $"; {notRedrawnCount} formula(s) could not be redrawn and keep their original LaTeX");
            var warningSuffix = result.Warnings.Count == 0
                ? string.Empty
                : T($"；另有 {result.Warnings.Count} 个收尾警告",
                    $"; {result.Warnings.Count} finalization warning(s)");
            var tableSuffix = result.UnnumberedInTables == 0
                ? string.Empty
                : T($"；表格中的 {result.UnnumberedInTables} 个行间公式不编号",
                    $"; {result.UnnumberedInTables} display formula(s) in tables are not numbered");
            SetStatus(T(
                $"LaTeX 重绘完成：{result.FormulaCount} 个公式已转换为 {modeLabel}{tableSuffix}{skippedSuffix}{warningSuffix}；{performanceSuffix}。",
                $"LaTeX redraw finished: {result.FormulaCount} formula(s) converted to {modeLabel}{tableSuffix}{skippedSuffix}{warningSuffix}; {performanceSuffix}."));
            progress.Dispose();
            await ShowLatexRedrawFailuresAsync(
                    dispatcher,
                    skippedTargets,
                    batchFailures,
                    result.Warnings)
                .ConfigureAwait(false);
        }
        catch (Exception error) when (IsUserCancellation(error, lifetime.Token))
        {
            // Only the operation's own token is a cancellation.
            WriteRedrawAcceptanceLog("redraw-cancelled " + error);
            SetStatus(T("VisualTeX LaTeX 重绘已取消。", "VisualTeX LaTeX redraw was cancelled."));
        }
        catch (Exception error)
        {
            WriteRedrawAcceptanceLog("redraw-failed " + error);
            // A stop part-way reports its cause plus what was already done.
            var aborted = error as WordLatexRedrawAbortedException;
            var failureMessage = OfficePluginLanguage.FormatOperationError(
                aborted?.InnerException ?? error,
                "VisualTeX LaTeX 重绘失败",
                "VisualTeX LaTeX redraw failed");
            var report = new StringBuilder(failureMessage);
            var statusMessage = failureMessage;
            IReadOnlyList<string> abortWarnings = Array.Empty<string>();
            if (aborted is not null)
            {
                report.Append("\r\n\r\n");
                report.Append(T(
                    $"重绘在这个公式处停止：{WordFormulaRenderException.Excerpt(aborted.StoppedAt.Latex, 160)}",
                    $"The redraw stopped at this formula: {WordFormulaRenderException.Excerpt(aborted.StoppedAt.Latex, 160)}"));
                report.Append("\r\n");
                report.Append(T(
                    $"停止前已有 {aborted.Partial.FormulaCount} 个公式重绘完成，并保留在文档中；{aborted.NotAttempted} 个公式没有处理，保留原 LaTeX。",
                    $"{aborted.Partial.FormulaCount} formula(s) had already been redrawn and remain in the document; {aborted.NotAttempted} formula(s) were not processed and keep their original LaTeX."));
                statusMessage += T(
                    $"（停止前已重绘 {aborted.Partial.FormulaCount} 个公式）",
                    $" ({aborted.Partial.FormulaCount} formula(s) had already been redrawn)");
                foreach (var failure in aborted.Partial.Failures)
                {
                    var failedTarget = redrawPlan?.Targets.FirstOrDefault(target =>
                        string.Equals(target.Id, failure.TargetId, StringComparison.Ordinal));
                    if (failedTarget is not null
                        && !batchFailedTargetIds.Contains(failure.TargetId))
                        skippedTargets.Add((failedTarget, failure.Error));
                }
                abortWarnings = aborted.Partial.Warnings;
            }
            var skippedText = BuildLatexRedrawFailureText(
                skippedTargets,
                batchFailures,
                abortWarnings,
                stopped: true);
            if (!string.IsNullOrEmpty(skippedText))
            {
                report.Append("\r\n\r\n");
                report.Append(skippedText);
            }
            foreach (var sessionId in converterSessionIds)
            {
                try
                {
                    await client.FailAsync(sessionId, failureMessage, CancellationToken.None)
                        .ConfigureAwait(false);
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
            SetStatus(statusMessage);
            if (!string.Equals(
                    Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                    "1",
                    StringComparison.Ordinal))
            {
                progress.Dispose();
                var reportText = report.ToString();
                try
                {
                    await dispatcher.InvokeAsync(() =>
                    {
                        AutomationMessageBox.Show(
                            reportText,
                            RedrawTitle,
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Error);
                        return true;
                    }).ConfigureAwait(false);
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
        }
        finally
        {
            foreach (var preview in mathTypePreviews.Values.Distinct())
                preview.Dispose();
            foreach (var template in rendered.Values)
            {
                TryDeleteFile(template.EmfPath);
                TryDeleteFile(template.SvgPath);
                TryDeleteFile(template.PngPath);
            }
            progress.Dispose();
            _operationGate.Release();
        }
    }

    private static string RedrawTitle => T("VisualTeX LaTeX 重绘", "VisualTeX LaTeX Redraw");

    private async Task ShowLatexRedrawFailuresAsync(
        OfficeUiDispatcher dispatcher,
        IReadOnlyList<(WordLatexRedrawTarget Target, string Error)> failures,
        IReadOnlyList<(string Reason, int FormulaCount)> batchFailures,
        IReadOnlyList<string>? warnings = null)
    {
        warnings ??= Array.Empty<string>();
        if ((failures.Count == 0 && batchFailures.Count == 0 && warnings.Count == 0)
            || string.Equals(
                Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                "1",
                StringComparison.Ordinal))
            return;

        var message = BuildLatexRedrawFailureText(
            failures,
            batchFailures,
            warnings,
            stopped: false);
        try
        {
            await dispatcher.InvokeAsync(() =>
            {
                AutomationMessageBox.Show(
                    message,
                    RedrawTitle,
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
                return true;
            }).ConfigureAwait(false);
        }
        catch (Exception ignored)
        {
            // Redraw has already finished. A transient UI notification failure
            // must not turn successful document mutations into an operation error.
            IgnoredErrors.Ignore(ignored);
        }
    }

    /// <summary>
    /// The formulas a redraw could not process, each with its own reason (shown
    /// first and in full, the LaTeX shortened beneath it), failed render batches
    /// once each with the number of formulas they covered, and warnings. Empty
    /// when there is nothing to report.
    /// </summary>
    private static string BuildLatexRedrawFailureText(
        IReadOnlyList<(WordLatexRedrawTarget Target, string Error)> failures,
        IReadOnlyList<(string Reason, int FormulaCount)> batchFailures,
        IReadOnlyList<string> warnings,
        bool stopped)
    {
        static string OneLine(string? value, int maximum)
        {
            var normalized = (value ?? string.Empty)
                .Replace("\r\n", " ")
                .Replace("\r", " ")
                .Replace("\n", " ")
                .Trim();
            return normalized.Length <= maximum
                ? normalized
                : normalized.Substring(0, maximum) + "…";
        }

        const int maximumFailures = 12;
        const int maximumWarnings = 6;
        var parts = new List<string>();

        // Batches with the same reason (e.g. VisualTeX stopped answering) are
        // one line with the total number of formulas they covered.
        var batchGroups = batchFailures
            .Where(item => item.FormulaCount > 0)
            .GroupBy(item => item.Reason, StringComparer.Ordinal)
            .Select(group => (Reason: group.Key, Count: group.Sum(item => item.FormulaCount)))
            .ToArray();
        if (batchGroups.Length > 0)
        {
            parts.Add(string.Join(
                "\r\n\r\n",
                batchGroups.Select(group => T(
                    $"{group.Count} 个公式因所在的整批渲染失败而没有重绘，原 LaTeX 已保留。原因：{group.Reason}",
                    $"{group.Count} formula(s) were not redrawn because their render batch failed; their original LaTeX was kept. Reason: {group.Reason}"))));
        }

        if (failures.Count > 0)
        {
            var lines = failures
                .Take(maximumFailures)
                .Select((failure, index) =>
                    $"{index + 1}. {OneLine(failure.Error, 600)}\r\n"
                    + $"   LaTeX: {OneLine(failure.Target.Latex, 100)}");
            var header = stopped
                ? T($"以下 {failures.Count} 个公式在停止前已被跳过，原 LaTeX 已保留：",
                    $"{failures.Count} formula(s) had been skipped before the stop; their original LaTeX was kept:")
                : T($"以下 {failures.Count} 个公式无法重绘，原 LaTeX 已保留；其余公式已继续处理：",
                    $"{failures.Count} formula(s) could not be redrawn; their original LaTeX was kept and the remaining formulas continued:");
            parts.Add(
                header
                + "\r\n\r\n"
                + string.Join("\r\n\r\n", lines)
                + (failures.Count > maximumFailures
                    ? "\r\n\r\n" + T(
                        $"……另有 {failures.Count - maximumFailures} 个失败的公式未列出。",
                        $"…and {failures.Count - maximumFailures} more failed formula(s) not listed.")
                    : string.Empty));
        }

        if (warnings.Count > 0)
        {
            var lines = warnings
                .Take(maximumWarnings)
                .Select((warning, index) => $"{index + 1}. {OneLine(warning, 600)}");
            parts.Add(
                T("收尾警告：", "Finalization warning(s):")
                + "\r\n\r\n"
                + string.Join("\r\n", lines)
                + (warnings.Count > maximumWarnings
                    ? "\r\n" + T(
                        $"……另有 {warnings.Count - maximumWarnings} 条警告未列出。",
                        $"…and {warnings.Count - maximumWarnings} more warning(s) not listed.")
                    : string.Empty));
        }

        return string.Join("\r\n\r\n", parts);
    }

    private async Task ConvertFormulaObjectsToLatexAsync(
        bool wholeDocument,
        string objectMode)
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var lifetime = _lifetime;
        if (dispatcher is null
            || service is null
            || lifetime is null
            || lifetime.IsCancellationRequested)
            return;

        if (!await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T("VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Try again in a moment."));
            return;
        }

        var progress = await dispatcher.InvokeAsync(
            () => BeginOperationProgress(
                T("VisualTeX 公式转为 LaTeX", "VisualTeX Equation to LaTeX"), service)).ConfigureAwait(false);

        var modeLabel = string.Equals(
            objectMode,
            FormulaOleContract.NativeOleMode,
            StringComparison.Ordinal)
            ? "VisualTeX OLE"
            : string.Equals(
                objectMode,
                FormulaOleContract.MathTypeOleMode,
                StringComparison.Ordinal)
                ? "MathType"
                : "Word OMML";
        try
        {
            var count = await dispatcher.InvokeAsync(
                    () => service.CountFormulaObjectsForLatex(
                        wholeDocument,
                        objectMode))
                .ConfigureAwait(false);
            if (count == 0)
                throw new InvalidDataException(
                    wholeDocument
                        ? T($"当前 Word 文档中没有找到 {modeLabel} 公式。",
                            $"No {modeLabel} equations were found in the current Word document.")
                        : T($"所选内容中没有找到 {modeLabel} 公式。",
                            $"No {modeLabel} equations were found in the current selection."));

            if (wholeDocument
                && !string.Equals(
                    Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                    "1",
                    StringComparison.Ordinal))
            {
                progress.Dispose();
                var confirmed = await dispatcher.InvokeAsync(() =>
                    AutomationMessageBox.Show(
                        progress.Owner,
                        T(
                            $"将把当前文档中的 {count} 个 {modeLabel} 公式原位恢复为 LaTeX 代码。\r\n\r\n另一种公式对象不会被修改；该操作可通过一次 Ctrl+Z 整体撤销。是否继续？",
                            $"Restore {count} {modeLabel} equations in the current document to LaTeX source in place?\r\n\r\nOther equation object types will not be changed. The operation can be undone with a single Ctrl+Z."),
                        T("VisualTeX 公式转为 LaTeX", "VisualTeX Equation to LaTeX"),
                        System.Windows.Forms.MessageBoxButtons.YesNo,
                        System.Windows.Forms.MessageBoxIcon.Question,
                        System.Windows.Forms.MessageBoxDefaultButton.Button2)
                    == System.Windows.Forms.DialogResult.Yes).ConfigureAwait(false);
                if (!confirmed)
                {
                    SetStatus(T($"已取消全文 {modeLabel} 公式转为 LaTeX，Word 文档未修改。",
                        $"Converting all {modeLabel} equations to LaTeX was cancelled. The Word document was not changed."));
                    return;
                }
                progress = await dispatcher.InvokeAsync(
                    () => BeginOperationProgress(
                        T("VisualTeX 公式转为 LaTeX", "VisualTeX Equation to LaTeX"),
                        service,
                        T("正在准备恢复 LaTeX…", "Preparing to restore LaTeX…"))).ConfigureAwait(false);
            }

            WriteRedrawAcceptanceLog(
                $"formula-to-latex-start scope={(wholeDocument ? "document" : "selection")} "
                + $"mode={objectMode} formulas={count}");
            SetStatus(T($"正在把 {count} 个 {modeLabel} 公式恢复为 LaTeX 代码…",
                $"Restoring {count} {modeLabel} equation(s) to LaTeX source…"));
            var result = await dispatcher.InvokeAsync(
                    () => service.ConvertFormulaObjectsToLatex(
                        wholeDocument,
                        objectMode))
                .ConfigureAwait(false);
            WriteRedrawAcceptanceLog(
                $"formula-to-latex-complete scope={(wholeDocument ? "document" : "selection")} "
                + $"mode={objectMode} formulas={result.FormulaCount} skipped={result.Skipped.Count}");
            if (result.Skipped.Count == 0)
            {
                SetStatus(T(
                    $"公式转为 LaTeX 完成：{result.FormulaCount} 个 {modeLabel} 公式已恢复为源码。",
                    $"Equation to LaTeX finished: {result.FormulaCount} {modeLabel} equation(s) were restored to source."));
            }
            else
            {
                var summary = T(
                    $"公式转为 LaTeX 完成：{result.FormulaCount} 个 {modeLabel} 公式已恢复为源码，{result.Skipped.Count} 个无法读取，保持原样。",
                    $"Equation to LaTeX finished: {result.FormulaCount} {modeLabel} equation(s) were restored to source; {result.Skipped.Count} could not be read and were left as they are.");
                SetStatus(summary);
                if (!string.Equals(Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"), "1", StringComparison.Ordinal))
                {
                    var details = string.Join("\r\n", result.Skipped.OrderBy(item => item.Ordinal).Take(15).Select(item =>
                        T($"第 {item.Ordinal} 个公式：{item.Reason}", $"Equation {item.Ordinal}: {item.Reason}")));
                    progress.Dispose();
                    await dispatcher.InvokeAsync(() =>
                    {
                        AutomationMessageBox.Show(
                            summary + "\r\n\r\n" + details,
                            T("VisualTeX 公式转为 LaTeX", "VisualTeX Equation to LaTeX"),
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Warning);
                        return true;
                    }).ConfigureAwait(false);
                }
            }
        }
        catch (Exception error) when (IsUserCancellation(error, lifetime.Token))
        {
            WriteRedrawAcceptanceLog("formula-to-latex-cancelled " + error);
            SetStatus(T("VisualTeX 公式转为 LaTeX 已取消。", "VisualTeX equation-to-LaTeX conversion was cancelled."));
        }
        catch (Exception error)
        {
            WriteRedrawAcceptanceLog("formula-to-latex-failed " + error);
            var failureMessage = OfficePluginLanguage.FormatOperationError(
                error,
                "VisualTeX 公式转为 LaTeX 失败",
                "VisualTeX equation-to-LaTeX conversion failed");
            SetStatus(failureMessage);
            if (!string.Equals(
                    Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                    "1",
                    StringComparison.Ordinal))
            {
                try
                {
                    await dispatcher.InvokeAsync(() =>
                    {
                        AutomationMessageBox.Show(
                            failureMessage,
                            T("VisualTeX 公式转为 LaTeX", "VisualTeX Equation to LaTeX"),
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Error);
                        return true;
                    }).ConfigureAwait(false);
                }
                catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            }
        }
        finally { progress.Dispose(); _operationGate.Release(); }
    }

    private async Task BulkImportAsync()
    {
        WriteBulkAcceptanceLog("bulk-import-start");
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var client = SessionClient;
        var application = _application;
        var lifetime = _lifetime;
        if (dispatcher is null
            || service is null
            || client is null
            || application is null
            || lifetime is null
            || lifetime.IsCancellationRequested)
            return;

        if (!await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T("VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Try again in a moment."));
            return;
        }

        using var progress = await dispatcher.InvokeAsync(
            () => BeginOperationProgress(T("VisualTeX 批量导入", "VisualTeX Bulk Import"), service)).ConfigureAwait(false);

        var rendered = new Dictionary<string, RenderedWordBulkFormulaTemplate>(
            StringComparer.Ordinal);
        var prepared = new Dictionary<string, PreparedWordBulkFormula>(
            StringComparer.Ordinal);
        var mathTypePreviews =
            new Dictionary<string, MathTypeNativePreviewRenderer.Result>(
                StringComparer.Ordinal);
        var mathTypeStandalone =
            new Dictionary<string, (
                MathTypeMtefCodec.RewriteResult Generated,
                byte[] CompoundFile,
                string SemanticSignature)>(
                StringComparer.Ordinal);
        var ownedSessionIds = new List<string>();
        var operationStopwatch = Stopwatch.StartNew();
        var operationGateHeld = true;
        void ReleaseOperationGate()
        {
            if (!operationGateHeld) return;
            operationGateHeld = false;
            progress.Dispose();
            _operationGate.Release();
            WriteBulkAcceptanceLog("bulk-operation-gate-released");
        }
        try
        {
            var selection = await dispatcher.InvokeAsync(service.ReadSelection)
                .ConfigureAwait(false);
            if (selection.ReadOnly)
                throw new UnauthorizedAccessException(T("当前 Word 文档为只读状态。", "The current Word document is read-only."));
            var sourceDocumentId = selection.DocumentId;
            var fontSizePt = FormulaFontSize.Normalize(
                await dispatcher.InvokeAsync(service.ReadCurrentTypingFontSize)
                    .ConfigureAwait(false));
            var resolvedImport = await ResolveBulkImportDocumentAsync(
                    client,
                    sourceDocumentId,
                    selection.ObjectId,
                    fontSizePt,
                    ownedSessionIds.Add,
                    lifetime.Token)
                .ConfigureAwait(false);
            var document = resolvedImport.Document;
            if (document is null)
            {
                WriteBulkAcceptanceLog("bulk-import-cancelled-no-document");
                SetStatus(T("已取消批量导入，Word 文档未修改。", "Bulk import was cancelled. The Word document was not changed."));
                return;
            }

            WriteBulkAcceptanceLog(
                $"parsed blocks={document.Blocks.Count} formulas={document.FormulaCount} "
                + $"mode={document.FormulaObjectMode} fontSizePt={fontSizePt:0.##}");
            SetStatus(
                T($"正在准备批量导入：{document.Blocks.Count} 个块，{document.FormulaCount} 个公式…",
                    $"Preparing bulk import: {document.Blocks.Count} block(s), {document.FormulaCount} formula(s)…"));
            await client.EnsureHealthyAsync(lifetime.Token).ConfigureAwait(false);
            await client.PrewarmConverterAsync(lifetime.Token).ConfigureAwait(false);
            var formulaRuns = document.Blocks
                .SelectMany(block => block.Runs)
                .Where(run => run.IsFormula)
                .ToList();
            var objectMode = document.FormulaObjectMode switch
            {
                WordBulkFormulaObjectMode.Ole => FormulaOleContract.NativeOleMode,
                WordBulkFormulaObjectMode.MathType => FormulaOleContract.MathTypeOleMode,
                _ => FormulaOleContract.WordOmmlMode,
            };
            var mathTypeNumberPosition = string.Equals(
                    objectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal)
                ? await dispatcher.InvokeAsync(
                        service.GetMathTypeNumberPositionPreference)
                    .ConfigureAwait(false)
                : "right";
            var pendingKeys = new HashSet<string>(StringComparer.Ordinal);
            var formulaKeys = new Dictionary<string, string>(StringComparer.Ordinal);
            var pendingTemplates = new List<(
                string Key,
                WordBulkRun Run,
                CreateVstoSessionRequest Request)>();

            for (var index = 0; index < formulaRuns.Count; index++)
            {
                lifetime.Token.ThrowIfCancellationRequested();
                var run = formulaRuns[index];
                var runFontSizePt = BulkRunFontSize(run, fontSizePt);
                var key = string.Join(
                    "\u001F",
                    objectMode,
                    run.DisplayMode,
                    runFontSizePt.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    run.Latex,
                    run.EquationTag ?? string.Empty);
                formulaKeys.Add(run.Id, key);
                if (rendered.ContainsKey(key) || !pendingKeys.Add(key))
                    continue;

                WriteBulkAcceptanceLog(
                    $"render-prepare index={index + 1}/{formulaRuns.Count} "
                    + $"display={run.DisplayMode} latex={run.Latex}");
                pendingTemplates.Add((
                    key,
                    run,
                    CreateBulkFormulaConversionRequest(
                        run,
                        objectMode,
                        sourceDocumentId,
                        runFontSizePt)));
            }

            if (pendingTemplates.Count > 0)
            {
                WriteBulkAcceptanceLog(
                    $"render-batch-start unique={pendingTemplates.Count} total={formulaRuns.Count}");
                SetStatus(T($"正在批量渲染 {pendingTemplates.Count} 个不同的公式…",
                    $"Rendering {pendingTemplates.Count} distinct formula(s)…"));
                var renderStopwatch = Stopwatch.StartNew();
                // Ephemeral render jobs (as format conversion uses): no Session
                // file, fsync or 16 ms poll per formula. The next chunk renders in
                // the companion while this chunk's previews are materialized.
                const int RenderChunkSize = 20;
                Task<RenderBatchResult>? SubmitChunk(int offset) =>
                    offset >= pendingTemplates.Count
                        ? null
                        : client.RenderBatchAsync(
                            pendingTemplates
                                .Skip(offset)
                                .Take(RenderChunkSize)
                                .Select(item => new RenderBatchItemRequest
                                {
                                    Id = item.Run.Id,
                                    Request = item.Request,
                                })
                                .ToList(),
                            TimeSpan.FromMinutes(3),
                            lifetime.Token);
                var nextChunk = SubmitChunk(0);
                for (var offset = 0; offset < pendingTemplates.Count; offset += RenderChunkSize)
                {
                    lifetime.Token.ThrowIfCancellationRequested();
                    var chunk = pendingTemplates
                        .Skip(offset)
                        .Take(RenderChunkSize)
                        .ToArray();
                    var batch = await nextChunk!.ConfigureAwait(false);
                    nextChunk = SubmitChunk(offset + RenderChunkSize);
                    var materialized = MaterializeBulkFormulaTemplates(
                        client,
                        chunk
                            .Select((item, position) => (item.Run, batch.Items[position].Session))
                            .ToList(),
                        objectMode);
                    for (var position = 0; position < chunk.Length; position++)
                    {
                        var pending = chunk[position];
                        var completedSession = batch.Items[position].Session;
                        if (materialized[position].Error is { } materializeError)
                            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(materializeError).Throw();
                        var template = materialized[position].Template!;
                        rendered.Add(pending.Key, template);
                        WriteBulkAcceptanceLog(
                            $"render-batch-item itemId={pending.Run.Id} "
                            + $"status={completedSession.Status} display={pending.Run.DisplayMode}");
                    }
                    SetStatus(T($"正在批量渲染公式 {Math.Min(offset + RenderChunkSize, pendingTemplates.Count)}/{pendingTemplates.Count}…",
                        $"Rendering formulas {Math.Min(offset + RenderChunkSize, pendingTemplates.Count)}/{pendingTemplates.Count}…"));
                }
                renderStopwatch.Stop();
                WriteBulkAcceptanceLog(
                    $"render-batch-complete unique={pendingTemplates.Count} "
                    + $"elapsedMs={renderStopwatch.ElapsedMilliseconds}");
            }

            if (string.Equals(
                    objectMode,
                    FormulaOleContract.MathTypeOleMode,
                    StringComparison.Ordinal))
            {
                var nativePreviewAvailable = MathTypeNativePreviewRenderer.IsAvailable;
                if (!nativePreviewAvailable)
                {
                    throw new InvalidOperationException(MathTypeNativePreviewRenderer.UnavailableMessage);
                }
                else
                {
                    SetStatus(T($"正在批量生成 {formulaRuns.Count} 个 MathType 原生预览…",
                        $"Generating {formulaRuns.Count} native MathType previews…"));
                    var nativePreviewInputs =
                        new Dictionary<string, byte[]>(StringComparer.Ordinal);
                    foreach (var item in rendered)
                    {
                        var standalone =
                            WordFormulaOle.PrepareStandaloneMathTypeOleData(
                                item.Value.MathMl,
                                string.Equals(
                                    item.Value.Session.DisplayMode,
                                    "inline",
                                    StringComparison.OrdinalIgnoreCase),
                                item.Value.Session.FontSizePt,
                                item.Value.Session.ToMetadata().Latex);
                        mathTypeStandalone[item.Key] = standalone;
                        nativePreviewInputs[item.Key] = standalone.Generated.Mtef;
                    }

                    var nativePreviewRoot = rendered.Values
                        .Select(template => string.IsNullOrWhiteSpace(template.EmfPath)
                            ? null
                            : Path.GetDirectoryName(template.EmfPath))
                        .FirstOrDefault(path => !string.IsNullOrWhiteSpace(path))
                        ?? Path.GetTempPath();
                    var nativePreviewWatch = Stopwatch.StartNew();
                    var renderedAllNativePreviews =
                        MathTypeNativePreviewRenderer.TryRenderBatchWithRetry(
                            nativePreviewInputs,
                            nativePreviewRoot,
                            out var nativePreviews);
                    var missingPreviewKeys = rendered.Keys
                        .Where(key => !nativePreviews.ContainsKey(key))
                        .ToArray();
                    if (!renderedAllNativePreviews || missingPreviewKeys.Length > 0)
                    {
                        foreach (var preview in nativePreviews.Values)
                            preview.Dispose();
                        nativePreviewWatch.Stop();
                        string? LatexOf(string key) => rendered.TryGetValue(key, out var template)
                            ? template.Session.ToMetadata().Latex
                            : null;
                        foreach (var failure in MathTypeNativePreviewRenderer.LastFailures)
                            WriteBulkAcceptanceLog(
                                $"mathtype-native-preview-failed reason={failure.Value} latex={LatexOf(failure.Key)}");
                        throw new InvalidOperationException(
                            MathTypeNativePreviewRenderer.DescribeFailures(LatexOf));
                    }
                    else
                    {
                        foreach (var preview in nativePreviews)
                            mathTypePreviews.Add(preview.Key, preview.Value);
                        nativePreviewWatch.Stop();
                        WriteBulkAcceptanceLog(
                            $"mathtype-native-preview-batch templates={nativePreviews.Count} "
                            + $"formulas={formulaRuns.Count} elapsedMs={nativePreviewWatch.ElapsedMilliseconds}");
                    }
                }
            }

            foreach (var run in formulaRuns)
            {
                var key = formulaKeys[run.Id];
                var template = rendered[key];
                var independentSession = CloneBulkFormulaSession(
                    template.Session,
                    run,
                    sourceDocumentId,
                    BulkRunFontSize(run, fontSizePt),
                    objectMode,
                    mathTypeNumberPosition);
                var mathTypePreview = mathTypePreviews.TryGetValue(key, out var preview)
                    ? preview
                    : null;
                var hasMathTypeStandalone =
                    mathTypeStandalone.TryGetValue(
                        key,
                        out var standalone);
                prepared.Add(run.Id, new PreparedWordBulkFormula
                {
                    Run = run,
                    Session = independentSession,
                    MathMl = template.MathMl,
                    PngPath = template.PngPath,
                    EmfPath = template.EmfPath,
                    MathTypeNativePreview = mathTypePreview,
                    MathTypeNativePreviewAttempted = string.Equals(
                        objectMode,
                        FormulaOleContract.MathTypeOleMode,
                        StringComparison.Ordinal),
                    MathTypeStandaloneGenerated = hasMathTypeStandalone
                        ? standalone.Generated
                        : null,
                    MathTypeStandaloneCompoundFile = hasMathTypeStandalone
                        ? standalone.CompoundFile
                        : null,
                    MathTypeStandaloneSemanticSignature = hasMathTypeStandalone
                        ? standalone.SemanticSignature
                        : null,
                });
            }

            SetStatus(T("公式渲染完成，正在写入 Word…", "Formulas rendered. Writing into Word…"));
            var insertStopwatch = Stopwatch.StartNew();
            // Like redraw/conversion/insert: the import's own typing and caret moves
            // are not user selections. Without the guard every TypeText ran the
            // full selection-change handler (OLE probes, caret normalization,
            // paste-repair scheduling): ~500 callbacks for a 200-formula import.
            BeginFormulaFormatMutation();
            WordBulkInsertResult result;
            try
            {
                result = await dispatcher.InvokeAsync(() =>
                        service.InsertBulkDocument(
                            document,
                            prepared,
                            sourceDocumentId,
                            selection.ObjectId))
                    .ConfigureAwait(false);
            }
            finally
            {
                EndFormulaFormatMutation();
            }
            insertStopwatch.Stop();
            WriteBulkAcceptanceLog(
                $"bulk-insert-complete blocks={result.BlockCount} "
                + $"formulas={result.FormulaCount} elapsedMs={insertStopwatch.ElapsedMilliseconds}");
            operationStopwatch.Stop();
            WriteBulkAcceptanceLog(
                $"bulk-import-complete blocks={result.BlockCount} formulas={result.FormulaCount} "
                + $"elapsedMs={operationStopwatch.ElapsedMilliseconds}");
            SetStatus(
                T($"批量导入完成：{result.BlockCount} 个内容块，{result.FormulaCount} 个独立公式；"
                    + $"耗时 {operationStopwatch.Elapsed.TotalSeconds:0.0} 秒。",
                  $"Bulk import finished: {result.BlockCount} block(s), {result.FormulaCount} formula(s); "
                    + $"took {operationStopwatch.Elapsed.TotalSeconds:0.0} s."));

            // Session finalization and temporary-file cleanup are companion-side
            // bookkeeping. They must never keep Word's single-operation gate
            // locked after the document has already been modified successfully.
            // A stalled local PATCH previously made every later Ribbon command
            // report that another Word operation was still running forever.
            ReleaseOperationGate();
            try
            {
                await FinalizeOfficeSessionsAsync(client, ownedSessionIds, completed: true, error: null)
                    .ConfigureAwait(false);
            }
            catch (Exception completionError)
            {
                var message = OfficePluginLanguage.FormatOperationError(
                    completionError,
                    "Word 批量导入已完成，但未能向 VisualTeX 记录会话完成状态",
                    "Word bulk import finished, but its completion could not be recorded in VisualTeX");
                WriteBulkAcceptanceLog("bulk-import-session-finalization-failed " + completionError);
                SetStatus(message);
                await ShowBulkImportMessageAsync(dispatcher, message, warning: true).ConfigureAwait(false);
            }
        }
        catch (Exception error) when (IsUserCancellation(error, lifetime.Token))
        {
            var reported = await RecordSessionFailureAsync(client, ownedSessionIds, error).ConfigureAwait(false);
            WriteBulkAcceptanceLog("bulk-import-cancelled " + reported);
            SetStatus(ReferenceEquals(reported, error)
                ? T("VisualTeX 批量导入已取消。", "VisualTeX bulk import was cancelled.")
                : OfficePluginLanguage.FormatOperationError(
                    reported,
                    "VisualTeX 批量导入已取消",
                    "VisualTeX bulk import was cancelled"));
        }
        catch (Exception error)
        {
            var reported = await RecordSessionFailureAsync(client, ownedSessionIds, error).ConfigureAwait(false);
            WriteBulkAcceptanceLog("bulk-import-failed " + reported);
            var failureMessage = OfficePluginLanguage.FormatOperationError(
                reported,
                "VisualTeX 批量导入失败",
                "VisualTeX bulk import failed");
            SetStatus(failureMessage);
            ReleaseOperationGate();
            await ShowBulkImportMessageAsync(dispatcher, failureMessage, warning: false).ConfigureAwait(false);
        }
        finally
        {
            ReleaseOperationGate();
            foreach (var template in rendered.Values)
            {
                TryDeleteFile(template.EmfPath);
                TryDeleteFile(template.SvgPath);
                TryDeleteFile(template.PngPath);
            }
            foreach (var preview in mathTypePreviews.Values.Distinct())
                preview.Dispose();
        }
    }

    private static async Task FinalizeOfficeSessionsAsync(
        VisualTeXSessionClient client,
        IReadOnlyCollection<string> ownedSessionIds,
        bool completed,
        string? error)
    {
        var sessionIds = ownedSessionIds
            .Where(sessionId => !string.IsNullOrWhiteSpace(sessionId))
            .Distinct(StringComparer.Ordinal)
            .ToArray();
        if (sessionIds.Length == 0) return;

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        var tasks = sessionIds.Select(sessionId => completed
            ? client.CompleteAsync(sessionId, timeout.Token)
            : client.FailAsync(sessionId, error ?? "Word operation failed.", timeout.Token));
        await Task.WhenAll(tasks).ConfigureAwait(false);
        WordDoubleClickHook.TraceMessage(
            $"office-session-finalization-complete sessions={sessionIds.Length} completed={completed}");
    }

    private static async Task ShowBulkImportMessageAsync(
        OfficeUiDispatcher dispatcher,
        string message,
        bool warning)
    {
        if (Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE") == "1") return;
        try
        {
            await dispatcher.InvokeAsync(() =>
            {
                AutomationMessageBox.Show(
                    OfficePluginLanguage.SafeUserMessage(
                        message,
                        warning ? "The VisualTeX bulk import could not continue." : "The VisualTeX bulk import failed."),
                    T("VisualTeX 批量导入", "VisualTeX Bulk Import"),
                    System.Windows.Forms.MessageBoxButtons.OK,
                    warning ? System.Windows.Forms.MessageBoxIcon.Warning : System.Windows.Forms.MessageBoxIcon.Error);
                return true;
            }).ConfigureAwait(false);
        }
        catch (Exception displayError)
        {
            WriteBulkAcceptanceLog("bulk-import-error-display-failed " + displayError);
        }
    }

    private async Task<(WordBulkImportDocument? Document, string? SessionId)>
        ResolveBulkImportDocumentAsync(
            VisualTeXSessionClient client,
            string? sourceDocumentId,
            string? sourceObjectId,
            double fontSizePt,
            Action<string> sessionCreated,
            CancellationToken cancellationToken)
    {
        if (OfficeAutomationRun.Current is { BulkSource: { } agentSource } agentRun)
        {
            // an agent's text instead of the import window
            var agentFormat = agentRun.BulkSourceFormat switch
            {
                "markdown" => WordBulkSourceFormat.Markdown,
                "latex" => WordBulkSourceFormat.Latex,
                _ => WordBulkSourceFormat.Auto,
            };
            var agentMode = agentRun.BulkObjectMode ?? WordEquationNumberFormat.GetDefaultCreateObjectMode();
            var agentObjectMode = agentMode == FormulaOleContract.NativeOleMode
                ? WordBulkFormulaObjectMode.Ole
                : agentMode == FormulaOleContract.MathTypeOleMode
                    ? WordBulkFormulaObjectMode.MathType
                    : WordBulkFormulaObjectMode.Omml;
            var agentDocument = WordBulkImportParser.Parse(agentSource, agentFormat, agentObjectMode);
            agentDocument.NumberDisplayFormulas = agentRun.NumberDisplayFormulas;
            return (agentDocument, null);
        }
        if (string.Equals(
                Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                "1",
                StringComparison.Ordinal))
        {
            var sourcePath = Environment.GetEnvironmentVariable(
                "VISUALTEX_VSTO_BULK_SOURCE_PATH");
            WriteBulkAcceptanceLog(
                $"resolve-acceptance-source path={sourcePath ?? "<null>"} "
                + $"format={Environment.GetEnvironmentVariable("VISUALTEX_VSTO_BULK_FORMAT") ?? "<null>"} "
                + $"mode={Environment.GetEnvironmentVariable("VISUALTEX_VSTO_BULK_OBJECT_MODE") ?? "<null>"}");
            var acceptanceSource = !string.IsNullOrWhiteSpace(sourcePath)
                ? File.ReadAllText(sourcePath!, Encoding.UTF8)
                : Environment.GetEnvironmentVariable("VISUALTEX_VSTO_BULK_SOURCE")
                  ?? throw new InvalidOperationException(
                      "Acceptance bulk import requires VISUALTEX_VSTO_BULK_SOURCE_PATH or VISUALTEX_VSTO_BULK_SOURCE.");
            var acceptanceFormat = Environment.GetEnvironmentVariable("VISUALTEX_VSTO_BULK_FORMAT")
                ?.Trim().ToLowerInvariant() switch
            {
                "markdown" => WordBulkSourceFormat.Markdown,
                "latex" => WordBulkSourceFormat.Latex,
                _ => WordBulkSourceFormat.Auto,
            };
            var configuredObjectMode = Environment.GetEnvironmentVariable(
                "VISUALTEX_VSTO_BULK_OBJECT_MODE");
            var acceptanceObjectMode = string.Equals(
                    configuredObjectMode,
                    "ole",
                    StringComparison.OrdinalIgnoreCase)
                ? WordBulkFormulaObjectMode.Ole
                : string.Equals(
                    configuredObjectMode,
                    "mathtype",
                    StringComparison.OrdinalIgnoreCase)
                    ? WordBulkFormulaObjectMode.MathType
                    : WordBulkFormulaObjectMode.Omml;
            var acceptanceDocument = WordBulkImportParser.Parse(
                acceptanceSource,
                acceptanceFormat,
                acceptanceObjectMode);
            acceptanceDocument.NumberDisplayFormulas = IsEnabledEnvironmentOption(
                "VISUALTEX_VSTO_BULK_NUMBER_DISPLAY_FORMULAS");
            return (acceptanceDocument, null);
        }

        await client.EnsureHealthyAsync(cancellationToken).ConfigureAwait(false);
        var line = new FormulaLine
        {
            Id = Guid.NewGuid().ToString("D"),
            Latex = string.Empty,
        };
        var session = await client.CreateSessionAsync(
            new CreateVstoSessionRequest
            {
                Mode = "create",
                Host = "word",
                SourceDocumentId = sourceDocumentId,
                SourceObjectId = sourceObjectId,
                Title = "Word 文档批量导入",
                Lines = new List<FormulaLine> { line },
                ActiveLineId = line.Id,
                CodeFormat = "auto-document",
                DisplayMode = "block",
                ObjectMode = FormulaOleContract.WordOmmlMode,
                Numbered = false,
                FontSizePt = fontSizePt,
                AutoCommitOnClose = false,
            },
            cancellationToken).ConfigureAwait(false);
        sessionCreated(session.Id);
        WriteBulkAcceptanceLog($"bulk-import-ui-created sessionId={session.Id}");
        GrantVisualTeXForegroundActivation();
        await client.OpenBulkImportAsync(session.Id, cancellationToken)
            .ConfigureAwait(false);
        WriteBulkAcceptanceLog($"bulk-import-ui-opened sessionId={session.Id}");
        session = await client.WaitForCommitAsync(
                session.Id,
                TimeSpan.FromHours(1),
                cancellationToken)
            .ConfigureAwait(false);
        WriteBulkAcceptanceLog(
            $"bulk-import-ui-finished sessionId={session.Id} status={session.Status} "
            + $"error={session.Error ?? "<null>"}");
        if (session.Status == "cancelled" || session.ExplicitCancel)
            return (null, session.Id);
        if (session.Status == "failed")
            throw new InvalidOperationException(
                string.IsNullOrWhiteSpace(session.Error)
                    ? T("VisualTeX 文档导入窗口返回了失败状态，但没有说明原因。",
                        "The VisualTeX document-import window returned a failed state without a reason.")
                    : session.Error);
        if (session.Status is not ("committing" or "completed"))
            throw new InvalidOperationException(
                T($"VisualTeX 文档导入窗口返回了意外状态：{session.Status}。",
                    $"The VisualTeX document-import window returned an unexpected state: {session.Status}."));

        var source = string.Join("\n", session.Lines.Select(item => item.Latex));
        var objectMode = string.Equals(
                session.ObjectMode,
                FormulaOleContract.NativeOleMode,
                StringComparison.Ordinal)
            ? WordBulkFormulaObjectMode.Ole
            : string.Equals(
                session.ObjectMode,
                FormulaOleContract.MathTypeOleMode,
                StringComparison.Ordinal)
                ? WordBulkFormulaObjectMode.MathType
                : WordBulkFormulaObjectMode.Omml;
        WordBulkImportDocument parsedDocument;
        if (string.Equals(
                session.CodeFormat,
                "visualtex-document-json",
                StringComparison.OrdinalIgnoreCase))
        {
            parsedDocument = WordBulkImportParser.ParseSerialized(source, objectMode);
        }
        else
        {
            var format = session.CodeFormat.Trim().ToLowerInvariant() switch
            {
                "markdown-document" => WordBulkSourceFormat.Markdown,
                "latex-document" => WordBulkSourceFormat.Latex,
                _ => WordBulkSourceFormat.Auto,
            };
            parsedDocument = WordBulkImportParser.Parse(source, format, objectMode);
        }
        parsedDocument.NumberDisplayFormulas = session.Numbered;
        return (parsedDocument, session.Id);
    }

    private static async Task<OfficeSessionDocument> CreateBulkFormulaConversionSessionAsync(
        VisualTeXSessionClient client, WordBulkRun run, string objectMode,
        string? sourceDocumentId, double fontSizePt, CancellationToken cancellationToken,
        string? formulaLetterFont = null, string? formulaChineseFont = null)
    {
        var request = CreateBulkFormulaConversionRequest(run, objectMode, sourceDocumentId,
            fontSizePt, formulaLetterFont, formulaChineseFont);
        WriteBulkAcceptanceLog($"converter-create display={run.DisplayMode} mode={objectMode} latex={run.Latex}");
        var session = await client.CreateSessionAsync(request, cancellationToken).ConfigureAwait(false);
        WriteBulkAcceptanceLog($"converter-created sessionId={session.Id}");
        return session;
    }

    private static CreateVstoSessionRequest CreateBulkFormulaConversionRequest(
        WordBulkRun run, string objectMode, string? sourceDocumentId, double fontSizePt,
        string? formulaLetterFont = null, string? formulaChineseFont = null,
        IReadOnlyList<string>? rows = null)
    {
        var formulaId = Guid.NewGuid().ToString("D");
        var line = new FormulaLine
        {
            Id = Guid.NewGuid().ToString("D"),
            Latex = OfficeSessionDocument.SanitizeFormulaBoundaryArtifacts(run.Latex),
        };
        // A multi-row VisualTeX formula renders row by row, as its editor shows it;
        // its LaTeX joined by newlines would render as one row.
        var lines = rows is { Count: > 1 }
            ? rows.Select(row => new FormulaLine
                {
                    Id = Guid.NewGuid().ToString("D"),
                    Latex = OfficeSessionDocument.SanitizeFormulaBoundaryArtifacts(row),
                }).ToList()
            : new List<FormulaLine> { line };
        var originalMetadata = CreateBulkFormulaMetadata(
            formulaId,
            line,
            run,
            fontSizePt);
        originalMetadata.FormulaLetterFont = formulaLetterFont;
        originalMetadata.FormulaChineseFont = formulaChineseFont;
        return new CreateVstoSessionRequest
            {
                Mode = "create",
                Host = "word",
                FormulaId = formulaId,
                SourceDocumentId = sourceDocumentId,
                Title = "Bulk imported Word formula",
                Lines = lines,
                ActiveLineId = lines[0].Id,
                CodeFormat = "latex",
                DisplayMode = run.DisplayMode,
                ObjectMode = objectMode,
                Numbered = false,
                FontSizePt = fontSizePt,
                OriginalMetadata = originalMetadata,
                AutoCommitOnClose = false,
            };
    }

    // Builds the previews of several render results concurrently. Each item's
    // preview is independent CPU work (SVG parse, GDI+ EMF recording and ink
    // measurement) over its own uniquely named files, so a batch no longer
    // waits for one formula's measurement bitmaps before starting the next.
    // Results and failures keep the input order; nothing touches Word here.
    private static (RenderedWordBulkFormulaTemplate? Template, Exception? Error, long Milliseconds)[]
        MaterializeBulkFormulaTemplates(
            VisualTeXSessionClient client,
            IReadOnlyList<(WordBulkRun Run, OfficeSessionDocument Session)> items,
            string objectMode,
            bool materializePreview = true)
    {
        var results = new (RenderedWordBulkFormulaTemplate? Template, Exception? Error, long Milliseconds)[items.Count];
        var degree = Math.Max(1, Math.Min(4, Environment.ProcessorCount - 1));
        System.Threading.Tasks.Parallel.For(
            0,
            items.Count,
            new System.Threading.Tasks.ParallelOptions { MaxDegreeOfParallelism = degree },
            index =>
            {
                var watch = Stopwatch.StartNew();
                try
                {
                    var template = MaterializeBulkFormulaTemplate(
                        client,
                        items[index].Run,
                        objectMode,
                        items[index].Session,
                        materializePreview);
                    results[index] = (template, null, watch.ElapsedMilliseconds);
                }
                catch (Exception error)
                {
                    results[index] = (null, error, watch.ElapsedMilliseconds);
                }
            });
        return results;
    }

    private static RenderedWordBulkFormulaTemplate MaterializeBulkFormulaTemplate(
        VisualTeXSessionClient client,
        WordBulkRun run,
        string objectMode,
        OfficeSessionDocument session,
        bool materializePreview = true)
    {
        // The converter words each formula's failure in the VisualTeX language;
        // VisualTeX's own result checks are translated by DescribeItemError.
        if (session.Status == "failed")
            throw new WordFormulaRenderException(
                run.Latex,
                OfficeErrorText.DescribeItemError(session.Error));
        // An item VisualTeX released before rendering it is a failure of that
        // formula, not the user's cancellation (only the operation token is).
        if (session.Status == "cancelled" || session.ExplicitCancel)
            throw new WordFormulaRenderException(
                run.Latex,
                string.IsNullOrWhiteSpace(session.Error)
                    ? T("VisualTeX 在完成渲染前停止了该公式（转换任务被取消）。",
                        "VisualTeX stopped rendering this formula before it finished (the conversion job was cancelled).")
                    : OfficeErrorText.DescribeItemError(session.Error));
        if (session.Status != "completed" && session.ExportResult is null)
            throw new WordFormulaRenderException(
                run.Latex,
                T($"VisualTeX 返回了未完成的公式结果（状态：{session.Status}）。",
                    $"VisualTeX returned an unfinished result for this formula (status: {session.Status})."));
        var export = session.ExportResult
            ?? throw new WordFormulaRenderException(
                run.Latex,
                T("VisualTeX 没有为该公式生成导出结果。",
                    "VisualTeX produced no export result for this formula."));
        if (string.IsNullOrWhiteSpace(export.MathMl))
            throw new WordFormulaRenderException(
                run.Latex,
                T("VisualTeX 为该公式生成的结果缺少 MathML。",
                    "VisualTeX's result for this formula has no MathML."));

        var template = new RenderedWordBulkFormulaTemplate
        {
            Session = session,
            MathMl = export.MathMl,
            RawRenderWidthPx = export.Width,
            RawRenderHeightPx = export.Height,
            RawBaselinePx = export.Baseline,
        };
        var needsVectorPreview = materializePreview && (string.Equals(
                objectMode,
                FormulaOleContract.NativeOleMode,
                StringComparison.Ordinal)
            || string.Equals(
                objectMode,
                FormulaOleContract.MathTypeOleMode,
                StringComparison.Ordinal));
        if (needsVectorPreview)
        {
            template.SvgPath = client.MaterializeSvg(session);
            try
            {
                if (string.Equals(
                        objectMode,
                        FormulaOleContract.NativeOleMode,
                        StringComparison.Ordinal))
                {
                    template.PngPath = client.MaterializePng(session);
                    var originalPngPath = template.PngPath;
                    var preview = OfficeOlePreview.CreateInkSafePreviewFromSvg(
                        template.SvgPath,
                        export.Width,
                        export.Height,
                        export.Baseline,
                        fallbackPngPath: originalPngPath);
                    if (!string.Equals(
                            preview.PngPath,
                            originalPngPath,
                            StringComparison.OrdinalIgnoreCase))
                        TryDeleteFile(originalPngPath);
                    template.EmfPath = preview.EmfPath;
                    template.PngPath = preview.PngPath;
                    export.Width = preview.WidthPixels;
                    export.Height = preview.HeightPixels;
                    export.Baseline = preview.BaselinePixels;
                }
                else
                {
                    var preview = OfficeOlePreview.CreateInkSafeVectorPreviewFromSvg(
                        template.SvgPath,
                        export.Width,
                        export.Height,
                        export.Baseline,
                        safetyPaddingPixels: MathTypePreviewHorizontalSafetyInsetPixels);
                    template.EmfPath = preview.EmfPath;
                    export.Width = preview.WidthPixels;
                    export.Height = preview.HeightPixels;
                    export.Baseline = preview.BaselinePixels;
                }
            }
            catch (Exception error)
            {
                throw new WordFormulaRenderException(
                    run.Latex,
                    T("无法生成该公式的 Word 预览图：", "Could not build this formula's Word preview image: ")
                        + OfficeErrorText.Describe(error),
                    error);
            }
        }
        return template;
    }

    private static FormulaMetadata CreateBulkFormulaMetadata(
        string formulaId,
        FormulaLine line,
        WordBulkRun run,
        double fontSizePt)
    {
        var now = DateTimeOffset.UtcNow.ToString("O");
        return new FormulaMetadata
        {
            FormulaId = formulaId,
            Title = "Bulk imported Word formula",
            Latex = line.Latex,
            Lines = new List<FormulaLine> { line },
            CodeFormat = "latex",
            DisplayMode = run.DisplayMode,
            Numbered = false,
            EquationTag = run.DisplayMode == "block" ? run.EquationTag : null,
            FontSizePt = FormulaFontSize.Normalize(fontSizePt),
            RenderFontSizePt = FormulaFontSize.Normalize(fontSizePt),
            CreatedWithVersion = "1.2.7",
            UpdatedWithVersion = "1.2.7",
            CreatedAt = now,
            UpdatedAt = now,
        };
    }

    private static OfficeSessionDocument CloneBulkFormulaSession(
        OfficeSessionDocument template,
        WordBulkRun run,
        string? sourceDocumentId,
        double fontSizePt,
        string objectMode,
        string mathTypeNumberPosition = "right")
    {
        var formulaId = Guid.NewGuid().ToString("D");
        var line = new FormulaLine
        {
            Id = Guid.NewGuid().ToString("D"),
            Latex = OfficeSessionDocument.SanitizeFormulaBoundaryArtifacts(run.Latex),
        };
        return new OfficeSessionDocument
        {
            Id = Guid.NewGuid().ToString("D"),
            Mode = "create",
            Host = "word",
            FormulaId = formulaId,
            SourceDocumentId = sourceDocumentId,
            Title = "Bulk imported Word formula",
            Lines = new List<FormulaLine> { line },
            CodeFormat = "latex",
            DisplayMode = run.DisplayMode,
            ObjectMode = objectMode,
            Numbered = false,
            MathTypeNumberPosition = string.Equals(
                mathTypeNumberPosition,
                "left",
                StringComparison.OrdinalIgnoreCase)
                    ? "left"
                    : "right",
            FontSizePt = fontSizePt,
            Status = "committing",
            Dirty = true,
            OriginalMetadata = CreateBulkFormulaMetadata(
                formulaId,
                line,
                run,
                fontSizePt),
            ExportResult = template.ExportResult,
        };
    }

    private static bool IsEnabledEnvironmentOption(string name)
    {
        var value = Environment.GetEnvironmentVariable(name)?.Trim();
        return string.Equals(value, "1", StringComparison.Ordinal)
            || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "yes", StringComparison.OrdinalIgnoreCase);
    }

    private static void WriteRedrawAcceptanceLog(string message)
    {
        var path = Environment.GetEnvironmentVariable(
            "VISUALTEX_VSTO_REDRAW_ACCEPTANCE_LOG");
        if (string.IsNullOrWhiteSpace(path)) return;
        try
        {
            var directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(directory)) Directory.CreateDirectory(directory!);
            lock (BulkAcceptanceLogGate)
            {
                File.AppendAllText(
                    path!,
                    $"{DateTimeOffset.Now:O} {message}{Environment.NewLine}",
                    Encoding.UTF8);
            }
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    private static void WriteBulkAcceptanceLog(string message)
    {
        WordDoubleClickHook.TraceMessage("bulk-import " + message);
        var path = Environment.GetEnvironmentVariable(
            "VISUALTEX_VSTO_BULK_ACCEPTANCE_LOG");
        if (string.IsNullOrWhiteSpace(path)) return;
        try
        {
            var directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(directory)) Directory.CreateDirectory(directory!);
            lock (BulkAcceptanceLogGate)
            {
                File.AppendAllText(
                    path!,
                    $"{DateTimeOffset.Now:O} {message}{Environment.NewLine}",
                    Encoding.UTF8);
            }
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    private static void TryDeleteFile(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return;
        try { File.Delete(path!); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    private async Task RepairInlineFormulaBaselinesAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var lifetime = _lifetime;
        if (dispatcher is null
            || service is null
            || lifetime is null
            || lifetime.IsCancellationRequested)
            return;

        if (!await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T(
                "VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Please try again shortly."));
            return;
        }

        WordInlineBaselineRepairReport? report = null;
        try
        {
            report = await dispatcher.InvokeAsync(service.ScanInlineBaselineRepairs)
                .ConfigureAwait(false);
            var decision = await dispatcher.InvokeAsync(() =>
            {
                if (report.TotalRepairCount == 0)
                {
                    AutomationMessageBox.Show(
                        T(
                            $"扫描完成。已检查 {report.ScannedOleCount} 个行内对象，无需调整公式位置。{report.SkippedCount} 个对象缺少可确定的基线信息，未作推测性修改。",
                            $"Scan complete. {report.ScannedOleCount} inline objects were checked; no position change is needed. {report.SkippedCount} objects without a determinable baseline were left unchanged."),
                        T("VisualTeX 修复公式偏移", "VisualTeX Formula Offset Repair"),
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return 0;
                }

                var answer = AutomationMessageBox.Show(
                    T(
                        $"需要调整 {report.TotalRepairCount} 个行内公式的位置（VisualTeX {report.VisualTeXRepairCount}，MathType {report.MathTypeRepairCount}）。\r\n\r\n"
                        + "按当前段落的字符对齐规则校正公式：普通基线段落使用公式渲染基线，字符中心对齐段落不重复下移。只调整公式对象字符的位置，不重绘、不改字号或对象尺寸，不改段落格式、编号和引用。\r\n\r\n"
                        + $"无法确定的对象：{report.SkippedCount} 个，保持不变。是否继续？",
                        $"Adjust {report.TotalRepairCount} inline equation positions (VisualTeX {report.VisualTeXRepairCount}, MathType {report.MathTypeRepairCount}).\r\n\r\n"
                        + "Use the current paragraph's character-alignment rule: render baselines for baseline-aligned text, without an extra descent for character-center alignment. Only equation-character positions are changed. No rendering, font-size, extent, paragraph-format, numbering or reference changes.\r\n\r\n"
                        + $"Objects without a determinable baseline: {report.SkippedCount}, left unchanged. Continue?"),
                    T("VisualTeX 修复公式偏移", "VisualTeX Formula Offset Repair"),
                    System.Windows.Forms.MessageBoxButtons.YesNo,
                    System.Windows.Forms.MessageBoxIcon.Question,
                    System.Windows.Forms.MessageBoxDefaultButton.Button2);
                return answer == System.Windows.Forms.DialogResult.Yes ? 1 : -1;
            }).ConfigureAwait(false);

            if (decision <= 0)
            {
                if (decision == -1)
                {
                    SetStatus(T(
                        "已取消公式偏移修复，Word 文档未修改。",
                        "Formula offset repair was cancelled; the Word document was not changed."));
                }
                else if (decision == 0)
                {
                    SetStatus(T(
                        "公式偏移扫描完成，未发现需要修复的垂直布局异常。",
                        "Formula offset scan complete; no vertical-layout repair was needed."));
                }
                return;
            }

            SetStatus(T("正在校正公式字符的位置…", "Correcting equation character positions…"));

            BeginFormulaFormatMutation();
            int repaired;
            try
            {
                repaired = await dispatcher.InvokeAsync(
                        () => service.RepairInlineBaselineRepairs(report))
                    .ConfigureAwait(false);
            }
            finally { EndFormulaFormatMutation(); }

            SetStatus(T(
                $"已校正 {repaired} 个行内公式的位置，未重绘公式或修改尺寸。",
                $"Corrected {repaired} inline equation positions without rendering or resizing."));
        }
        catch (OperationCanceledException)
        {
            SetStatus(T("VisualTeX 公式偏移修复已取消。", "VisualTeX formula offset repair was cancelled."));
        }
        catch (Exception error)
        {
            SetStatus(T(
                $"修复公式偏移失败：{error.Message}",
                $"Formula offset repair failed: {error.Message}"));
            await ShowWordOperationErrorAsync(
                    dispatcher,
                    T("修复公式偏移", "Formula Offset Repair"),
                    error)
                .ConfigureAwait(false);
        }
        finally
        {
            _operationGate.Release();
        }
    }

    /// <summary>
    /// One click: every display formula whose line a paragraph change broke is put back (WordFormulaService
    /// .RepairDisplayFormulaLayout), in one Undo step; a message says what was found.
    /// </summary>
    private async Task RepairDisplayFormulasAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var lifetime = _lifetime;
        if (dispatcher is null || service is null || lifetime is null || lifetime.IsCancellationRequested)
            return;
        if (!await _operationGate.WaitAsync(TimeSpan.FromSeconds(2), lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T(
                "VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Please try again shortly."));
            return;
        }
        var title = T("VisualTeX 修复行间公式", "VisualTeX Repair Display Formulas");
        try
        {
            SetStatus(T("正在检查行间公式…", "Checking display formulas…"));
            WordDisplayLayoutRepairReport report;
            BeginFormulaFormatMutation();
            try
            {
                report = await dispatcher.InvokeAsync(service.RepairDisplayFormulaLayout).ConfigureAwait(false);
            }
            finally { EndFormulaFormatMutation(); }
            var message = DisplayLayoutRepairMessage(report);
            SetStatus(message);
            await dispatcher.InvokeAsync(() =>
            {
                AutomationMessageBox.Show(
                    message,
                    title,
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
                return 0;
            }).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            SetStatus(T("已取消修复行间公式。", "Display formula repair was cancelled."));
        }
        catch (Exception error)
        {
            SetStatus(T(
                $"修复行间公式失败：{error.Message}",
                $"Display formula repair failed: {error.Message}"));
            await ShowWordOperationErrorAsync(
                    dispatcher,
                    T("修复行间公式", "Repair Display Formulas"),
                    error)
                .ConfigureAwait(false);
        }
        finally
        {
            _operationGate.Release();
        }
    }

    /// <summary>What the display-formula repair did, as one short statement.</summary>
    internal static string DisplayLayoutRepairMessage(WordDisplayLayoutRepairReport report)
    {
        if (report.Checked == 0)
            return T("本文档没有行间公式。", "This document has no display formulas.");
        var skipped = report.Skipped > 0
            ? T($"{report.Skipped} 个无法读取，未修改。", $" {report.Skipped} could not be read and were left as they are.")
            : string.Empty;
        if (report.Repaired == 0)
            return T($"已检查 {report.Checked} 个行间公式，位置正确。", $"Checked {report.Checked} display formulas; all are in place.") + skipped;
        var parts = new List<string>();
        void Add(int count, string zh, string en)
        {
            if (count > 0) parts.Add(T($"{zh} {count}", $"{en} {count}"));
        }
        Add(report.Indents, "缩进", "indents");
        Add(report.TabStops, "制表位", "tab stops");
        Add(report.LineSpacing, "固定行距", "exact line spacing");
        Add(report.Alignment, "对齐方式", "alignment");
        Add(report.ListNumbering, "项目符号或编号", "bullets or numbering");
        Add(report.LeadingTab, "公式前的制表符", "tab before the formula");
        Add(report.Baseline, "基线位置", "baseline offset");
        return T(
                $"已修复 {report.Repaired} 个行间公式（共 {report.Checked} 个）：{string.Join("、", parts)}。",
                $"Repaired {report.Repaired} of {report.Checked} display formulas: {string.Join(", ", parts)}.")
            + skipped;
    }

    private async Task RepairMathTypeDisplaysAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var lifetime = _lifetime;
        if (dispatcher is null
            || service is null
            || lifetime is null
            || lifetime.IsCancellationRequested)
            return;

        if (!await _operationGate.WaitAsync(
                TimeSpan.FromSeconds(2),
                lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T(
                "VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Please try again shortly."));
            return;
        }

        WordOperationProgress? progress = null;
        try
        {
            SetStatus(T("正在扫描 MathType 公式的显示图像…", "Scanning MathType equation pictures…"));
            progress = await dispatcher.InvokeAsync(() => BeginOperationProgress(
                    T("VisualTeX 修复公式显示", "VisualTeX Formula Display Repair"), service,
                    T("正在读取 MathType 公式…", "Reading MathType equations…")))
                .ConfigureAwait(false);
            var report = await dispatcher.InvokeAsync(service.ScanMathTypeDisplayRepairs)
                .ConfigureAwait(false);
            // The confirmation must not compete with the progress window.
            progress.Dispose();
            progress = null;
            var skipped = report.UnreadableCount + report.UnrenderableCount;
            var unreadable = skipped == 0
                ? string.Empty
                : T(
                    $"\r\n\r\n{skipped} 个 MathType 公式无法读取或无法由 MathType 重新排版，保持不变。",
                    $"\r\n\r\n{skipped} MathType equations could not be read or laid out again by MathType and were left unchanged.");
            var decision = await dispatcher.InvokeAsync(() =>
            {
                if (report.Targets.Count == 0)
                {
                    AutomationMessageBox.Show(
                        T(
                            $"扫描完成。已检查 {report.MathTypeCount} 个 MathType 公式，它们的显示图像与 MathType 自身的排版一致，无需修复。" + unreadable,
                            $"Scan complete. {report.MathTypeCount} MathType equations were checked; their pictures already match MathType's own layout." + unreadable),
                        T("VisualTeX 修复公式显示", "VisualTeX Formula Display Repair"),
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return 0;
                }

                var answer = AutomationMessageBox.Show(
                    T(
                        $"{report.Targets.Count} 个 MathType 公式的显示图像与 MathType 自身的排版不一致（例如缺少 MathType 字体时生成的错误符号）。\r\n\r\n"
                        + "将用 VisualTeX 内置的 MathType 排版服务按公式原有数据重新生成这些图像。只替换显示图像并按 MathType 基线重新对齐，公式数据、编号和引用保持不变；每个公式可单独撤销。"
                        + unreadable + "\r\n\r\n是否继续？",
                        $"The pictures of {report.Targets.Count} MathType equations differ from MathType's own layout (for example, wrong symbols drawn while MathType's fonts were missing).\r\n\r\n"
                        + "VisualTeX's built-in MathType renderer will redraw these pictures from each equation's stored data. Only the pictures are replaced and realigned on MathType's baseline; equation data, numbering and references stay unchanged, and each equation can be undone separately."
                        + unreadable + "\r\n\r\nContinue?"),
                    T("VisualTeX 修复公式显示", "VisualTeX Formula Display Repair"),
                    System.Windows.Forms.MessageBoxButtons.YesNo,
                    System.Windows.Forms.MessageBoxIcon.Question,
                    System.Windows.Forms.MessageBoxDefaultButton.Button2);
                return answer == System.Windows.Forms.DialogResult.Yes ? 1 : -1;
            }).ConfigureAwait(false);

            if (decision <= 0)
            {
                SetStatus(decision == -1
                    ? T("已取消公式显示修复，Word 文档未修改。", "Formula display repair was cancelled; the Word document was not changed.")
                    : T("公式显示扫描完成，无需修复。", "Formula display scan complete; no repair was needed."));
                return;
            }

            SetStatus(T("正在用 MathType 排版重新生成公式图像…", "Redrawing MathType equation pictures…"));
            progress = await dispatcher.InvokeAsync(() => BeginOperationProgress(
                    T("VisualTeX 修复公式显示", "VisualTeX Formula Display Repair"), service,
                    T("正在重新生成公式图像…", "Redrawing equation pictures…")))
                .ConfigureAwait(false);
            BeginFormulaFormatMutation();
            int repaired;
            try
            {
                repaired = await dispatcher.InvokeAsync(
                        () => service.RepairMathTypeDisplays(report))
                    .ConfigureAwait(false);
            }
            finally { EndFormulaFormatMutation(); }
            progress.Dispose();
            progress = null;

            SetStatus(T(
                $"已用 MathType 排版重新生成 {repaired} 个公式的显示图像，公式数据未修改。",
                $"Redrew the pictures of {repaired} MathType equations; equation data was not changed."));
        }
        catch (OperationCanceledException)
        {
            SetStatus(T("VisualTeX 公式显示修复已取消。", "VisualTeX formula display repair was cancelled."));
        }
        catch (Exception error)
        {
            progress?.Dispose();
            progress = null;
            SetStatus(T(
                $"修复公式显示失败：{error.Message}",
                $"Formula display repair failed: {error.Message}"));
            await ShowWordOperationErrorAsync(
                    dispatcher,
                    T("修复公式显示", "Formula Display Repair"),
                    error)
                .ConfigureAwait(false);
        }
        finally
        {
            progress?.Dispose();
            _operationGate.Release();
        }
    }

    private async Task UpdateEquationNumbersAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        if (dispatcher is null || service is null) return;
        try
        {
            var count = await dispatcher.InvokeAsync(
                    service.UpdateEquationNumbers)
                .ConfigureAwait(false);
            SetStatus($"已更新 {count} 个 VisualTeX / MathType 公式编号及相关引用。");
        }
        catch (Exception error)
        {
            SetStatus($"更新 Word 公式编号失败：{error.Message}");
            await ShowWordOperationErrorAsync(dispatcher, "更新公式编号", error).ConfigureAwait(false);
        }
    }

    // Update Equation Format: scan (read-only), show what will change, then
    // bring every older number structure into the current format and draw the
    // VisualTeX formulas drawn in other fonts again in the current ones.
    private async Task UpdateEquationFormatAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        var client = SessionClient;
        var lifetime = _lifetime;
        if (dispatcher is null || service is null || lifetime is null || lifetime.IsCancellationRequested) return;
        if (!await _operationGate.WaitAsync(TimeSpan.FromSeconds(2), lifetime.Token).ConfigureAwait(false))
        {
            SetStatus(T("VisualTeX 正在执行其他 Word 操作，请稍候再试。",
                "VisualTeX is busy with another Word operation. Try again in a moment."));
            return;
        }
        WordOperationProgress? progress = null;
        var title = T("VisualTeX 更新公式格式", "VisualTeX Update Equation Format");
        try
        {
            var report = await dispatcher.InvokeAsync(service.ScanEquationFormat)
                .ConfigureAwait(false);
            // the fonts the main app draws in now, and the VisualTeX formulas drawn in others
            var fontAnswer = client is null
                ? ((FormulaFontSettings?)null, false)
                : await TryGetFormulaFontSettingsAsync(client, lifetime.Token).ConfigureAwait(false);
            var fonts = fontAnswer.Item1;
            var fontsReached = fontAnswer.Item2;
            var fontTargets = fonts is null
                ? (IReadOnlyList<WordFormulaService.FontRefreshTarget>)Array.Empty<WordFormulaService.FontRefreshTarget>()
                : await dispatcher.InvokeAsync(() => service.CaptureFontRefreshTargets(fonts)).ConfigureAwait(false);
            // display formulas whose tab stops are not those of the column they are in now
            var tabReflow = await dispatcher.InvokeAsync(service.CountDisplayTabStopReflow).ConfigureAwait(false);
            var proceed = await dispatcher.InvokeAsync(() =>
            {
                if (report.Total == 0 && fontTargets.Count == 0 && tabReflow == 0)
                {
                    WriteRedrawAcceptanceLog("equation-format-update-current fontsChecked="
                        + (fonts is not null ? "yes" : fontsReached ? "unpublished" : "unreachable"));
                    var current = T("本文档的公式已经是当前格式，无需更新。",
                        "The equations in this document already use the current format.");
                    if (fonts is null)
                        current += "\r\n\r\n" + FontsNotCheckedNote(fontsReached);
                    AutomationMessageBox.Show(
                        current,
                        title,
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return false;
                }
                var zh = "将本文档的公式更新为当前 VisualTeX 格式：\r\n\r\n";
                var en = "Update this document's equations to the current VisualTeX format:\r\n\r\n";
                if (report.RetiredLayouts > 0)
                {
                    zh += $"旧版编号版式：{report.RetiredLayouts} 个\r\n";
                    en += $"Older number layouts: {report.RetiredLayouts}\r\n";
                }
                if (report.NonCanonicalNumbers > 0)
                {
                    zh += $"需重写的公式编号：{report.NonCanonicalNumbers} 个\r\n";
                    en += $"Equation numbers to rewrite: {report.NonCanonicalNumbers}\r\n";
                }
                if (report.LegacyFormatVariable)
                {
                    zh += "旧版编号格式变量：1 个\r\n";
                    en += "Older numbering-style variable: 1\r\n";
                }
                if (report.LegacyMathFont)
                {
                    zh += "数学字体：Latin Modern Math → VisualTeX Latin Modern Math"
                        + "（字形相同；Word 另存为 PDF 时公式编号的括号不再丢失）\r\n";
                    en += "Math font: Latin Modern Math → VisualTeX Latin Modern Math"
                        + " (same glyphs; Word's Save as PDF keeps the parentheses of equation numbers)\r\n";
                }
                if (report.MathFont.CurrentMathFont is not null)
                {
                    var from = string.IsNullOrWhiteSpace(report.MathFont.CurrentMathFont)
                        ? "?" : report.MathFont.CurrentMathFont;
                    zh += $"文档数学字体（OMML 字体）：{from} → {report.MathFont.MathFont}\r\n";
                    en += $"Document math font (OMML Font): {from} → {report.MathFont.MathFont}\r\n";
                }
                if (report.MathFont.EquationsToAlign > 0)
                {
                    zh += $"字体未跟随文档数学字体的公式：{report.MathFont.EquationsToAlign} 个\r\n";
                    en += $"Equations whose fonts do not follow the document math font: {report.MathFont.EquationsToAlign}\r\n";
                }
                if (tabReflow > 0)
                {
                    zh += $"制表位与所在栏不符的行间公式：{tabReflow} 个，将按所在栏重设制表位\r\n";
                    en += $"Display equations whose tab stops do not fit their column: {tabReflow}, to be reset from the column\r\n";
                }
                if (fontTargets.Count > 0)
                {
                    zh += $"字体与当前设置不同的 VisualTeX 公式：{fontTargets.Count} 个，将用当前字体（{fonts!.Describe(false)}）重绘\r\n";
                    en += $"VisualTeX equations drawn in other fonts: {fontTargets.Count}, to be drawn again in the current fonts ({fonts!.Describe(true)})\r\n";
                }
                if (fonts is null)
                {
                    var note = FontsNotCheckedNote(fontsReached);
                    zh += note + "\r\n";
                    en += note + "\r\n";
                }
                zh += "\r\n公式内容和类型不变；编号、引用和字号保持不变。是否继续？";
                en += "\r\nEquation content and kinds do not change; numbers, references and sizes stay as they are. Continue?";
                return AutomationMessageBox.Show(
                    T(zh, en),
                    title,
                    System.Windows.Forms.MessageBoxButtons.YesNo,
                    System.Windows.Forms.MessageBoxIcon.Question,
                    System.Windows.Forms.MessageBoxDefaultButton.Button2)
                    == System.Windows.Forms.DialogResult.Yes;
            }).ConfigureAwait(false);
            if (!proceed) return;

            var failures = new List<string>();
            var prepared = new List<(WordFormulaService.FontRefreshTarget Target, PreparedWordBulkFormula Prepared)>();
            if (fontTargets.Count > 0)
            {
                progress = await dispatcher.InvokeAsync(() => BeginOperationProgress(
                    title, service, T("正在用当前字体重绘公式…", "Drawing equations in the current fonts…")))
                    .ConfigureAwait(false);
                prepared = await RenderFontRefreshAsync(client!, fontTargets, progress, failures, lifetime.Token)
                    .ConfigureAwait(false);
            }
            WordOmmlMathFont.OmmlMathFontAlignmentResult? fontResult = null;
            var count = 0;
            var redrawn = 0;
            var tabsReset = 0;
            BeginFormulaFormatMutation();
            try
            {
                (count, redrawn, tabsReset) = await dispatcher.InvokeAsync(() =>
                    {
                        var numbers = 0;
                        if (report.Total > 0)
                        {
                            numbers = service.UpgradeEquationFormat(out var font);
                            fontResult = font;
                        }
                        var reset = tabReflow > 0 ? service.ApplyDisplayTabStopReflow() : 0;
                        var written = prepared.Count > 0 ? service.ApplyFontRefresh(prepared, failures) : 0;
                        return (numbers, written, reset);
                    })
                    .ConfigureAwait(false);
            }
            finally { EndFormulaFormatMutation(); }
            WriteRedrawAcceptanceLog(
                $"equation-format-update-complete numbers={count} mathFont={(report.LegacyMathFont ? "migrated" : "unchanged")}"
                + $" ommlFont={fontResult?.MathFont ?? "-"} fontEquations={fontResult?.Equations ?? 0}"
                + $" redrawnInCurrentFonts={redrawn} fontFailures={failures.Count} tabStopsReset={tabsReset}"
                + $" fontsChecked={(fonts is not null ? "yes" : fontsReached ? "unpublished" : "unreachable")}");
            var fontZh = fontResult is null
                ? string.Empty
                : $"；数学字体 {fontResult.MathFont}"
                    + (fontResult.PreviousMathFont is null ? string.Empty : $"（原 {fontResult.PreviousMathFont}）")
                    + $"，统一了 {fontResult.Equations} 个公式的字体";
            var fontEn = fontResult is null
                ? string.Empty
                : $"; math font {fontResult.MathFont}"
                    + (fontResult.PreviousMathFont is null ? string.Empty : $" (was {fontResult.PreviousMathFont})")
                    + $", {fontResult.Equations} equation font(s) brought in line";
            var redrawZh = fontTargets.Count == 0 ? string.Empty : $"；用当前字体重绘了 {redrawn} 个 VisualTeX 公式";
            var redrawEn = fontTargets.Count == 0 ? string.Empty : $"; {redrawn} VisualTeX equation(s) drawn again in the current fonts";
            var tabsZh = tabReflow == 0 ? string.Empty : $"；按所在栏重设了 {tabsReset} 个行间公式的制表位";
            var tabsEn = tabReflow == 0 ? string.Empty : $"; tab stops of {tabsReset} display equation(s) reset from their column";
            var summary = T($"公式格式已更新（{count} 个编号{fontZh}{tabsZh}{redrawZh}）。", $"Equation format updated ({count} numbers{fontEn}{tabsEn}{redrawEn}).");
            SetStatus(summary);
            if (failures.Count > 0)
            {
                var details = string.Join("\r\n", failures.Take(15));
                await dispatcher.InvokeAsync(() =>
                {
                    AutomationMessageBox.Show(
                        summary + "\r\n\r\n" + T($"{failures.Count} 个公式保持原来的字体：", $"{failures.Count} equation(s) keep their fonts:")
                            + "\r\n" + details,
                        title,
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return true;
                }).ConfigureAwait(false);
            }
        }
        catch (Exception error)
        {
            WriteRedrawAcceptanceLog("equation-format-update-failed " + error.Message);
            SetStatus(T($"更新公式格式失败：{error.Message}", $"Equation format update failed: {error.Message}"));
            await ShowWordOperationErrorAsync(dispatcher, "更新公式格式", error).ConfigureAwait(false);
        }
        finally
        {
            progress?.Dispose();
            _operationGate.Release();
            InvalidateEquationNumberFormatControls();
        }
    }

    private async Task SetEquationNumberFormatAsync(string? requestedFormatId)
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        if (dispatcher is null || service is null) return;
        var format = EquationNumberFormat.Resolve(requestedFormatId);
        try
        {
            // Always apply an explicit selection. Older documents may already
            // store this VisualTeX format id while their native MathType
            // MTPlaceRef fields still use a different template; short-circuiting
            // here would make choosing the same menu item appear to do nothing.
            var count = await dispatcher.InvokeAsync(
                    () => service.SetEquationNumberFormat(format.Id))
                .ConfigureAwait(false);
            // Publish the future-document default only after the actual document
            // edit has committed. A failed rewrite must leave both unchanged.
            WordEquationNumberFormat.SetDefaultEquationNumberFormatPreference(format.Id);
            _cachedEquationNumberFormatId = format.Id;
            SetStatus($"公式编号格式已设置为“{format.DisplayName}”，并同步更新了 {count} 个 VisualTeX / MathType 带编号公式。");
        }
        catch (Exception error)
        {
            SetStatus($"设置公式编号格式失败：{error.Message}");
            await ShowWordOperationErrorAsync(dispatcher, "编号格式", error).ConfigureAwait(false);
        }
        finally { InvalidateEquationNumberFormatControls(); }
    }

    private async Task InsertEquationReferenceAsync()
    {
        var dispatcher = _dispatcher;
        var application = _application;
        var service = _formulaService;
        if (dispatcher is null || application is null || service is null) return;
        try
        {
            var inserted = await dispatcher.InvokeAsync(() =>
            {
                WordDoubleClickHook.TraceMessage("reference-command-start");
                Document? document = null;
                Selection? selection = null;
                Window? window = null;
                using var metrics = StartReferenceMetrics();
                try
                {
                    document = application.ActiveDocument;
                    selection = application.Selection;
                    if (document.ReadOnly)
                        throw new UnauthorizedAccessException("当前 Word 文档为只读状态。");
                    // Freeze the real Word insertion state before the modal target
                    // picker steals focus. Desktop Word can temporarily expose
                    // GOTOBUTTON's built-in red typing format after that focus
                    // transition; MathType references must inherit what the user
                    // had at the insertion point before opening the picker.
                    var referenceInsertionStart = selection.Start;
                    var referenceInsertionEnd = selection.End;
                    var referenceInsertionColor = selection.Font.Color;
                    void ShowNoTargets() =>
                        AutomationMessageBox.Show(
                            T(
                                "当前文档没有可引用的带编号公式。请先插入带编号的 VisualTeX、Word OMML 或 MathType 行间公式。",
                                "The current document has no numbered equations to reference. Insert a numbered VisualTeX, Word OMML, or MathType display equation first."),
                            "VisualTeX",
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Information);

                    static string DescribeReferenceTarget(EquationReferenceTarget target) =>
                        target.Source switch
                        {
                            EquationReferenceSource.MathType =>
                                $"MathType 公式 {target.NumberText}",
                            EquationReferenceSource.WordOmml =>
                                $"Word OMML 公式 ({target.NumberText})",
                            _ =>
                                $"VisualTeX 公式 ({target.NumberText})",
                        };

                    if (string.Equals(
                            Environment.GetEnvironmentVariable("VISUALTEX_VSTO_ACCEPTANCE"),
                            "1",
                            StringComparison.Ordinal))
                    {
                        var allTargets = service.GetEquationReferenceTargets(document, deferPreviews: true);
                        var visualTexTargets = allTargets
                            .Where(target => target.Source == EquationReferenceSource.VisualTeX)
                            .ToArray();
                        var wordOmmlTargets = allTargets
                            .Where(target => target.Source == EquationReferenceSource.WordOmml)
                            .ToArray();
                        IReadOnlyList<EquationReferenceTarget> mathTypeTargets = allTargets
                            .Where(target => target.Source == EquationReferenceSource.MathType)
                            .ToArray();
                        TraceReferenceMetrics(metrics, "listed");
                        if (allTargets.Count == 0)
                        {
                            ShowNoTargets();
                            return string.Empty;
                        }
                        var requestedSource = Environment.GetEnvironmentVariable(
                            "VISUALTEX_VSTO_REFERENCE_SOURCE");
                        IReadOnlyList<EquationReferenceTarget> targets =
                            string.Equals(
                                requestedSource,
                                "mathtype",
                                StringComparison.OrdinalIgnoreCase)
                                ? mathTypeTargets
                                : string.Equals(
                                      requestedSource,
                                      "omml",
                                      StringComparison.OrdinalIgnoreCase)
                                  || string.Equals(
                                      requestedSource,
                                      "wordomml",
                                      StringComparison.OrdinalIgnoreCase)
                                    ? wordOmmlTargets
                                    : string.Equals(
                                          requestedSource,
                                          "visualtex",
                                          StringComparison.OrdinalIgnoreCase)
                                        ? visualTexTargets
                                        : visualTexTargets.Length > 0
                                            ? visualTexTargets
                                            : wordOmmlTargets.Length > 0
                                                ? wordOmmlTargets
                                                : mathTypeTargets;
                        if (targets.Count == 0)
                            throw new InvalidOperationException(
                                $"Acceptance requested equation-reference source '{requestedSource}' but that source has no targets.");
                        var requestedIndex = 0;
                        _ = int.TryParse(
                            Environment.GetEnvironmentVariable("VISUALTEX_VSTO_REFERENCE_TARGET_INDEX"),
                            out requestedIndex);
                        requestedIndex = Math.Max(0, Math.Min(targets.Count - 1, requestedIndex));
                        var target = targets[requestedIndex];
                        // (the same insertion as the dialog's, so acceptance runs measure what users run)
                        selection.SetRange(referenceInsertionStart, referenceInsertionEnd);
                        service.InsertEquationReference(
                            document,
                            selection,
                            target,
                            target.Source == EquationReferenceSource.MathType
                                ? EquationReferenceStyle.NumberOnly
                                : EquationReferenceStyle.Parenthesized,
                            referenceInsertionColor);
                        TraceReferenceMetrics(metrics, "inserted");
                        return DescribeReferenceTarget(target);
                    }

                    // One picker at a time: the command brings an open one to the front.
                    if (_referenceDialog is { IsDisposed: false } open)
                    {
                        open.Activate();
                        return string.Empty;
                    }

                    // The picker shows at once: it reads the active document's numbered equations right after it
                    // has been drawn (a long document takes seconds) and fills the LaTeX previews in while it
                    // shows. Like Word's own Cross-reference dialog it stays open beside the document: each Insert
                    // puts a reference at Word's caret as it is then, and the user may type or click in the
                    // document between two.
                    _referenceInsertion = new ReferenceInsertionPoint(
                        referenceInsertionStart, referenceInsertionEnd, referenceInsertionColor);
                    _referenceDialogDocument = null;
                    var dialog = new EquationReferenceDialog(() =>
                    {
                        Document? listedDocument = null;
                        try
                        {
                            listedDocument = application.ActiveDocument;
                            var listed = service.GetEquationReferenceTargets(listedDocument, deferPreviews: true);
                            _referenceDialogDocument = ReferenceDialogDocumentState(listedDocument);
                            return listed;
                        }
                        finally { ReleaseComObject(listedDocument); }
                    });
                    dialog.Insert = (target, style) => InsertReferenceFromDialog(dialog, target, style);
                    dialog.Activated += (_, _) => RefreshReferenceDialogDocument(dialog);
                    dialog.FormClosed += (_, _) => OnReferenceDialogClosed(dialog, ShowNoTargets);
                    _referenceDialog = dialog;
                    TraceReferenceMetrics(metrics, "dialog-opened");
                    try
                    {
                        window = application.ActiveWindow;
                        dialog.Show(new NativeWindowOwner(new IntPtr(window.Hwnd)));
                    }
                    catch when (!dialog.IsDisposed && !dialog.Visible)
                    {
                        dialog.Show();
                    }
                    return string.Empty;
                }
                finally
                {
                    ReleaseComObject(window);
                    ReleaseComObject(selection);
                    ReleaseComObject(document);
                }
            }).ConfigureAwait(false);
            if (!string.IsNullOrWhiteSpace(inserted))
            {
                WordDoubleClickHook.TraceMessage($"reference-insertion-complete target={inserted}");
                SetStatus($"已插入 {inserted} 的交叉引用；更新编号时引用会同步刷新。");
            }
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage($"reference-insertion-failed error={error}");
            SetStatus($"插入公式引用失败：{error.Message}");
            await ShowWordOperationErrorAsync(dispatcher, "插入公式引用", error).ConfigureAwait(false);
        }
    }

    // The open equation-reference picker (it stays open beside the document, see InsertEquationReferenceAsync).
    private EquationReferenceDialog? _referenceDialog;
    // Where its next reference goes and in which colour: Word's caret as Word last showed it with its own window active.
    private ReferenceInsertionPoint? _referenceInsertion;
    // The document the picker listed, and its length then.
    private (string Name, int Length)? _referenceDialogDocument;
    private bool _insertingReferenceFromDialog;

    private sealed class ReferenceInsertionPoint
    {
        internal ReferenceInsertionPoint(int start, int end, WdColor color)
        {
            Start = start;
            End = end;
            Color = color;
        }

        internal int Start { get; }
        internal int End { get; }
        internal WdColor Color { get; }
    }

    private static (string Name, int Length) ReferenceDialogDocumentState(Document document)
    {
        Range? content = null;
        try
        {
            content = document.Content;
            return (document.FullName, content.End);
        }
        finally { ReleaseComObject(content); }
    }

    // While the picker is open: the caret and its colour each time the user moves it in the document (Word's window
    // then has the focus, so the colour is the text's, not GOTOBUTTON's red typing format Word can show once the
    // picker has the focus).
    private void NoteReferenceInsertionPoint(Selection selection)
    {
        if (_referenceDialog is null || _insertingReferenceFromDialog) return;
        try
        {
            if (selection.StoryType != WdStoryType.wdMainTextStory) return;
            _referenceInsertion = new ReferenceInsertionPoint(selection.Start, selection.End, selection.Font.Color);
        }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    /// One Insert of the open picker: a reference to the target at Word's caret. The picker stays open.
    private bool InsertReferenceFromDialog(
        EquationReferenceDialog dialog,
        EquationReferenceTarget target,
        EquationReferenceStyle style)
    {
        var application = _application;
        var service = _formulaService;
        if (application is null || service is null) return false;
        Document? document = null;
        Selection? selection = null;
        try
        {
            if (application.Documents.Count == 0)
            {
                dialog.Close();
                return false;
            }
            document = application.ActiveDocument;
            if (document.ReadOnly)
                throw new UnauthorizedAccessException(T("当前 Word 文档为只读状态。", "The current Word document is read-only."));
            // the list is the one of the document it was read from: another active document is read first
            if (_referenceDialogDocument is not { } listed
                || !string.Equals(listed.Name, document.FullName, StringComparison.OrdinalIgnoreCase))
            {
                dialog.ReloadTargets();
                return false;
            }
            selection = application.Selection;
            var point = _referenceInsertion;
            var color = point is not null && point.Start == selection.Start && point.End == selection.End
                ? point.Color
                : selection.Font.Color;
            _insertingReferenceFromDialog = true;
            try
            {
                service.InsertEquationReference(document, selection, target, style, color);
            }
            finally { _insertingReferenceFromDialog = false; }
            // the next one goes after this one, in the same colour
            _referenceInsertion = new ReferenceInsertionPoint(selection.Start, selection.End, color);
            _referenceDialogDocument = ReferenceDialogDocumentState(document);
            WordDoubleClickHook.TraceMessage($"reference-insertion-complete target={target.Source}:{target.NumberText}");
            SetStatus(T(
                $"已插入公式 {target.NumberText} 的交叉引用；更新编号时引用会同步刷新。",
                $"Inserted a cross-reference to equation {target.NumberText}; it follows the numbering."));
            return true;
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage($"reference-insertion-failed error={error}");
            SetStatus(T($"插入公式引用失败：{error.Message}", $"Equation reference insertion failed: {error.Message}"));
            System.Windows.Forms.MessageBox.Show(
                dialog,
                OfficePluginLanguage.FormatOperationError(
                    error,
                    "VisualTeX 插入公式引用失败",
                    "VisualTeX Word equation-reference insertion failed"),
                "VisualTeX",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Error);
            // (the equation may have moved or gone: the list is read again)
            if (!dialog.IsDisposed) dialog.ReloadTargets();
            return false;
        }
        finally
        {
            ReleaseComObject(selection);
            ReleaseComObject(document);
        }
    }

    // The picker comes to the front: the list is read again when Word's active document is another one, or was
    // changed since it was read (an equation added, removed or renumbered); with no document left it closes.
    private void RefreshReferenceDialogDocument(EquationReferenceDialog dialog)
    {
        var application = _application;
        if (application is null || dialog.IsDisposed || _referenceDialogDocument is not { } listed) return;
        Document? document = null;
        try
        {
            if (application.Documents.Count == 0)
            {
                dialog.Close();
                return;
            }
            document = application.ActiveDocument;
            var now = ReferenceDialogDocumentState(document);
            if (!string.Equals(now.Name, listed.Name, StringComparison.OrdinalIgnoreCase) || now.Length != listed.Length)
            {
                WordDoubleClickHook.TraceMessage($"reference-dialog-reload length={listed.Length}->{now.Length}");
                dialog.ReloadTargets();
            }
        }
        catch (Exception error)
        {
            WordDoubleClickHook.TraceMessage($"reference-dialog-refresh-failed error={error}");
        }
        finally { ReleaseComObject(document); }
    }

    private void OnReferenceDialogClosed(EquationReferenceDialog dialog, Action showNoTargets)
    {
        if (ReferenceEquals(_referenceDialog, dialog))
        {
            _referenceDialog = null;
            _referenceInsertion = null;
            _referenceDialogDocument = null;
        }
        WordDoubleClickHook.TraceMessage($"reference-dialog-closed inserted={dialog.InsertedCount}");
        if (dialog.LoadError is not null)
        {
            var dispatcher = _dispatcher;
            SetStatus(T($"插入公式引用失败：{dialog.LoadError.Message}", $"Equation reference insertion failed: {dialog.LoadError.Message}"));
            if (dispatcher is not null)
                _ = ShowWordOperationErrorAsync(dispatcher, "插入公式引用", dialog.LoadError);
        }
        else if (dialog.NoTargets)
            showNoTargets();
    }

    private async Task ShowWordOperationErrorAsync(OfficeUiDispatcher dispatcher, string operation, Exception error)
    {
        WordDoubleClickHook.TraceMessage($"word-operation-failed operation={operation} error={error}");
        var englishOperation = operation switch
        {
            "更新公式编号" => "equation-number update",
            "更新公式格式" => "equation-format update",
            "编号格式" => "equation-number format update",
            "插入公式引用" => "equation-reference insertion",
            "插入公式" => "formula insertion",
            "更新公式" => "formula update",
            _ when !OfficePluginLanguage.ContainsCjk(operation) => operation,
            _ => "operation",
        };
        var userMessage = OfficePluginLanguage.FormatOperationError(
            error,
            $"VisualTeX {operation}失败",
            $"VisualTeX Word {englishOperation} failed");
        try
        {
            await dispatcher.InvokeAsync(() =>
            {
                Window? window = null;
                try
                {
                    window = _application?.ActiveWindow
                        ?? throw new InvalidOperationException("Word's error-reporting window is unavailable.");
                    AutomationMessageBox.Show(new NativeWindowOwner(new IntPtr(window.Hwnd)),
                        userMessage,
                        OfficePluginLanguage.IsEnglish ? "VisualTeX Word" : "VisualTeX " + operation,
                        System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                    return true;
                }
                finally { ReleaseComObject(window); }
            }).ConfigureAwait(false);
        }
        catch (Exception displayError)
        {
            // Preserve both errors when Word is shutting down. This only reports
            // an already-failed operation; it never converts that failure to success.
            WordDoubleClickHook.TraceMessage(
                $"word-operation-error-display-failed operation={operation} original={error} display={displayError}");
        }
    }

    private async Task DeleteSelectedAsync()
    {
        var dispatcher = _dispatcher;
        var service = _formulaService;
        if (dispatcher is null || service is null) return;
        try
        {
            await dispatcher.InvokeAsync(service.DeleteSelectedFormula).ConfigureAwait(false);
            SetStatus(T("Word 公式已删除。", "The Word formula was deleted."));
        }
        catch (Exception error)
        {
            var message = OfficePluginLanguage.FormatOperationError(
                error,
                "删除 Word 公式失败",
                "Failed to delete the Word formula");
            OfficeAutomationRun.Current?.Fail(message);
            SetStatus(message);
        }
    }

    private void SetStatus(string message)
    {
        OfficeAutomationRun.Current?.Status(message);
        _operationProgress?.Report(OfficePluginLanguage.SafeStatusMessage(message));
        var dispatcher = _dispatcher;
        var application = _application;
        if (dispatcher is null || application is null) return;
        var userMessage = OfficePluginLanguage.SafeStatusMessage(message);
        dispatcher.Post(() =>
        {
            try { application.StatusBar = userMessage; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        });
    }

    private static void ReleaseComObject(object? value)
    {
        if (value is null || !Marshal.IsComObject(value)) return;
        try { Marshal.ReleaseComObject(value); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
    }

    internal void ResetSelectionChangeDiagnosticsForAcceptance()
    {
        Interlocked.Exchange(ref _acceptanceSelectionChangeCount, 0);
        Interlocked.Exchange(ref _acceptanceFormulaStateReadCount, 0);
        Interlocked.Exchange(ref _acceptanceDeferredCaretPassCount, 0);
        Interlocked.Exchange(ref _acceptanceEquationFormatReadCount, 0);
    }

    internal (int SelectionChanges, int FormulaStateReads, int DeferredCaretPasses, int EquationFormatReads)
        ReadSelectionChangeDiagnosticsForAcceptance() =>
        (
            Volatile.Read(ref _acceptanceSelectionChangeCount),
            Volatile.Read(ref _acceptanceFormulaStateReadCount),
            Volatile.Read(ref _acceptanceDeferredCaretPassCount),
            Volatile.Read(ref _acceptanceEquationFormatReadCount));

    private void Dispose()
    {
        _lifetime?.Cancel();
        CancellationTokenSource? activeOperationCancellation = null;
        lock (_activeSessionOperationGate)
        {
            activeOperationCancellation = _activeSessionCancellation;
            _activeSessionCancellation = null;
            _activeSessionId = null;
        }
        try { activeOperationCancellation?.Cancel(); }
        catch (ObjectDisposedException ignored) { IgnoredErrors.Ignore(ignored); }
        try { _referenceDialog?.Close(); }
        catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        if (_application is not null)
        {
            try { _application.WindowBeforeDoubleClick -= OnWindowBeforeDoubleClick; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { _application.WindowSelectionChange -= OnWindowSelectionChange; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { _application.WindowActivate -= OnWindowActivate; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { _application.DocumentOpen -= OnDocumentOpen; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            try { _application.DocumentBeforeSave -= OnDocumentBeforeSave; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        }
        try { _doubleClickHook?.Dispose(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        _doubleClickHook = null;
        try { _copyPasteHook?.Dispose(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        _copyPasteHook = null;
        try { _keyboardHook?.Dispose(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        _keyboardHook = null;
        EndActivePasteUndoRecord(null, "addin-dispose");
        try { _deleteKeyHook?.Dispose(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        _deleteKeyHook = null;
        lock (_copyPasteGate)
        {
            _formulaCopySnapshot = null;
            _formulaCopyClipboardSequence = 0;
        }
        Interlocked.Increment(ref _copyPasteWatchGeneration);
        Interlocked.Increment(ref _copyPasteRepairGeneration);
        ClearNativeOleTarget();
        try { _automationAgent?.Dispose(); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
        _automationAgent = null;
        DisposeSessionClient(_sessionClientTask);
        WpsOleDisplayRefresh.Attach(null, null);
        _dispatcher?.Dispose();
        _lifetime?.Dispose();
        _sessionClientTask = null;
        _dispatcher = null;
        _formulaService = null;
        WordOmmlMathFontSetting.Uninstall();
        WordOfficeMathFontLoader.UnloadSessionRegistration();
        _lifetime = null;
        _ribbonUi = null;
        if (_comAddIn is not null)
        {
            try { _comAddIn.Object = null; } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            ReleaseComObject(_comAddIn);
            _comAddIn = null;
        }
        _application = null;
    }
}
