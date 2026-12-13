using System.Drawing;
using System.Windows.Forms;
using VisualTeX.WindowsOffice.VstoShared;

namespace VisualTeX.WordVsto;

/// <summary>
/// The custom equation number format, typed as MathType's Format Equation Numbers dialog takes it in Advanced
/// Format (#C chapter, #S section, #E equation, each followed by 1, I, i, A or a; other text kept): a preview of two
/// numbers, and the reason when VisualTeX or MathType cannot keep the format as it is (EquationNumberPattern.Problem).
/// </summary>
internal sealed class CustomNumberFormatDialog : Form
{
    private static string T(string chinese, string english) => OfficePluginLanguage.Text(chinese, english);

    private readonly TextBox _format = new();
    private readonly Label _preview = new();
    private readonly Label _problem = new();
    private readonly Button _ok = new();

    internal string Format => _format.Text;

    internal CustomNumberFormatDialog(string current)
    {
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = T("自定义编号格式", "Custom Number Format");
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(420, 168);
        Font = new Font(OfficePluginLanguage.UiFontFamily, 9f);

        var legend = new Label
        {
            AutoSize = true,
            Location = new Point(14, 14),
            Text = T("#C 章号   #S 节号   #E 公式号，后接 1、I、i、A 或 a",
                "#C chapter   #S section   #E equation, then 1, I, i, A or a"),
        };
        _format.Location = new Point(14, 40);
        _format.Size = new Size(392, 24);
        _format.Text = current;
        _preview.AutoSize = true;
        _preview.Location = new Point(14, 74);
        _problem.AutoSize = false;
        _problem.Location = new Point(14, 96);
        _problem.Size = new Size(392, 34);
        _problem.ForeColor = Color.FromArgb(0xB0, 0x1C, 0x1C);

        _ok.Text = T("确定", "OK");
        _ok.DialogResult = DialogResult.OK;
        _ok.Location = new Point(240, 132);
        _ok.Size = new Size(80, 26);
        var cancel = new Button
        {
            Text = T("取消", "Cancel"),
            DialogResult = DialogResult.Cancel,
            Location = new Point(326, 132),
            Size = new Size(80, 26),
        };
        AcceptButton = _ok;
        CancelButton = cancel;
        Controls.AddRange(new Control[] { legend, _format, _preview, _problem, _ok, cancel });

        _format.TextChanged += (_, _) => ShowState();
        ShowState();
    }

    private void ShowState()
    {
        var text = _format.Text;
        var problem = EquationNumberPattern.Problem(text);
        _ok.Enabled = problem is null;
        _problem.Text = problem ?? string.Empty;
        if (problem is null)
        {
            var pattern = EquationNumberPattern.Parse(text);
            _preview.Text = T("预览：", "Preview: ") + pattern.Format(1, 1, 1) + "   " + pattern.Format(2, 3, 12);
        }
        else _preview.Text = string.Empty;
    }
}
