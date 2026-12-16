using System.Drawing;
using System.Windows.Forms;
using VisualTeX.WindowsOffice.VstoShared;

namespace VisualTeX.WordVsto;

internal sealed class EquationReferenceDialog : Form
{
    private static string T(string chinese, string english) =>
        OfficePluginLanguage.Text(chinese, english);

    private IReadOnlyList<EquationReferenceTarget> _visualTexTargets;
    private IReadOnlyList<EquationReferenceTarget> _wordOmmlTargets;
    private IReadOnlyList<EquationReferenceTarget> _mathTypeTargets;
    // Set when the dialog reads the targets itself, right after it has been drawn (a long document
    // takes seconds to list): until then it shows "reading" and Insert is off.
    private readonly Func<IReadOnlyList<EquationReferenceTarget>>? _loadTargets;
    private readonly Button _insertButton = new();
    private readonly Button _closeButton = new();
    // (while the dialog shows: Word's thread hands it its keys, see ModelessDialogKeys)
    private ModelessDialogKeys? _keys;
    private readonly ComboBox _sourceBox = new();
    private readonly TextBox _searchBox = new();
    private readonly TargetListBox _listBox = new();
    // Fills the targets' LaTeX previews in a few at a time while the dialog shows (each is a Word read).
    private readonly System.Windows.Forms.Timer _previewTimer = new() { Interval = 1 };

    // Drawn by the dialog, so that an item whose preview came in is only painted again. ListBox.RefreshItem
    // takes the item out of the native list and puts it back, and doing that to items above the selection
    // moved the selection up by one while the previews filled in: Insert Reference then referenced the
    // equation above the one picked.
    private sealed class TargetListBox : ListBox
    {
        public TargetListBox() => DrawMode = DrawMode.OwnerDrawFixed;

        // (an owner-drawn list does not size its rows from its font itself)
        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            ItemHeight = Math.Min(255, Font.Height + 1);
        }

        public void RefreshTarget(int index)
        {
            if (index >= 0 && index < Items.Count) Invalidate(GetItemRectangle(index));
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            e.DrawBackground();
            if (e.Index >= 0 && e.Index < Items.Count)
                TextRenderer.DrawText(
                    e.Graphics,
                    Items[e.Index]?.ToString() ?? string.Empty,
                    e.Font ?? Font,
                    e.Bounds,
                    e.ForeColor,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine
                    | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            e.DrawFocusRectangle();
        }
    }
    private readonly Label _styleLabel = new();
    private readonly ComboBox _styleBox = new();

    private sealed class SourceOption
    {
        public SourceOption(EquationReferenceSource source, string label, int count)
        {
            Source = source;
            Label = label;
            Count = count;
        }

        public EquationReferenceSource Source { get; }
        public string Label { get; }
        public int Count { get; }
        public override string ToString() => OfficePluginLanguage.IsEnglish
            ? $"{Label} ({Count})"
            : $"{Label}（{Count}）";
    }

    public EquationReferenceTarget? SelectedTarget =>
        _listBox.SelectedItem as EquationReferenceTarget;

    public EquationReferenceStyle SelectedStyle =>
        CurrentSource == EquationReferenceSource.MathType
            ? EquationReferenceStyle.NumberOnly
            : _styleBox.SelectedIndex switch
            {
                1 => EquationReferenceStyle.EquationPrefix,
                2 => EquationReferenceStyle.NumberOnly,
                _ => EquationReferenceStyle.Parenthesized,
            };

    /// The targets were being read when the dialog closed with an error (rethrown by the caller).
    public Exception? LoadError { get; private set; }

    /// Reading the targets began (the dialog has been shown).
    public bool LoadStarted { get; private set; }

    /// The document has no numbered equation to reference (the dialog closed after reading).
    public bool NoTargets { get; private set; }

    /// Puts a reference to the target at Word's caret; false when it did not (the dialog stays open either way, as
    /// Word's own Cross-reference dialog does, so that one reference after another can be put in).
    public Func<EquationReferenceTarget, EquationReferenceStyle, bool>? Insert { get; set; }

    /// How many references were put in while the dialog showed.
    public int InsertedCount { get; private set; }

    public EquationReferenceSource CurrentSource =>
        (_sourceBox.SelectedItem as SourceOption)?.Source
        ?? EquationReferenceSource.VisualTeX;

    /// The picker that reads its targets itself once it has been drawn.
    public EquationReferenceDialog(Func<IReadOnlyList<EquationReferenceTarget>> loadTargets)
        : this(
            Array.Empty<EquationReferenceTarget>(),
            Array.Empty<EquationReferenceTarget>(),
            Array.Empty<EquationReferenceTarget>(),
            loadTargets ?? throw new ArgumentNullException(nameof(loadTargets)))
    {
    }

    public EquationReferenceDialog(
        IReadOnlyList<EquationReferenceTarget> visualTexTargets,
        IReadOnlyList<EquationReferenceTarget> wordOmmlTargets,
        IReadOnlyList<EquationReferenceTarget> mathTypeTargets)
        : this(visualTexTargets, wordOmmlTargets, mathTypeTargets, null)
    {
    }

    private EquationReferenceDialog(
        IReadOnlyList<EquationReferenceTarget> visualTexTargets,
        IReadOnlyList<EquationReferenceTarget> wordOmmlTargets,
        IReadOnlyList<EquationReferenceTarget> mathTypeTargets,
        Func<IReadOnlyList<EquationReferenceTarget>>? loadTargets)
    {
        _loadTargets = loadTargets;
        _visualTexTargets = visualTexTargets ?? Array.Empty<EquationReferenceTarget>();
        _wordOmmlTargets = wordOmmlTargets ?? Array.Empty<EquationReferenceTarget>();
        _mathTypeTargets = mathTypeTargets ?? Array.Empty<EquationReferenceTarget>();

        // The layout below is in pixels at 96 DPI and scaled to the screen's DPI when the dialog is created: without
        // this the text grew with the DPI and the labels covered the start of the boxes beside them.
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = T("插入公式引用", "Insert Equation Reference");
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(640, 474);
        Font = new Font(OfficePluginLanguage.UiFontFamily, 9f);

        var sourceLabel = new Label
        {
            Text = T("引用来源：", "Reference source:"),
            AutoSize = true,
            Location = new Point(18, 19),
        };
        _sourceBox.DropDownStyle = ComboBoxStyle.DropDownList;
        _sourceBox.SetBounds(92, 15, 300, 28);
        if (_loadTargets is null) AddSources();
        else
        {
            _sourceBox.Items.Add(T("正在读取…", "Reading…"));
            _sourceBox.SelectedIndex = 0;
        }
        _sourceBox.SelectedIndexChanged += (_, _) =>
        {
            ConfigureStyleForSource();
            RefreshTargets();
        };

        var searchLabel = new Label
        {
            Text = T("搜索公式：", "Search equations:"),
            AutoSize = true,
            Location = new Point(18, 59),
        };
        _searchBox.SetBounds(92, 55, 528, 26);
        _searchBox.TextChanged += (_, _) => RefreshTargets();

        _listBox.SetBounds(18, 94, 602, 270);
        _listBox.IntegralHeight = false;
        _listBox.DoubleClick += (_, _) => InsertSelection();

        _styleLabel.Text = T("引用格式：", "Reference format:");
        _styleLabel.AutoSize = true;
        _styleLabel.Location = new Point(18, 385);
        _styleBox.DropDownStyle = ComboBoxStyle.DropDownList;
        _styleBox.SetBounds(92, 380, 260, 28);

        var insertButton = _insertButton;
        insertButton.Text = T("插入引用", "Insert Reference");
        insertButton.Location = new Point(434, 424);
        insertButton.Size = new Size(90, 32);
        insertButton.Click += (_, _) => InsertSelection();

        // "Cancel" until a reference is in, "Close" after (as in Word's Cross-reference dialog)
        var cancelButton = _closeButton;
        cancelButton.Text = T("取消", "Cancel");
        cancelButton.Location = new Point(530, 424);
        cancelButton.Size = new Size(90, 32);
        cancelButton.Click += (_, _) => Close();

        Controls.AddRange(new Control[]
        {
            sourceLabel,
            _sourceBox,
            searchLabel,
            _searchBox,
            _listBox,
            _styleLabel,
            _styleBox,
            insertButton,
            cancelButton,
        });
        AcceptButton = insertButton;
        CancelButton = cancelButton;
        ConfigureStyleForSource();
        RefreshTargets();
        if (_loadTargets is not null) SetLoading(true);
        _previewTimer.Tick += (_, _) => FillPreviews();
        Shown += (_, _) =>
        {
            if (!Modal) _keys = new ModelessDialogKeys(this);
            WordDoubleClickHook.TraceMessage("reference-dialog-shown");
            if (_loadTargets is null) _previewTimer.Start();
            // (after the first paint: the targets are read on Word's thread and that blocks the dialog)
            else BeginInvoke(new Action(LoadTargets));
        };
        FormClosed += (_, _) =>
        {
            _previewTimer.Stop();
            _keys?.Dispose();
            _keys = null;
        };
        ResumeLayout(false);
        PerformLayout();
    }

    private void AddSources()
    {
        if (_visualTexTargets.Count > 0)
            _sourceBox.Items.Add(new SourceOption(
                EquationReferenceSource.VisualTeX,
                T("VisualTeX 编号公式", "Numbered VisualTeX equations"),
                _visualTexTargets.Count));
        if (_wordOmmlTargets.Count > 0)
            _sourceBox.Items.Add(new SourceOption(
                EquationReferenceSource.WordOmml,
                T("Word OMML 编号公式", "Numbered Word OMML equations"),
                _wordOmmlTargets.Count));
        if (_mathTypeTargets.Count > 0)
            _sourceBox.Items.Add(new SourceOption(
                EquationReferenceSource.MathType,
                T("MathType 编号公式", "Numbered MathType equations"),
                _mathTypeTargets.Count));
        if (_sourceBox.Items.Count > 0) _sourceBox.SelectedIndex = 0;
    }

    private void SetLoading(bool loading)
    {
        UseWaitCursor = loading;
        _sourceBox.Enabled = !loading;
        _searchBox.Enabled = !loading;
        _listBox.Enabled = !loading;
        _insertButton.Enabled = !loading;
        if (loading)
        {
            _styleBox.Enabled = false;
            _styleLabel.Enabled = false;
        }
    }

    private void LoadTargets()
    {
        if (IsDisposed || LoadStarted || _loadTargets is null) return;
        LoadStarted = true;
        IReadOnlyList<EquationReferenceTarget> targets;
        try
        {
            // the dialog is on screen, drawn, before Word is read
            Refresh();
            Cursor.Current = Cursors.WaitCursor;
            targets = _loadTargets();
        }
        catch (Exception error)
        {
            LoadError = error;
            DialogResult = DialogResult.Cancel;
            Close();
            return;
        }
        _visualTexTargets = targets.Where(target => target.Source == EquationReferenceSource.VisualTeX).ToArray();
        _wordOmmlTargets = targets.Where(target => target.Source == EquationReferenceSource.WordOmml).ToArray();
        _mathTypeTargets = targets.Where(target => target.Source == EquationReferenceSource.MathType).ToArray();
        if (_visualTexTargets.Count + _wordOmmlTargets.Count + _mathTypeTargets.Count == 0)
        {
            NoTargets = true;
            DialogResult = DialogResult.Cancel;
            Close();
            return;
        }
        _sourceBox.BeginUpdate();
        try
        {
            _sourceBox.Items.Clear();
            AddSources();
        }
        finally { _sourceBox.EndUpdate(); }
        SetLoading(false);
        ConfigureStyleForSource();
        RefreshTargets();
        _listBox.Focus();
        _previewTimer.Start();
        WordDoubleClickHook.TraceMessage($"reference-dialog-filled targets={targets.Count}");
    }

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        // WinForms scales a ListBox's height twice with the DPI (at 150 % the list covered the format row and the
        // buttons): the list ends 16 pixels (at 96 DPI) above the format box, as laid out.
        var gap = (int)Math.Round(16 * DeviceDpi / 96.0);
        _listBox.Height = Math.Max(_listBox.ItemHeight * 4, _styleBox.Top - gap - _listBox.Top);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _previewTimer.Dispose();
            _keys?.Dispose();
            _keys = null;
        }
        base.Dispose(disposing);
    }

    /// Reads the targets again (the document changed, or another document is Word's active one), keeping the source,
    /// the search and the picked equation where they still are.
    public void ReloadTargets()
    {
        if (IsDisposed || _loadTargets is null || !LoadStarted) return;
        var source = CurrentSource;
        var style = _styleBox.SelectedIndex;
        var picked = SelectedTarget;
        LoadStarted = false;
        SetLoading(true);
        LoadTargets();
        if (IsDisposed || !LoadStarted) return;
        for (var index = 0; index < _sourceBox.Items.Count; index++)
        {
            if (_sourceBox.Items[index] is SourceOption option && option.Source == source)
            {
                _sourceBox.SelectedIndex = index;
                if (style >= 0 && style < _styleBox.Items.Count) _styleBox.SelectedIndex = style;
                break;
            }
        }
        if (picked is null) return;
        for (var index = 0; index < _listBox.Items.Count; index++)
        {
            if (_listBox.Items[index] is EquationReferenceTarget target
                && target.Source == picked.Source
                && string.Equals(target.NumberText, picked.NumberText, StringComparison.Ordinal))
            {
                _listBox.SelectedIndex = index;
                break;
            }
        }
    }

    /// Reads previews for about 30 ms: the listed targets first (in list order), then the other
    /// sources'. Each one read is drawn at once; a search that matched on LaTeX is run again when all
    /// are in.
    private void FillPreviews()
    {
        var started = Environment.TickCount;
        for (var index = 0; index < _listBox.Items.Count; index++)
        {
            if (_listBox.Items[index] is not EquationReferenceTarget target || target.LatexPreviewReady) continue;
            _ = target.LatexPreview;
            _listBox.RefreshTarget(index);
            if (Environment.TickCount - started > 30) return;
        }
        foreach (var target in _visualTexTargets.Concat(_wordOmmlTargets).Concat(_mathTypeTargets))
        {
            if (target.LatexPreviewReady) continue;
            _ = target.LatexPreview;
            if (Environment.TickCount - started > 30) return;
        }
        _previewTimer.Stop();
        if (_searchBox.Text.Trim().Length > 0) RefreshTargets();
    }

    private IReadOnlyList<EquationReferenceTarget> CurrentTargets =>
        CurrentSource switch
        {
            EquationReferenceSource.WordOmml => _wordOmmlTargets,
            EquationReferenceSource.MathType => _mathTypeTargets,
            _ => _visualTexTargets,
        };

    private void ConfigureStyleForSource()
    {
        _styleBox.BeginUpdate();
        try
        {
            _styleBox.Items.Clear();
            if (CurrentSource == EquationReferenceSource.MathType)
            {
                _styleBox.Items.Add(T("沿用 MathType 原编号格式", "Keep the native MathType number format"));
                _styleBox.SelectedIndex = 0;
                _styleBox.Enabled = false;
                _styleLabel.Enabled = false;
                return;
            }

            _styleBox.Items.AddRange(new object[]
            {
                "(1)",
                T("式(1)", "Eq. (1)"),
                "1",
            });
            _styleBox.SelectedIndex = 0;
            _styleBox.Enabled = true;
            _styleLabel.Enabled = true;
        }
        finally { _styleBox.EndUpdate(); }
    }

    private void RefreshTargets()
    {
        var query = _searchBox.Text.Trim();
        var targets = CurrentTargets;
        var filtered = string.IsNullOrWhiteSpace(query)
            ? targets
            // (a preview not read yet matches once it is: FillPreviews runs the search again)
            : targets.Where(target =>
                    target.NumberText.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0
                    || target.LatexPreviewReady
                        && target.LatexPreview.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0)
                .ToArray();

        var selected = SelectedTarget;
        _listBox.BeginUpdate();
        try
        {
            _listBox.Items.Clear();
            foreach (var target in filtered) _listBox.Items.Add(target);
            var keep = selected is null ? -1 : _listBox.Items.IndexOf(selected);
            if (keep >= 0) _listBox.SelectedIndex = keep;
            else if (_listBox.Items.Count > 0) _listBox.SelectedIndex = 0;
        }
        finally { _listBox.EndUpdate(); }
        if (filtered.Any(target => !target.LatexPreviewReady) || targets.Any(target => !target.LatexPreviewReady))
            _previewTimer.Start();
    }

    private void InsertSelection()
    {
        if (!_insertButton.Enabled) return;
        var target = SelectedTarget;
        if (target is null)
        {
            MessageBox.Show(
                this,
                T("请先选择一个带编号公式。", "Select a numbered equation first."),
                "VisualTeX",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }
        if (Insert is null || !Insert(target, SelectedStyle)) return;
        InsertedCount++;
        _closeButton.Text = T("关闭", "Close");
    }
}

internal sealed class NativeWindowOwner : IWin32Window
{
    public NativeWindowOwner(IntPtr handle) => Handle = handle;
    public IntPtr Handle { get; }
}
