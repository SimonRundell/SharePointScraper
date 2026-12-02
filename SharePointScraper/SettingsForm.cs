using SharePointScraper.Config;

namespace SharePointScraper;

/// <summary>
/// Modal settings dialog: which class site to scan (editable list), which folder structure it uses,
/// and the throttle delay/jitter. Edits the shared AppConfig instance and only saves it on OK -
/// Cancel just closes without touching the in-memory config.
/// </summary>
public class SettingsForm : Form
{
    private readonly AppConfig _config;
    private ComboBox _cboClass = null!;
    private TextBox _txtNewClass = null!;
    private Button _btnAddClass = null!;
    private Button _btnRemoveClass = null!;
    private ComboBox _cboFolderType = null!;
    private NumericUpDown _numDelay = null!;
    private NumericUpDown _numJitter = null!;
    private TextBox _txtDateFormat = null!;

    public SettingsForm(AppConfig config)
    {
        _config = config;
        InitializeComponent();
        LoadFromConfig();
    }

    private void InitializeComponent()
    {
        Text = "Settings";
        Width = 620;
        Height = 320;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            Padding = new Padding(12),
            AutoSize = true
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _cboClass = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _btnRemoveClass = new Button { Text = "Remove", AutoSize = true, Margin = new Padding(3, 3, 3, 3) };
        _btnRemoveClass.Click += (_, _) =>
        {
            if (_cboClass.SelectedItem is string selected && _cboClass.Items.Count > 1)
                _cboClass.Items.Remove(selected);
        };

        _txtNewClass = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _btnAddClass = new Button { Text = "Add", AutoSize = true, Margin = new Padding(3, 3, 3, 3) };
        _btnAddClass.Click += (_, _) =>
        {
            var name = _txtNewClass.Text.Trim();
            if (name.Length == 0 || _cboClass.Items.Contains(name)) return;
            _cboClass.Items.Add(name);
            _cboClass.SelectedItem = name;
            _txtNewClass.Clear();
        };

        _cboFolderType = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _cboFolderType.Items.AddRange(AppConfig.FolderSuffixOptions);

        _numDelay = new NumericUpDown { Minimum = 0, Maximum = 60000, Increment = 100, Width = 90, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 3, 3) };
        _numJitter = new NumericUpDown { Minimum = 0, Maximum = 60000, Increment = 100, Width = 90, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 3, 3) };
        _txtDateFormat = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };

        layout.Controls.Add(new Label { Text = "Class:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, 0);
        layout.Controls.Add(_cboClass, 1, 0);
        layout.Controls.Add(_btnRemoveClass, 2, 0);

        layout.Controls.Add(new Label { Text = "Add class:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, 1);
        layout.Controls.Add(_txtNewClass, 1, 1);
        layout.Controls.Add(_btnAddClass, 2, 1);

        layout.Controls.Add(new Label { Text = "Folder:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, 2);
        layout.Controls.Add(_cboFolderType, 1, 2);

        layout.Controls.Add(new Label { Text = "Delay ms:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, 3);
        layout.Controls.Add(_numDelay, 1, 3);

        layout.Controls.Add(new Label { Text = "Jitter ms:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, 4);
        layout.Controls.Add(_numJitter, 1, 4);

        layout.Controls.Add(new Label { Text = "Date format:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, 5);
        layout.Controls.Add(_txtDateFormat, 1, 5);
        layout.Controls.Add(new Label { Text = "e.g. dd/MM/yyyy HH:mm", AutoSize = true, ForeColor = SystemColors.GrayText, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 2, 5);

        var btnOk = new Button { Text = "OK", DialogResult = DialogResult.OK, AutoSize = true };
        btnOk.Click += (_, _) => SaveToConfig();
        var btnCancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Padding = new Padding(8)
        };
        buttonPanel.Controls.Add(btnOk);
        buttonPanel.Controls.Add(btnCancel);

        Controls.Add(layout);
        Controls.Add(buttonPanel);
        AcceptButton = btnOk;
        CancelButton = btnCancel;
    }

    private void LoadFromConfig()
    {
        _cboClass.Items.AddRange(_config.ClassNames.ToArray());
        _cboClass.SelectedItem = _config.SelectedClassName;
        if (_cboClass.SelectedItem == null && _cboClass.Items.Count > 0) _cboClass.SelectedIndex = 0;

        _cboFolderType.SelectedItem = _config.SelectedFolderSuffix;
        if (_cboFolderType.SelectedItem == null) _cboFolderType.SelectedIndex = 0;

        _numDelay.Value = _config.BaseDelayMs;
        _numJitter.Value = _config.JitterMs;
        _txtDateFormat.Text = _config.DateFormat;
    }

    private void SaveToConfig()
    {
        _config.ClassNames = _cboClass.Items.Cast<string>().ToList();
        _config.SelectedClassName = _cboClass.SelectedItem as string ?? _config.SelectedClassName;
        _config.SelectedFolderSuffix = _cboFolderType.SelectedItem as string ?? _config.SelectedFolderSuffix;
        _config.BaseDelayMs = (int)_numDelay.Value;
        _config.JitterMs = (int)_numJitter.Value;
        _config.DateFormat = string.IsNullOrWhiteSpace(_txtDateFormat.Text) ? _config.DateFormat : _txtDateFormat.Text;
        _config.Save();
    }
}
