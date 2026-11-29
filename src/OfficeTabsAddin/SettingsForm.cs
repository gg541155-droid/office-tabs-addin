// SettingsForm.cs
// Original clean-room code for the "Office Tabs" add-in (v2).
//
// Small settings dialog opened from the ribbon "Office Tabs" tab and
// from the bar's menu button. Edits the shared TabSettings:
//   * tab style: New / Classic
//   * max tab width (px, default 250)
//   * color-coded tabs on/off
//   * document grouping on/off
//   * bar placement: Below Ribbon / Above Ribbon
// The About line lives at the bottom of the same dialog.

using System;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public sealed class SettingsForm : Form
    {
        private readonly TabSettings _settings;
        private RadioButton _styleNew;
        private RadioButton _styleClassic;
        private NumericUpDown _maxWidth;
        private CheckBox _colorCoding;
        private CheckBox _grouping;
        private ComboBox _placement;
        private CheckBox _singleWindow;
        private CheckBox _warnOnClose;
        private CheckBox _wrapText;
        private ComboBox _selectedColor;

        public SettingsForm(TabSettings settings)
        {
            if (settings == null) throw new ArgumentNullException("settings");
            _settings = settings;

            Text = "Office Tabs — Settings";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(360, 430);
            Font = new Font("Segoe UI", 9f);

            int y = 14;

            var styleLabel = new Label { Text = "Tab style:", Left = 16, Top = y + 3, Width = 110 };
            Controls.Add(styleLabel);
            _styleNew = new RadioButton { Text = "New", Left = 130, Top = y, Width = 70, Checked = settings.Style == TabStyle.New };
            _styleClassic = new RadioButton { Text = "Classic", Left = 205, Top = y, Width = 80, Checked = settings.Style == TabStyle.Classic };
            Controls.Add(_styleNew);
            Controls.Add(_styleClassic);
            y += 32;

            var widthLabel = new Label { Text = "Max tab width:", Left = 16, Top = y + 3, Width = 110 };
            Controls.Add(widthLabel);
            _maxWidth = new NumericUpDown
            {
                Left = 130,
                Top = y,
                Width = 80,
                Minimum = 84,
                Maximum = 500,
                Increment = 10,
                Value = Math.Max(84, Math.Min(500, settings.MaxTabWidth))
            };
            Controls.Add(_maxWidth);
            var pxLabel = new Label { Text = "px", Left = 214, Top = y + 3, Width = 30 };
            Controls.Add(pxLabel);
            y += 32;

            _colorCoding = new CheckBox { Text = "Color-coded tabs", Left = 130, Top = y, Width = 200, Checked = settings.ColorCoding };
            Controls.Add(_colorCoding);
            y += 26;

            _grouping = new CheckBox { Text = "Document grouping", Left = 130, Top = y, Width = 200, Checked = settings.GroupingEnabled };
            Controls.Add(_grouping);
            y += 26;

            _singleWindow = new CheckBox { Text = "Single window (hide inactive)", Left = 130, Top = y, Width = 220, Checked = settings.SingleWindow };
            Controls.Add(_singleWindow);
            y += 26;

            _warnOnClose = new CheckBox { Text = "Close windows reminder", Left = 130, Top = y, Width = 220, Checked = settings.WarnOnCloseMultiple };
            Controls.Add(_warnOnClose);
            y += 26;

            _wrapText = new CheckBox { Text = "Wrap tab text", Left = 130, Top = y, Width = 200, Checked = settings.WrapTabText };
            Controls.Add(_wrapText);
            y += 32;

            var placementLabel = new Label { Text = "Bar placement:", Left = 16, Top = y + 3, Width = 110 };
            Controls.Add(placementLabel);
            _placement = new ComboBox
            {
                Left = 130,
                Top = y,
                Width = 180,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _placement.Items.Add("Below Ribbon");
            _placement.Items.Add("Above Ribbon");
            _placement.SelectedIndex = settings.Placement == BarPlacement.AboveRibbon ? 1 : 0;
            Controls.Add(_placement);
            y += 32;

            var colorLabel = new Label { Text = "Selected tab color:", Left = 16, Top = y + 3, Width = 110 };
            Controls.Add(colorLabel);
            _selectedColor = new ComboBox
            {
                Left = 130,
                Top = y,
                Width = 180,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            string[] colors = { "Default", "Blue", "Green", "Orange", "Purple", "Red" };
            _selectedColor.Items.AddRange(colors);
            int colorIndex = Array.IndexOf(colors, settings.SelectedTabColorName ?? "Default");
            _selectedColor.SelectedIndex = colorIndex >= 0 ? colorIndex : 0;
            Controls.Add(_selectedColor);
            y += 40;

            var about = new Label
            {
                Text = "Office Tabs v2.1 — original clean-room add-in.\nBrowser-style tabs for Excel, Word and PowerPoint.",
                Left = 16,
                Top = y,
                Width = 330,
                Height = 30,
                ForeColor = Color.Gray
            };
            Controls.Add(about);
            y += 42;

            var ok = new Button { Text = "OK", Left = 180, Top = y, Width = 75, DialogResult = DialogResult.OK };
            ok.Click += OnOk;
            Controls.Add(ok);
            var cancel = new Button { Text = "Cancel", Left = 265, Top = y, Width = 75, DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private void OnOk(object sender, EventArgs e)
        {
            _settings.Style = _styleClassic.Checked ? TabStyle.Classic : TabStyle.New;
            _settings.MaxTabWidth = (int)_maxWidth.Value;
            _settings.ColorCoding = _colorCoding.Checked;
            _settings.GroupingEnabled = _grouping.Checked;
            _settings.Placement = _placement.SelectedIndex == 1 ? BarPlacement.AboveRibbon : BarPlacement.BelowRibbon;
            _settings.SingleWindow = _singleWindow.Checked;
            _settings.WarnOnCloseMultiple = _warnOnClose.Checked;
            _settings.WrapTabText = _wrapText.Checked;
            _settings.SelectedTabColorName = Convert.ToString(_selectedColor.SelectedItem);
            _settings.Save();
        }
    }
}
