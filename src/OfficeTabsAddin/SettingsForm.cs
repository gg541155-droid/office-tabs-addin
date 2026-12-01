// SettingsForm.cs
// Original clean-room code for the "Office Tabs" add-in.
//
// Options dialog (v2.2), opened from the ribbon "Office Tabs" tab and
// from the tab right-click menu. Two tabs mirroring the reference
// product's Options Center photographed by the user:
//
//   "General & Position" — double/middle-click behaviour, drag & drop,
//   bold active tab, warn-on-close-all, tab icon, single-window mode,
//   hide-when-one-tab, double-click-bar-new, Alt+N tab selection,
//   Ctrl+Tab / Ctrl+Shift+Tab (fixed), Ctrl+Q bar toggle, Position.
//
//   "Style & Color" — tab style (New/Classic), tab shape, layout
//   (Compression / Multi-line), max tab width in characters, fixed tab
//   width in px, legacy max width px cap, font size, colour coding,
//   grouping, wrap text, and the Customize-colors pickers.

using System;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public sealed class SettingsForm : Form
    {
        private readonly TabSettings _settings;

        // General & Position
        private CheckBox _doubleClickClose;
        private CheckBox _middleClickClose;
        private CheckBox _dragTabs;
        private CheckBox _boldActive;
        private CheckBox _warnOnClose;
        private CheckBox _showIcon;
        private CheckBox _singleWindow;
        private CheckBox _hideWhenSingle;
        private CheckBox _doubleClickBarNew;
        private CheckBox _altNSelect;
        private CheckBox _ctrlQToggle;
        private CheckBox _restoreOnStartup; // v2.3
        private ComboBox _placement;

        // Style & Color
        private RadioButton _styleNew;
        private RadioButton _styleClassic;
        private ComboBox _shape;
        private ComboBox _layout;
        private NumericUpDown _maxChars;
        private NumericUpDown _fixedWidth;
        private NumericUpDown _maxWidthPx;
        private NumericUpDown _fontSize;
        private CheckBox _colorCoding;
        private CheckBox _grouping;
        private CheckBox _wrapText;
        private ComboBox _selectedColorPreset;
        private CheckBox _customizeColors;
        private Button _selectedColorButton;
        private Button _normalColorButton;
        private int _selectedColorArgb;
        private int _normalColorArgb;

        // Index-aligned with the TabShape enum values.
        private static readonly string[] ShapeNames =
        {
            "Slanted Edge", "Imitate Chrome", "Right Angle", "Left Rounded", "Right Rounded", "Edge (Rounded)"
        };

        public SettingsForm(TabSettings settings)
        {
            if (settings == null) throw new ArgumentNullException("settings");
            _settings = settings;
            _selectedColorArgb = settings.SelectedColorArgb;
            _normalColorArgb = settings.NormalColorArgb;

            Text = "Office Tabs — Options";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(430, 520);
            Font = new Font("Segoe UI", 9f);

            var tabs = new TabControl { Left = 10, Top = 10, Width = 410, Height = 440 };
            tabs.TabPages.Add(BuildGeneralPage(settings));
            tabs.TabPages.Add(BuildStylePage(settings));
            Controls.Add(tabs);

            var about = new Label
            {
                Text = "Office Tabs v" + typeof(SettingsForm).Assembly.GetName().Version.ToString(3) + " — original clean-room add-in. Browser-style tabs for Excel, Word and PowerPoint.",
                Left = 12,
                Top = 456,
                Width = 410,
                Height = 16,
                ForeColor = Color.Gray
            };
            Controls.Add(about);

            var ok = new Button { Text = "OK", Left = 255, Top = 482, Width = 80, DialogResult = DialogResult.OK };
            ok.Click += OnOk;
            Controls.Add(ok);
            var cancel = new Button { Text = "Cancel", Left = 343, Top = 482, Width = 80, DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private TabPage BuildGeneralPage(TabSettings s)
        {
            var page = new TabPage("General & Position");
            int y = 16;
            const int left = 18;

            _doubleClickClose = AddCheck(page, "Double-click a tab closes it", s.DoubleClickClose, left, ref y);
            _middleClickClose = AddCheck(page, "Middle-click a tab closes it", s.MiddleClickClose, left, ref y);
            _dragTabs = AddCheck(page, "Drag and drop tabs to reorder", s.DragTabs, left, ref y);
            _boldActive = AddCheck(page, "Bold font for the current tab", s.BoldActiveTab, left, ref y);
            _warnOnClose = AddCheck(page, "Warn when closing all tabs", s.WarnOnCloseMultiple, left, ref y);
            _showIcon = AddCheck(page, "Show icon on tab", s.ShowIconOnTab, left, ref y);
            _singleWindow = AddCheck(page, "Single-window mode (hide inactive document windows)", s.SingleWindow, left, ref y);
            _hideWhenSingle = AddCheck(page, "Hide tab bar when there is one tab", s.HideWhenSingleTab, left, ref y);
            _doubleClickBarNew = AddCheck(page, "Double-click tab bar creates a new document", s.DoubleClickBarNew, left, ref y);
            _altNSelect = AddCheck(page, "Alt+N selects tab N (Alt+1 … Alt+9)", s.AltNSelect, left, ref y);
            _ctrlQToggle = AddCheck(page, "Hide/display tab bar shortcut: Ctrl+Q", s.CtrlQToggle, left, ref y);
            _restoreOnStartup = AddCheck(page, "Restore open files on startup", s.RestoreOnStartup, left, ref y);

            y += 6;
            var shortcuts = new Label
            {
                Text = "Tab switching:  Ctrl+Tab / Ctrl+Shift+Tab      Reopen closed tab:  Ctrl+Shift+T",
                Left = left,
                Top = y,
                Width = 380,
                ForeColor = Color.Gray
            };
            page.Controls.Add(shortcuts);
            y += 30;

            var placementLabel = new Label { Text = "Position:", Left = left, Top = y + 3, Width = 90 };
            page.Controls.Add(placementLabel);
            _placement = new ComboBox
            {
                Left = 112,
                Top = y,
                Width = 200,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _placement.Items.Add("Below Ribbon");
            _placement.Items.Add("Above Ribbon");
            _placement.SelectedIndex = s.Placement == BarPlacement.AboveRibbon ? 1 : 0;
            page.Controls.Add(_placement);

            return page;
        }

        private TabPage BuildStylePage(TabSettings s)
        {
            var page = new TabPage("Style & Color");
            int y = 16;
            const int left = 18;

            var styleLabel = new Label { Text = "Tab style:", Left = left, Top = y + 3, Width = 110 };
            page.Controls.Add(styleLabel);
            _styleNew = new RadioButton { Text = "New", Left = 132, Top = y, Width = 70, Checked = s.Style == TabStyle.New };
            _styleClassic = new RadioButton { Text = "Classic", Left = 207, Top = y, Width = 90, Checked = s.Style == TabStyle.Classic };
            page.Controls.Add(_styleNew);
            page.Controls.Add(_styleClassic);
            y += 30;

            var shapeLabel = new Label { Text = "Tab shape:", Left = left, Top = y + 3, Width = 110 };
            page.Controls.Add(shapeLabel);
            _shape = new ComboBox { Left = 132, Top = y, Width = 200, DropDownStyle = ComboBoxStyle.DropDownList };
            _shape.Items.AddRange(ShapeNames);
            _shape.SelectedIndex = (int)s.Shape;
            page.Controls.Add(_shape);
            y += 30;

            var layoutLabel = new Label { Text = "Layout:", Left = left, Top = y + 3, Width = 110 };
            page.Controls.Add(layoutLabel);
            _layout = new ComboBox { Left = 132, Top = y, Width = 200, DropDownStyle = ComboBoxStyle.DropDownList };
            _layout.Items.Add("Compression");
            _layout.Items.Add("Multi-line");
            _layout.SelectedIndex = s.LayoutMode == TabLayoutMode.MultiLine ? 1 : 0;
            page.Controls.Add(_layout);
            y += 34;

            _maxChars = AddNumber(page, "Max tab width (characters):", s.MaxTabWidthChars, 10, 300, left, ref y);
            _fixedWidth = AddNumber(page, "Fixed tab width (px, 0 = off):", s.FixedTabWidth, 0, 600, left, ref y);
            _maxWidthPx = AddNumber(page, "Max tab width (px cap):", s.MaxTabWidth, 84, 500, left, ref y);
            _fontSize = AddNumber(page, "Tab font size:", s.TabFontSize, 7, 14, left, ref y);

            y += 4;
            _colorCoding = AddCheck(page, "Color-coded tabs (automatic accents)", s.ColorCoding, left, ref y);
            _grouping = AddCheck(page, "Document grouping", s.GroupingEnabled, left, ref y);
            _wrapText = AddCheck(page, "Wrap tab text", s.WrapTabText, left, ref y);

            var colorLabel = new Label { Text = "Selected tab color preset:", Left = left, Top = y + 3, Width = 170 };
            page.Controls.Add(colorLabel);
            _selectedColorPreset = new ComboBox { Left = 192, Top = y, Width = 140, DropDownStyle = ComboBoxStyle.DropDownList };
            string[] colors = { "Default", "Blue", "Green", "Orange", "Purple", "Red" };
            _selectedColorPreset.Items.AddRange(colors);
            int colorIndex = Array.IndexOf(colors, s.SelectedTabColorName ?? "Default");
            _selectedColorPreset.SelectedIndex = colorIndex >= 0 ? colorIndex : 0;
            page.Controls.Add(_selectedColorPreset);
            y += 32;

            _customizeColors = AddCheck(page, "Customize tab colors:", s.CustomizeColors, left, ref y);
            _selectedColorButton = AddColorButton(page, "Selected tab…", _selectedColorArgb, left, y);
            _normalColorButton = AddColorButton(page, "Normal tab…", _normalColorArgb, left + 130, y);
            y += 34;
            var hint = new Label
            {
                Text = "Custom colors apply when \"Customize tab colors\" is on.",
                Left = left,
                Top = y,
                Width = 380,
                ForeColor = Color.Gray
            };
            page.Controls.Add(hint);

            return page;
        }

        private static CheckBox AddCheck(TabPage page, string text, bool value, int left, ref int y)
        {
            var box = new CheckBox { Text = text, Left = left, Top = y, Width = 380, Checked = value };
            page.Controls.Add(box);
            y += 25;
            return box;
        }

        private static NumericUpDown AddNumber(TabPage page, string label, int value, int min, int max, int left, ref int y)
        {
            var lbl = new Label { Text = label, Left = left, Top = y + 3, Width = 210 };
            page.Controls.Add(lbl);
            var num = new NumericUpDown
            {
                Left = left + 214,
                Top = y,
                Width = 80,
                Minimum = min,
                Maximum = max,
                Value = Math.Max(min, Math.Min(max, value))
            };
            page.Controls.Add(num);
            y += 28;
            return num;
        }

        private Button AddColorButton(TabPage page, string text, int argb, int left, int y)
        {
            var button = new Button { Text = text, Left = left, Top = y, Width = 120 };
            if (argb != 0) button.BackColor = Color.FromArgb(argb);
            button.Click += delegate
            {
                using (var dialog = new ColorDialog())
                {
                    if (button.BackColor != Color.Empty && button.BackColor != SystemColors.Control)
                    {
                        dialog.Color = button.BackColor;
                    }
                    if (dialog.ShowDialog(this) == DialogResult.OK)
                    {
                        button.BackColor = dialog.Color;
                        if (button == _selectedColorButton) _selectedColorArgb = dialog.Color.ToArgb();
                        if (button == _normalColorButton) _normalColorArgb = dialog.Color.ToArgb();
                    }
                }
            };
            page.Controls.Add(button);
            return button;
        }

        private void OnOk(object sender, EventArgs e)
        {
            // General & Position
            _settings.DoubleClickClose = _doubleClickClose.Checked;
            _settings.MiddleClickClose = _middleClickClose.Checked;
            _settings.DragTabs = _dragTabs.Checked;
            _settings.BoldActiveTab = _boldActive.Checked;
            _settings.WarnOnCloseMultiple = _warnOnClose.Checked;
            _settings.ShowIconOnTab = _showIcon.Checked;
            _settings.SingleWindow = _singleWindow.Checked;
            _settings.HideWhenSingleTab = _hideWhenSingle.Checked;
            _settings.DoubleClickBarNew = _doubleClickBarNew.Checked;
            _settings.AltNSelect = _altNSelect.Checked;
            _settings.CtrlQToggle = _ctrlQToggle.Checked;
            _settings.RestoreOnStartup = _restoreOnStartup.Checked;
            _settings.Placement = _placement.SelectedIndex == 1 ? BarPlacement.AboveRibbon : BarPlacement.BelowRibbon;

            // Style & Color
            _settings.Style = _styleClassic.Checked ? TabStyle.Classic : TabStyle.New;
            _settings.Shape = (TabShape)_shape.SelectedIndex;
            _settings.LayoutMode = _layout.SelectedIndex == 1 ? TabLayoutMode.MultiLine : TabLayoutMode.Compression;
            _settings.MaxTabWidthChars = (int)_maxChars.Value;
            _settings.FixedTabWidth = (int)_fixedWidth.Value;
            _settings.MaxTabWidth = (int)_maxWidthPx.Value;
            _settings.TabFontSize = (int)_fontSize.Value;
            _settings.ColorCoding = _colorCoding.Checked;
            _settings.GroupingEnabled = _grouping.Checked;
            _settings.WrapTabText = _wrapText.Checked;
            _settings.SelectedTabColorName = Convert.ToString(_selectedColorPreset.SelectedItem);
            _settings.CustomizeColors = _customizeColors.Checked;
            _settings.SelectedColorArgb = _selectedColorArgb;
            _settings.NormalColorArgb = _normalColorArgb;

            _settings.Save();
        }
    }
}
