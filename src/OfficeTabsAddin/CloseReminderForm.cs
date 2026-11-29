// CloseReminderForm.cs
// Original clean-room code for the "Office Tabs" add-in (v2.1).
//
// The close-windows reminder, mirroring the reference product's dialog:
// shown when the visible window is about to close while other (hidden,
// in single-window mode) tabs exist.
//
//   "Multiple windows are about to be closed. Are you sure you want
//    to continue?"
//   [x] Don't warn me when closing windows
//   [ OK ]  [ Close Active ]  [ Cancel ]
//
// OK = close everything, Close Active = close only the active
// document, Cancel = do nothing. DontWarnAgain persists the
// WarnOnCloseMultiple setting as off.

using System;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public enum CloseReminderResult
    {
        Cancel = 0,
        CloseAll = 1,
        CloseActive = 2
    }

    public sealed class CloseReminderForm : Form
    {
        private readonly CheckBox _dontWarn;

        public CloseReminderResult Result { get; private set; }
        public bool DontWarnAgain { get { return _dontWarn.Checked; } }

        public CloseReminderForm()
        {
            Result = CloseReminderResult.Cancel;

            Text = "Office Tabs";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(430, 150);
            Font = new Font("Segoe UI", 9f);

            var message = new Label
            {
                Text = "Multiple windows are about to be closed. Are you sure you want to continue?",
                Left = 16,
                Top = 16,
                Width = 400,
                Height = 36
            };
            Controls.Add(message);

            _dontWarn = new CheckBox
            {
                Text = "Don't warn me when closing windows",
                Left = 16,
                Top = 58,
                Width = 300
            };
            Controls.Add(_dontWarn);

            var ok = new Button { Text = "OK", Left = 70, Top = 100, Width = 100 };
            ok.Click += delegate { Result = CloseReminderResult.CloseAll; DialogResult = DialogResult.OK; Close(); };
            Controls.Add(ok);

            var closeActive = new Button { Text = "Close Active", Left = 180, Top = 100, Width = 110 };
            closeActive.Click += delegate { Result = CloseReminderResult.CloseActive; DialogResult = DialogResult.OK; Close(); };
            Controls.Add(closeActive);

            var cancel = new Button { Text = "Cancel", Left = 300, Top = 100, Width = 100, DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            CancelButton = cancel;
        }
    }
}
