// FavoritesManagerForm.cs
// Original clean-room code for the "Office Tabs" add-in (v2.3).
//
// Favorites manager dialog. v2.2 exposed favorites groups through
// ribbon DYNAMIC menus (getContent callbacks); v2.3's ribbon is
// static-only for guaranteed customUI validity, so group management
// moved here: pick a scope (this application / all of Office), pick a
// group, then Open / Close / Save / Add Files / Organize it, or create
// and delete groups. All operations delegate to the per-frame bar
// coordinator's favorites actions (v2.3.1: there is no single
// TabBarForm anymore — one bar exists per host frame) — this dialog
// holds no favorites logic of its own.

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    internal sealed class FavoritesManagerForm : Form
    {
        private readonly TabBarCoordinator _bar;
        private readonly RadioButton _scopeApp;
        private readonly RadioButton _scopeOffice;
        private readonly ListBox _groups;
        private readonly ListBox _files;

        public FavoritesManagerForm(TabBarCoordinator bar)
        {
            if (bar == null) throw new ArgumentNullException("bar");
            _bar = bar;

            Text = "Favorites — " + bar.HostScope;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(520, 380);
            Font = new Font("Segoe UI", 9f);

            var scopeLabel = new Label { Text = "Scope:", Left = 12, Top = 14, Width = 50 };
            Controls.Add(scopeLabel);
            _scopeApp = new RadioButton { Text = bar.HostScope + " (this application)", Left = 66, Top = 12, Width = 220, Checked = true };
            _scopeOffice = new RadioButton { Text = "Office (all applications)", Left = 290, Top = 12, Width = 210 };
            _scopeApp.CheckedChanged += delegate { if (_scopeApp.Checked) RefreshGroups(); };
            _scopeOffice.CheckedChanged += delegate { if (_scopeOffice.Checked) RefreshGroups(); };
            Controls.Add(_scopeApp);
            Controls.Add(_scopeOffice);

            var groupsLabel = new Label { Text = "Groups:", Left = 12, Top = 44, Width = 200 };
            Controls.Add(groupsLabel);
            _groups = new ListBox { Left = 12, Top = 66, Width = 220, Height = 240, IntegralHeight = false };
            _groups.SelectedIndexChanged += delegate { RefreshFiles(); };
            Controls.Add(_groups);

            var filesLabel = new Label { Text = "Files in group:", Left = 244, Top = 44, Width = 200 };
            Controls.Add(filesLabel);
            _files = new ListBox { Left = 244, Top = 66, Width = 264, Height = 240, IntegralHeight = false };
            Controls.Add(_files);

            int bx = 12;
            bx = AddButton("Open Group", bx, delegate { GroupAction("open"); });
            bx = AddButton("Close Group", bx, delegate { GroupAction("close"); });
            bx = AddButton("Save Group", bx, delegate { GroupAction("save"); });
            bx = AddButton("Add Files…", bx, delegate { GroupAction("addFiles"); });
            bx = AddButton("Organize…", bx, delegate { GroupAction("organize"); });

            int bx2 = 12;
            AddButtonAt("New Group…", bx2, 348, delegate { _bar.FavNewGroup(CurrentScope); RefreshGroups(); });
            AddButtonAt("Delete Group", bx2 + 104, 348, delegate
            {
                string name = SelectedGroup;
                if (name == null) return;
                if (MessageBox.Show(this, "Delete favorites group \"" + name + "\"?",
                        "Office Tabs", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) == DialogResult.OK)
                {
                    _bar.FavDeleteGroup(CurrentScope, name);
                    RefreshGroups();
                }
            });

            var close = new Button { Text = "Close", Left = 428, Top = 346, Width = 80, DialogResult = DialogResult.OK };
            Controls.Add(close);
            AcceptButton = close;
            CancelButton = close;

            RefreshGroups();
        }

        private string CurrentScope
        {
            get { return _scopeOffice.Checked ? FavoritesStore.OfficeScope : _bar.HostScope; }
        }

        private string SelectedGroup
        {
            get { return _groups.SelectedItem != null ? Convert.ToString(_groups.SelectedItem) : null; }
        }

        private int AddButton(string text, int x, Action onClick)
        {
            return AddButtonAt(text, x, 314, onClick);
        }

        private int AddButtonAt(string text, int x, int y, Action onClick)
        {
            var button = new Button { Text = text, Left = x, Top = y, Width = 96 };
            button.Click += delegate { onClick(); };
            Controls.Add(button);
            return x + 102;
        }

        private void GroupAction(string action)
        {
            string name = SelectedGroup;
            if (name == null) return;
            _bar.FavGroupAction(CurrentScope, name, action);
            RefreshGroups();
        }

        private void RefreshGroups()
        {
            string keep = SelectedGroup;
            _groups.Items.Clear();
            List<FavGroupData> groups = FavoritesStore.GetGroups(_bar.Favorites, CurrentScope);
            foreach (FavGroupData group in groups)
            {
                _groups.Items.Add(group.Name);
            }
            if (_groups.Items.Count > 0)
            {
                int index = keep != null ? _groups.Items.IndexOf(keep) : -1;
                _groups.SelectedIndex = index >= 0 ? index : 0;
            }
            RefreshFiles();
        }

        private void RefreshFiles()
        {
            _files.Items.Clear();
            string name = SelectedGroup;
            if (name == null) return;
            FavGroupData group = FavoritesStore.FindGroup(_bar.Favorites, CurrentScope, name);
            if (group == null) return;
            foreach (string path in group.Files)
            {
                _files.Items.Add(path);
            }
        }
    }
}
