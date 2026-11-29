// Favorites.cs
// Original clean-room code for the "Office Tabs" add-in (v2.2).
//
// Favorites, modelled on the reference product's menus as photographed
// by the user: saved GROUPS of files in two scopes —
//   * "<Host> Favorites"  (per host app: "Excel" / "Word" / "PowerPoint")
//   * "Office Favorites"  (shared across all hosts)
// A group is a name plus an ordered list of file paths. Everything lives
// in one JSON file: %AppData%\OfficeTabsAddin\favorites.json
// Backup = export one scope to a JSON file / import (merge) from one.

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    [DataContract]
    public sealed class FavGroupData
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public List<string> Files { get; set; }

        public FavGroupData()
        {
            Files = new List<string>();
        }
    }

    [DataContract]
    public sealed class FavoritesFile
    {
        /// <summary>Scope key ("Excel"/"Word"/"PowerPoint"/"Office") -> groups.</summary>
        [DataMember]
        public Dictionary<string, List<FavGroupData>> Scopes { get; set; }

        public FavoritesFile()
        {
            Scopes = new Dictionary<string, List<FavGroupData>>(StringComparer.OrdinalIgnoreCase);
        }
    }

    public static class FavoritesStore
    {
        public const string OfficeScope = "Office";

        public static string StorePath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "OfficeTabsAddin");
                return Path.Combine(dir, "favorites.json");
            }
        }

        public static FavoritesFile Load()
        {
            try
            {
                if (File.Exists(StorePath))
                {
                    using (var stream = new FileStream(StorePath, FileMode.Open, FileAccess.Read))
                    {
                        var serializer = new DataContractJsonSerializer(typeof(FavoritesFile));
                        var file = serializer.ReadObject(stream) as FavoritesFile;
                        if (file != null)
                        {
                            if (file.Scopes == null)
                                file.Scopes = new Dictionary<string, List<FavGroupData>>(StringComparer.OrdinalIgnoreCase);
                            var nullScopes = new List<string>();
                            foreach (var pair in file.Scopes)
                                if (pair.Value == null) nullScopes.Add(pair.Key);
                            foreach (string scopeKey in nullScopes)
                                file.Scopes[scopeKey] = new List<FavGroupData>();
                            return file;
                        }
                    }
                }
            }
            catch (Exception) { /* Corrupt file: start empty rather than fail. */ }
            return new FavoritesFile();
        }

        public static void Save(FavoritesFile file)
        {
            try
            {
                string dir = Path.GetDirectoryName(StorePath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                using (var stream = new FileStream(StorePath, FileMode.Create, FileAccess.Write))
                {
                    var serializer = new DataContractJsonSerializer(typeof(FavoritesFile));
                    serializer.WriteObject(stream, file);
                }
            }
            catch (Exception) { /* Favorites are a convenience; never fail the add-in. */ }
        }

        public static List<FavGroupData> GetGroups(FavoritesFile file, string scope)
        {
            List<FavGroupData> groups;
            if (!file.Scopes.TryGetValue(scope, out groups) || groups == null)
            {
                groups = new List<FavGroupData>();
                file.Scopes[scope] = groups;
            }
            return groups;
        }

        public static FavGroupData FindGroup(FavoritesFile file, string scope, string name)
        {
            foreach (FavGroupData group in GetGroups(file, scope))
            {
                if (string.Equals(group.Name, name, StringComparison.OrdinalIgnoreCase)) return group;
            }
            return null;
        }

        public static FavGroupData GetOrCreateGroup(FavoritesFile file, string scope, string name)
        {
            FavGroupData group = FindGroup(file, scope, name);
            if (group == null)
            {
                group = new FavGroupData { Name = name };
                GetGroups(file, scope).Add(group);
            }
            if (group.Files == null) group.Files = new List<string>();
            return group;
        }

        /// <summary>Default group name in the reference product's style: the first free "N".</summary>
        public static string NextDefaultGroupName(FavoritesFile file, string scope)
        {
            int n = 1;
            while (FindGroup(file, scope, n.ToString()) != null) n++;
            return n.ToString();
        }

        public static void AddFile(FavGroupData group, string path)
        {
            if (group == null || string.IsNullOrEmpty(path)) return;
            if (group.Files == null) group.Files = new List<string>();
            foreach (string existing in group.Files)
            {
                if (string.Equals(existing, path, StringComparison.OrdinalIgnoreCase)) return;
            }
            group.Files.Add(path);
        }

        /// <summary>Writes a JSON file containing ONLY the given scope (Backup > Export).</summary>
        public static void ExportScope(FavoritesFile file, string scope, string path)
        {
            var export = new FavoritesFile();
            export.Scopes[scope] = GetGroups(file, scope);
            using (var stream = new FileStream(path, FileMode.Create, FileAccess.Write))
            {
                var serializer = new DataContractJsonSerializer(typeof(FavoritesFile));
                serializer.WriteObject(stream, export);
            }
        }

        /// <summary>Merges every scope/group from an imported file into the store. Returns groups touched.</summary>
        public static int ImportMerge(FavoritesFile target, string path)
        {
            FavoritesFile imported;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read))
            {
                var serializer = new DataContractJsonSerializer(typeof(FavoritesFile));
                imported = serializer.ReadObject(stream) as FavoritesFile;
            }
            if (imported == null || imported.Scopes == null) return 0;
            int touched = 0;
            foreach (KeyValuePair<string, List<FavGroupData>> pair in imported.Scopes)
            {
                if (pair.Value == null) continue;
                foreach (FavGroupData source in pair.Value)
                {
                    if (source == null || string.IsNullOrEmpty(source.Name)) continue;
                    FavGroupData group = GetOrCreateGroup(target, pair.Key, source.Name);
                    if (source.Files != null)
                    {
                        foreach (string file in source.Files) AddFile(group, file);
                    }
                    touched++;
                }
            }
            return touched;
        }
    }

    /// <summary>Small modal text prompt (group names, rename, ...).</summary>
    public static class InputDialog
    {
        public static string Prompt(IWin32Window owner, string title, string label, string initial)
        {
            using (var dialog = new Form())
            {
                dialog.Text = title;
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.StartPosition = FormStartPosition.CenterScreen;
                dialog.ClientSize = new Size(300, 112);
                dialog.Font = new Font("Segoe UI", 9f);

                var lbl = new Label { Text = label, Left = 12, Top = 10, Width = 276 };
                var box = new TextBox { Left = 12, Top = 34, Width = 276, Text = initial ?? string.Empty };
                var ok = new Button { Text = "OK", Left = 132, Top = 72, Width = 75, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", Left = 213, Top = 72, Width = 75, DialogResult = DialogResult.Cancel };
                dialog.Controls.Add(lbl);
                dialog.Controls.Add(box);
                dialog.Controls.Add(ok);
                dialog.Controls.Add(cancel);
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;

                return dialog.ShowDialog(owner) == DialogResult.OK ? box.Text.Trim() : null;
            }
        }
    }

    /// <summary>Lets the user pick an existing favorites group or create a new one.</summary>
    public sealed class GroupPickerForm : Form
    {
        private readonly ListBox _list;
        public string SelectedGroup { get; private set; }

        public GroupPickerForm(string title, List<string> groupNames)
        {
            Text = title;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(280, 240);
            Font = new Font("Segoe UI", 9f);

            var label = new Label { Text = "Choose a group:", Left = 12, Top = 10, Width = 250 };
            Controls.Add(label);

            _list = new ListBox { Left = 12, Top = 34, Width = 256, Height = 130 };
            foreach (string name in groupNames) _list.Items.Add(name);
            if (_list.Items.Count > 0) _list.SelectedIndex = 0;
            _list.DoubleClick += delegate { AcceptSelection(); };
            Controls.Add(_list);

            var newButton = new Button { Text = "New Group…", Left = 12, Top = 172, Width = 100 };
            newButton.Click += delegate
            {
                string name = InputDialog.Prompt(this, "New Group", "Group name:", string.Empty);
                if (!string.IsNullOrEmpty(name))
                {
                    SelectedGroup = name;
                    DialogResult = DialogResult.OK;
                    Close();
                }
            };
            Controls.Add(newButton);

            var ok = new Button { Text = "OK", Left = 118, Top = 172, Width = 70 };
            ok.Click += delegate { AcceptSelection(); };
            Controls.Add(ok);
            var cancel = new Button { Text = "Cancel", Left = 198, Top = 172, Width = 70, DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private void AcceptSelection()
        {
            if (_list.SelectedItem == null) return;
            SelectedGroup = Convert.ToString(_list.SelectedItem);
            DialogResult = DialogResult.OK;
            Close();
        }

        /// <summary>Shows the picker; returns the group name or null when cancelled.</summary>
        public static string Pick(IWin32Window owner, string title, List<string> groupNames)
        {
            using (var form = new GroupPickerForm(title, groupNames))
            {
                return form.ShowDialog(owner) == DialogResult.OK ? form.SelectedGroup : null;
            }
        }
    }

    /// <summary>Organize one favorites group: rename it, remove files, or delete it.</summary>
    public sealed class OrganizeGroupForm : Form
    {
        private readonly FavGroupData _group;
        private readonly TextBox _nameBox;
        private readonly ListBox _files;
        public bool Deleted { get; private set; }
        public bool Changed { get; private set; }

        public OrganizeGroupForm(FavGroupData group)
        {
            _group = group;
            Text = "Organize Group";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(420, 320);
            Font = new Font("Segoe UI", 9f);

            var nameLabel = new Label { Text = "Group name:", Left = 12, Top = 12, Width = 90 };
            Controls.Add(nameLabel);
            _nameBox = new TextBox { Left = 104, Top = 9, Width = 300, Text = group.Name ?? string.Empty };
            Controls.Add(_nameBox);

            _files = new ListBox { Left = 12, Top = 44, Width = 392, Height = 190 };
            if (group.Files != null)
            {
                foreach (string file in group.Files) _files.Items.Add(file);
            }
            Controls.Add(_files);

            var remove = new Button { Text = "Remove File", Left = 12, Top = 242, Width = 100 };
            remove.Click += delegate
            {
                if (_files.SelectedItem == null) return;
                string path = Convert.ToString(_files.SelectedItem);
                _files.Items.Remove(_files.SelectedItem);
                if (_group.Files != null) _group.Files.Remove(path);
                Changed = true;
            };
            Controls.Add(remove);

            var delete = new Button { Text = "Delete Group", Left = 120, Top = 242, Width = 100 };
            delete.Click += delegate
            {
                if (MessageBox.Show(this, "Delete this group?", "Organize Group",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    Deleted = true;
                    Changed = true;
                    DialogResult = DialogResult.OK;
                    Close();
                }
            };
            Controls.Add(delete);

            var ok = new Button { Text = "OK", Left = 248, Top = 242, Width = 75 };
            ok.Click += delegate
            {
                string name = _nameBox.Text.Trim();
                if (!string.IsNullOrEmpty(name) && !string.Equals(name, _group.Name, StringComparison.Ordinal))
                {
                    _group.Name = name;
                    Changed = true;
                }
                DialogResult = DialogResult.OK;
                Close();
            };
            Controls.Add(ok);
            var cancel = new Button { Text = "Cancel", Left = 329, Top = 242, Width = 75, DialogResult = DialogResult.Cancel };
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }
    }
}
