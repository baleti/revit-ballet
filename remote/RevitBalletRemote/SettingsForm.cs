using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace RevitBalletRemote
{
    /// <summary>
    /// Settings of the Revit Ballet windows. Each setting is one small file in %APPDATA%\revit-ballet\runtime (the add-in reads them the next
    /// time it needs them, no restart), the same files the add-in's own settings use.
    /// </summary>
    internal sealed class SettingsForm : Form
    {
        private static string Dir { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "revit-ballet", "runtime"); } }

        private static bool Read(string name, bool fallback)
        {
            try
            {
                string f = Path.Combine(Dir, name);
                if (File.Exists(f)) return string.Equals(File.ReadAllText(f).Trim(), "true", StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception) { }
            return fallback;
        }

        private static void Write(string name, bool value)
        {
            Directory.CreateDirectory(Dir);
            File.WriteAllText(Path.Combine(Dir, name), value ? "true" : "false");
        }

        public SettingsForm()
        {
            Text = "Revit Ballet settings";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = true;
            Font = new Font("Segoe UI", 9f);
            ClientSize = new Size(520, 210);

            var live = new CheckBox { Left = 16, Top = 18, Width = 488, Height = 22, Text = "Lists follow the model live", Checked = Read("datagrid-live-update", false) };
            var liveHelp = new Label
            {
                Left = 36, Top = 42, Width = 468, Height = 48, ForeColor = SystemColors.GrayText,
                Text = "Open view and sheet lists refresh by themselves when the model changes. Off: a \"update available\" marker appears at the right of the status bar and F5 refreshes."
            };
            var modeless = new CheckBox { Left = 16, Top = 100, Width = 488, Height = 22, Text = "Data grids stay open next to Revit (modeless)", Checked = Read("datagrid-modeless", true) };
            var modelessHelp = new Label
            {
                Left = 36, Top = 124, Width = 468, Height = 34, ForeColor = SystemColors.GrayText,
                Text = "Off: a grid blocks Revit until you close it, as the older dialogs did."
            };
            var ok = new Button { Text = "OK", Left = 344, Top = 168, Width = 76, DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "Cancel", Left = 428, Top = 168, Width = 76, DialogResult = DialogResult.Cancel };
            AcceptButton = ok; CancelButton = cancel;
            ok.Click += (s, e) =>
            {
                try { Write("datagrid-live-update", live.Checked); Write("datagrid-modeless", modeless.Checked); }
                catch (Exception ex) { MessageBox.Show(this, "Could not save the settings: " + ex.Message, "Revit Ballet"); }
            };
            Controls.AddRange(new Control[] { live, liveHelp, modeless, modelessHelp, ok, cancel });
        }
    }
}
