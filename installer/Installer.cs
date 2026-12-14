using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml.Linq;
using Microsoft.Win32;

namespace RevitBalletInstaller
{
    internal static class Program
    {
        [DllImport("kernel32.dll")]
        private static extern bool AttachConsole(int processId);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GetStdHandle(int which);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

        /// <summary>
        /// The installer is a Windows-subsystem program (no console window flashes when it is double-clicked). When it is run from a terminal in
        /// quiet mode, borrow the parent's console so its output still shows there; output redirected by the caller (a file or a pipe) already works.
        /// </summary>
        private static void AttachParentConsole()
        {
            try
            {
                AttachConsole(-1);   // ATTACH_PARENT_PROCESS; fails harmlessly when there is no parent console
                RepairStream(-11, "CONOUT$", true);
                RepairStream(-12, "CONOUT$", false);
            }
            catch { }
        }

        private static void RepairStream(int stdHandle, string device, bool isOut)
        {
            var h = GetStdHandle(stdHandle);
            if (h != IntPtr.Zero && h != new IntPtr(-1)) return;   // redirected by the caller: the runtime already uses it
            var f = CreateFile(device, 0x40000000 /*GENERIC_WRITE*/, 3, IntPtr.Zero, 3 /*OPEN_EXISTING*/, 0, IntPtr.Zero);
            if (f == new IntPtr(-1) || f == IntPtr.Zero) return;
            var w = new StreamWriter(new FileStream(new Microsoft.Win32.SafeHandles.SafeFileHandle(f, true), FileAccess.Write)) { AutoFlush = true };
            if (isOut) Console.SetOut(w); else Console.SetError(w);
        }

        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string exeName = Path.GetFileName(Assembly.GetExecutingAssembly().Location).ToLower();
            bool isUninstaller = exeName.Contains("uninstall") || (args.Length > 0 && args[0] == "/uninstall");
            bool quietMode = args.Any(arg => arg.Equals("/q", StringComparison.OrdinalIgnoreCase) ||
                                             arg.Equals("/quiet", StringComparison.OrdinalIgnoreCase) ||
                                             arg.Equals("-q", StringComparison.OrdinalIgnoreCase) ||
                                             arg.Equals("--quiet", StringComparison.OrdinalIgnoreCase));

            // --verbosity 0/1/2: controls output detail in quiet mode.
            //   0 = one-line summary only
            //   1 = grouped list (default)
            //   2 = paths, file counts, registry operations
            int verbosity = 1;
            for (int i = 0; i < args.Length - 1; i++)
            {
                if (args[i].Equals("--verbosity", StringComparison.OrdinalIgnoreCase) ||
                    args[i].Equals("-V", StringComparison.Ordinal))
                {
                    int.TryParse(args[i + 1], out verbosity);
                    verbosity = Math.Max(0, Math.Min(2, verbosity));
                }
            }

            // --hot-reload: also copy DLLs to %appdata%\revit-ballet\hot-reload\{year}\
            // so InvokeAddinCommand can pick them up immediately without restarting Revit
            bool hotReload = args.Any(arg => arg.Equals("--hot-reload", StringComparison.OrdinalIgnoreCase));

            // --engines all|none|name[,name...]: which script engines to install under engines/<name>/ (default: all).
            // Engines are separate components (embedded compilers/interpreters are what antivirus products flag), so they can be left out.
            for (int i = 0; i < args.Length - 1; i++)
            {
                if (!args[i].Equals("--engines", StringComparison.OrdinalIgnoreCase)) continue;
                var v = args[i + 1].Trim();
                if (v.Equals("all", StringComparison.OrdinalIgnoreCase)) BalletInstaller.EnabledEngines = null;
                else if (v.Equals("none", StringComparison.OrdinalIgnoreCase)) BalletInstaller.EnabledEngines = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                else BalletInstaller.EnabledEngines = new HashSet<string>(v.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()), StringComparer.OrdinalIgnoreCase);
            }

            // --shortcuts none|ballet|all|auto   (interactive default: ask; quiet default: auto = the classic behaviour)
            // --shortcuts-report                   print which bundled shortcuts clash with the current ones, change nothing
            for (int i = 0; i < args.Length; i++)
            {
                if (args[i].Equals("--shortcuts-report", StringComparison.OrdinalIgnoreCase)) { BalletInstaller.ShortcutsReportOnly = true; quietMode = true; }
                if (args[i].Equals("--shortcuts", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    ShortcutMode m;
                    if (Enum.TryParse(args[i + 1].Trim(), true, out m) && m != ShortcutMode.Prompt) BalletInstaller.ShortcutsMode = m;
                    else if (!Enum.TryParse(args[i + 1].Trim(), true, out m)) Console.Error.WriteLine("Warning: unknown --shortcuts value '" + args[i + 1] + "' (valid: prompt, auto, none, ballet, all); using the default.");
                }
            }

            // --remote-picker ask|on|off|keep: the optional remote command picker (tray program, hotkey Win+`).
            //   interactive default: ask (unchecked unless installed); quiet default: keep what is there
            for (int i = 0; i < args.Length - 1; i++)
            {
                RemotePickerMode rp;
                if (args[i].Equals("--remote-picker", StringComparison.OrdinalIgnoreCase) && Enum.TryParse(args[i + 1].Trim(), true, out rp))
                    BalletInstaller.RemotePicker = rp;
            }

            // Interactive mode uses UI dialogs; quiet mode (scripts, ssh) prints to the console it was started from.
            if (quietMode) AttachParentConsole();

            if (isUninstaller)
            {
                new BalletUninstaller().Run(quietMode, verbosity);
            }
            else
            {
                new BalletInstaller().Run(quietMode, verbosity, hotReload);
            }
        }
    }

    public partial class BalletInstaller
    {
        private const string PRODUCT_NAME = "Revit Ballet";
        private const string UNINSTALL_KEY = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\RevitBallet";

        private readonly List<RevitInstallation> installations = new List<RevitInstallation>();
        private readonly List<InstallationResult> installationResults = new List<InstallationResult>();
        /// <summary>Engines to install (null = all). Set from --engines.</summary>
        public static HashSet<string> EnabledEngines;

        private static bool EngineAllowed(string targetFileName)
        {
            if (EnabledEngines == null) return true;
            var t = targetFileName.Replace('\\', '/');
            if (!t.StartsWith("engines/", StringComparison.OrdinalIgnoreCase)) return true;
            var parts = t.Split('/');
            return parts.Length > 2 && EnabledEngines.Contains(parts[1]);
        }

        /// <summary>With an explicit --engines list, engines that were installed earlier but are no longer wanted are removed.</summary>
        private static void RemoveDisabledEngines(string targetFolder)
        {
            if (EnabledEngines == null) return;
            var root = Path.Combine(targetFolder, "engines");
            if (!Directory.Exists(root)) return;
            foreach (var dir in Directory.GetDirectories(root))
                if (!EnabledEngines.Contains(Path.GetFileName(dir)))
                    try { Directory.Delete(dir, true); } catch { /* locked by a running Revit: removed by the next install */ }
        }

        private Dictionary<string, FileMapping> fileMappings = null;
        private bool _quiet;
        private int _verbosity;
        private bool _hotReload;

        private void Log(int level, string message)
        {
            if (_quiet && _verbosity >= level)
                Console.WriteLine(message);
        }

        private enum InstallState
        {
            FreshInstall,
            UpdatedSuccessfully,
            UpdatedNeedsRestart
        }

        private class FileMapping
        {
            public string ResourceName { get; set; }
            public string TargetFileName { get; set; }
            public List<string> Years { get; set; }
        }

        public void Run(bool quietMode = false, int verbosity = 1, bool hotReload = false)
        {
            _quiet = quietMode;
            _verbosity = verbosity;
            _hotReload = hotReload;

            try
            {
                bool alreadyInstalled = IsInstalled();
                Log(2, $"Already installed: {alreadyInstalled}");

                Log(2, "Loading file mapping...");
                LoadFileMapping();

                Log(2, "Detecting Revit installations...");
                DetectRevitInstallations();

                if (installations.Count == 0)
                {
                    if (!quietMode)
                        MessageBox.Show("No Revit installations found.",
                            "Revit Ballet", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    else
                        Console.WriteLine("No Revit installations found.");
                    return;
                }

                if (_verbosity >= 2)
                {
                    foreach (var inst in installations)
                        Log(2, $"  Found: Revit {inst.Year} -> {inst.AddinsPath}");
                }

                if (!PrepareShortcutChoice(quietMode)) return;   // the shortcuts dialog (or --shortcuts-report); false = cancelled or report only
                PrepareRemotePickerChoice(quietMode);             // the optional remote command picker (opt-in dialog or --remote-picker)

                string targetDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "revit-ballet");
                Log(2, $"Target dir: {targetDir}");
                Directory.CreateDirectory(targetDir);

                Log(2, "Extracting files...");
                InstallToRevitVersions(targetDir);

                CopyInstallerForUninstall(targetDir);

                foreach (var installation in installations)
                {
                    Log(2, $"Deploying keyboard shortcuts for Revit {installation.Year}...");
                    if (chosenShortcutIds == null) DeployKeyboardShortcuts(installation, quietMode);
                    else ApplyChosenShortcuts(installation, quietMode);
                }

                Log(2, "Registering uninstaller...");
                RegisterUninstaller(targetDir);

                Log(2, $"Registering trusted addins...");
                RegisterTrustedAddins();

                ApplyRemotePicker(quietMode);

                if (!quietMode)
                    ShowSuccessDialog();
                else
                    OutputSuccessToConsole();

                if (FailedYears.Count > 0)
                {
                    string failText = "Not installed for:\n  " + string.Join("\n  ", FailedYears);
                    if (!quietMode)
                        MessageBox.Show(failText, "Revit Ballet", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    else
                    {
                        Console.Error.WriteLine(failText);
                        Environment.Exit(installationResults.Count > 0 ? 2 : 1);   // 2 = partial install, 1 = nothing installed
                    }
                }
            }
            catch (Exception ex)
            {
                if (!quietMode)
                {
                    MessageBox.Show($"Installation error: {ex.Message}\n\n{ex.StackTrace}",
                        "Revit Ballet Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    Console.Error.WriteLine($"Installation error: {ex.Message}");
                    Console.Error.WriteLine(ex.StackTrace);
                    Environment.Exit(1);
                }
            }
        }

        private void ShowSuccessDialog()
        {
            var form = new Form
            {
                Text = "Revit Ballet - Installation Complete",
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White
            };

            Image logo = null;

            try
            {
                var assembly = Assembly.GetExecutingAssembly();
                var logoResourceName = assembly.GetManifestResourceNames()
                    .FirstOrDefault(n => n.EndsWith(".ico"));

                if (logoResourceName != null)
                {
                    using (var stream = assembly.GetManifestResourceStream(logoResourceName))
                    {
                        if (stream != null)
                        {
                            using (var icon = new Icon(stream))
                            {
                                logo = icon.ToBitmap();
                            }
                        }
                    }
                }
            }
            catch { }

            int currentY = 30;

            if (logo != null)
            {
                var pictureBox = new PictureBox
                {
                    Image = logo,
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Location = new Point(175, currentY),
                    Size = new Size(200, 150)
                };
                form.Controls.Add(pictureBox);
                currentY += 160;
            }
            else
            {
                var titleLabel = new Label
                {
                    Text = "Revit Ballet",
                    Font = new Font("Segoe UI", 24, FontStyle.Bold),
                    ForeColor = Color.FromArgb(50, 50, 50),
                    Location = new Point(0, currentY),
                    Size = new Size(550, 40),
                    TextAlign = ContentAlignment.MiddleCenter
                };
                form.Controls.Add(titleLabel);
                currentY += 60;
            }

            // Group results by state and sort by year (numerically)
            var freshInstalls = installationResults.Where(r => r.State == InstallState.FreshInstall)
                .OrderBy(r => int.Parse(r.Year)).ToList();
            var updatedSuccessfully = installationResults.Where(r => r.State == InstallState.UpdatedSuccessfully)
                .OrderBy(r => int.Parse(r.Year)).ToList();
            var needsRestart = installationResults.Where(r => r.State == InstallState.UpdatedNeedsRestart)
                .OrderBy(r => int.Parse(r.Year)).ToList();

            string messageText = "";

            if (freshInstalls.Count > 0)
            {
                messageText += "Successfully installed to:\n";
                foreach (var result in freshInstalls)
                {
                    messageText += $"  • Revit {result.Year}\n";
                }
                messageText += "\n";
            }

            if (updatedSuccessfully.Count > 0)
            {
                messageText += "Successfully updated:\n";
                foreach (var result in updatedSuccessfully)
                {
                    messageText += $"  • Revit {result.Year}\n";
                }
                messageText += "\n";
            }

            if (needsRestart.Count > 0)
            {
                messageText += "Updated (restart Revit to use new version):\n";
                foreach (var result in needsRestart)
                {
                    messageText += $"  • Revit {result.Year}\n";
                }
                messageText += "\nRestart Revit to load updates or use commands immediately via InvokeAddinCommand.\n";
            }

            if (installationResults.Count == 0)
            {
                messageText = "Installation completed, but no Revit versions were updated.\nThis might indicate missing DLL resources.";
            }
            else
            {
                messageText += "\nFirst start of each Revit year: Revit shows \"Security - Unsigned Add-In\". Choose \"Always Load\", then exit Revit normally (the choice is saved on a clean exit).\n";
            }

            // AutoSize + MaximumSize lets the label wrap with the same text engine that draws it (MeasureString wrapped differently and cut lines off)
            var messageLabel = new Label
            {
                Text = messageText,
                Font = new Font("Segoe UI", 10),
                ForeColor = Color.FromArgb(60, 60, 60),
                Location = new Point(50, currentY),
                AutoSize = true,
                MaximumSize = new Size(450, 0),
                UseCompatibleTextRendering = false
            };
            form.Controls.Add(messageLabel);
            messageLabel.PerformLayout();
            int textHeight = messageLabel.PreferredHeight;
            messageLabel.Left = (550 - messageLabel.PreferredWidth) / 2;
            currentY += textHeight + 30;

            var btnOK = new Button
            {
                Text = "OK",
                Font = new Font("Segoe UI", 10),
                Size = new Size(100, 30),
                Location = new Point(225, currentY),
                FlatStyle = FlatStyle.System,
                DialogResult = DialogResult.OK
            };
            form.Controls.Add(btnOK);
            form.AcceptButton = btnOK;

            currentY += 50;
            form.ClientSize = new Size(550, currentY);

            form.ShowDialog();
        }

        private void OutputSuccessToConsole()
        {
            var freshInstalls = installationResults.Where(r => r.State == InstallState.FreshInstall)
                .OrderBy(r => int.Parse(r.Year)).ToList();
            var updatedSuccessfully = installationResults.Where(r => r.State == InstallState.UpdatedSuccessfully)
                .OrderBy(r => int.Parse(r.Year)).ToList();
            var needsRestart = installationResults.Where(r => r.State == InstallState.UpdatedNeedsRestart)
                .OrderBy(r => int.Parse(r.Year)).ToList();

            if (installationResults.Count == 0)
            {
                Console.WriteLine("Installation completed but no Revit versions were updated (missing DLL resources?).");
                return;
            }

            if (_verbosity == 0)
            {
                // Single-line summary
                var parts = new List<string>();
                if (freshInstalls.Count > 0) parts.Add($"installed: {string.Join(", ", freshInstalls.Select(r => r.Year))}");
                if (updatedSuccessfully.Count > 0) parts.Add($"updated: {string.Join(", ", updatedSuccessfully.Select(r => r.Year))}");
                if (needsRestart.Count > 0) parts.Add($"pending restart: {string.Join(", ", needsRestart.Select(r => r.Year))}");
                Console.WriteLine(string.Join("; ", parts));
                return;
            }

            // Level 1+: grouped list
            if (freshInstalls.Count > 0)
            {
                Console.WriteLine("Successfully installed to:");
                foreach (var result in freshInstalls)
                {
                    string suffix = _verbosity >= 2 ? $" -> {result.AddinsPath}" : "";
                    Console.WriteLine($"  - Revit {result.Year}{suffix}");
                }
            }

            if (updatedSuccessfully.Count > 0)
            {
                Console.WriteLine("Successfully updated:");
                foreach (var result in updatedSuccessfully)
                {
                    string suffix = _verbosity >= 2 ? $" -> {result.AddinsPath}" : "";
                    Console.WriteLine($"  - Revit {result.Year}{suffix}");
                }
            }

            if (needsRestart.Count > 0)
            {
                Console.WriteLine("Updated (restart Revit to use new version):");
                foreach (var result in needsRestart)
                {
                    string suffix = _verbosity >= 2 ? $" -> {result.AddinsPath}" : "";
                    Console.WriteLine($"  - Revit {result.Year}{suffix}");
                }
                Console.WriteLine("Restart Revit to load updates or use commands immediately via InvokeAddinCommand.");
            }

            if (installationResults.Count > 0)
                Console.WriteLine("Note: First start of each Revit year: Revit shows \"Security - Unsigned Add-In\". Choose \"Always Load\", then exit Revit normally (the choice is saved on a clean exit).");
        }

        private bool IsInstalled()
        {
            try
            {
                return Registry.CurrentUser.OpenSubKey(UNINSTALL_KEY) != null;
            }
            catch
            {
                return false;
            }
        }

        private void DetectRevitInstallations()
        {
            // Detection strategy:
            // - Check Windows Registry to find actually installed Revit versions
            // - Verify installations exist in Add/Remove Programs
            // - Install addins to AppData (current user) to avoid requiring admin privileges
            // - Revit loads addins from both ProgramData and AppData locations

            var detectedYears = new HashSet<string>();
            var installedYears = GetInstalledRevitYearsFromUninstall();

            // Check registry for installed Revit versions
            // Revit registers itself in HKEY_LOCAL_MACHINE under Autodesk\Revit
            try
            {
                using (var baseKey = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Autodesk"))
                {
                    if (baseKey != null)
                    {
                        foreach (string subKeyName in baseKey.GetSubKeyNames())
                        {
                            // Look for keys like "Revit", "Revit 2024", etc.
                            if (subKeyName.StartsWith("Revit", StringComparison.OrdinalIgnoreCase))
                            {
                                using (var revitKey = baseKey.OpenSubKey(subKeyName))
                                {
                                    if (revitKey != null)
                                    {
                                        // Check for version-specific subkeys
                                        foreach (string versionKey in revitKey.GetSubKeyNames())
                                        {
                                            // Extract year from version (e.g., "24.0" -> 2024, "19.0" -> 2019)
                                            string year = ExtractYearFromVersion(versionKey);
                                            if (year != null)
                                            {
                                                detectedYears.Add(year);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch { }

            // Also check HKEY_CURRENT_USER for per-user installations
            try
            {
                using (var baseKey = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Autodesk"))
                {
                    if (baseKey != null)
                    {
                        foreach (string subKeyName in baseKey.GetSubKeyNames())
                        {
                            if (subKeyName.StartsWith("Revit", StringComparison.OrdinalIgnoreCase))
                            {
                                using (var revitKey = baseKey.OpenSubKey(subKeyName))
                                {
                                    if (revitKey != null)
                                    {
                                        foreach (string versionKey in revitKey.GetSubKeyNames())
                                        {
                                            string year = ExtractYearFromVersion(versionKey);
                                            if (year != null)
                                            {
                                                detectedYears.Add(year);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch { }

            // Fallback: Check for Revit executable in common installation paths
            // Always perform filesystem check to catch installations on non-C drives
            string[] programFilesPaths = new[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
            };

            // Also check other common drives (D:, E:, etc.)
            var drivesToCheck = new List<string>();
            try
            {
                var allDrives = DriveInfo.GetDrives()
                    .Where(d => d.DriveType == DriveType.Fixed && d.IsReady)
                    .Select(d => d.Name.TrimEnd('\\'))
                    .ToList();

                foreach (var drive in allDrives)
                {
                    drivesToCheck.Add(Path.Combine(drive, "Program Files"));
                    drivesToCheck.Add(Path.Combine(drive, "Program Files (x86)"));
                }
            }
            catch
            {
                // If drive enumeration fails, fall back to standard paths
                drivesToCheck.AddRange(programFilesPaths);
            }

            foreach (string programFiles in drivesToCheck.Distinct())
            {
                string autodeskPath = Path.Combine(programFiles, "Autodesk");

                if (Directory.Exists(autodeskPath))
                {
                    string[] revitDirs = Directory.GetDirectories(autodeskPath, "Revit*", SearchOption.TopDirectoryOnly);

                    foreach (string revitDir in revitDirs)
                    {
                        string dirName = Path.GetFileName(revitDir);

                        // Extract year from directory name (e.g., "Revit 2024" -> "2024")
                        string[] parts = dirName.Split(' ');
                        if (parts.Length >= 2 && int.TryParse(parts[1], out int yearNum) && yearNum >= 2011 && yearNum <= 2030)
                        {
                            string year = parts[1];
                            // Verify Revit.exe exists
                            if (File.Exists(Path.Combine(revitDir, "Revit.exe")))
                            {
                                detectedYears.Add(year);
                            }
                        }
                    }
                }
            }

            // Create installation entries - ALWAYS use AppData for installation (no admin required)
            // Only create installation entries for years that are actually installed
            // Revit 2020 is the oldest supported version; ignore older installs
            var verifiedYears = detectedYears.Where(y => installedYears.Contains(y) && int.TryParse(y, out int yy) && yy >= 2020).ToHashSet();

            string userAppData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);

            foreach (string year in verifiedYears.OrderBy(y => y))
            {
                string userAddinsPath = Path.Combine(userAppData, "Autodesk", "Revit", "Addins", year);
                string revitDataPath = Path.Combine(userAppData, "Autodesk", "Revit", $"Autodesk Revit {year}");

                var installation = new RevitInstallation
                {
                    Year = year,
                    AddinsPath = userAddinsPath, // Always use user's AppData (no admin needed)
                    RevitDataPath = revitDataPath
                };

                installations.Add(installation);
            }
        }

        private HashSet<string> GetInstalledRevitYearsFromUninstall()
        {
            // Check Windows Uninstall registry to verify which Revit versions are actually installed
            var installedYears = new HashSet<string>();

            // Check both 32-bit and 64-bit uninstall keys
            var uninstallPaths = new[]
            {
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
                @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
            };

            foreach (var path in uninstallPaths)
            {
                try
                {
                    using (var baseKey = Registry.LocalMachine.OpenSubKey(path))
                    {
                        if (baseKey == null) continue;

                        foreach (string subKeyName in baseKey.GetSubKeyNames())
                        {
                            try
                            {
                                using (var subKey = baseKey.OpenSubKey(subKeyName))
                                {
                                    if (subKey == null) continue;

                                    string displayName = subKey.GetValue("DisplayName") as string;
                                    if (string.IsNullOrEmpty(displayName)) continue;

                                    // Look for "Autodesk Revit XXXX" or "Revit XXXX"
                                    if (displayName.Contains("Revit") && displayName.Contains("Autodesk"))
                                    {
                                        // Extract year from display name
                                        var words = displayName.Split(new[] { ' ', '-', '_' }, StringSplitOptions.RemoveEmptyEntries);
                                        foreach (var word in words)
                                        {
                                            if (int.TryParse(word, out int year) && year >= 2011 && year <= 2030)
                                            {
                                                installedYears.Add(year.ToString());
                                                break;
                                            }
                                        }
                                    }
                                }
                            }
                            catch
                            {
                                // Skip entries we can't read
                            }
                        }
                    }
                }
                catch
                {
                    // Skip if registry path is inaccessible
                }
            }

            // Also check HKEY_CURRENT_USER uninstall (for per-user installs)
            try
            {
                using (var baseKey = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"))
                {
                    if (baseKey != null)
                    {
                        foreach (string subKeyName in baseKey.GetSubKeyNames())
                        {
                            try
                            {
                                using (var subKey = baseKey.OpenSubKey(subKeyName))
                                {
                                    if (subKey == null) continue;

                                    string displayName = subKey.GetValue("DisplayName") as string;
                                    if (string.IsNullOrEmpty(displayName)) continue;

                                    if (displayName.Contains("Revit") && displayName.Contains("Autodesk"))
                                    {
                                        var words = displayName.Split(new[] { ' ', '-', '_' }, StringSplitOptions.RemoveEmptyEntries);
                                        foreach (var word in words)
                                        {
                                            if (int.TryParse(word, out int year) && year >= 2011 && year <= 2030)
                                            {
                                                installedYears.Add(year.ToString());
                                                break;
                                            }
                                        }
                                    }
                                }
                            }
                            catch
                            {
                                // Skip entries we can't read
                            }
                        }
                    }
                }
            }
            catch
            {
                // Skip if registry path is inaccessible
            }

            return installedYears;
        }

        private string ExtractYearFromVersion(string versionString)
        {
            // Convert version strings to 4-digit years
            // Handles multiple formats:
            // - "24.0", "24.1", "19.0" -> "2024", "2024", "2019"
            // - "2024", "2025" -> "2024", "2025"

            if (string.IsNullOrEmpty(versionString))
                return null;

            // First check if it's already a 4-digit year (2011-2030)
            if (int.TryParse(versionString, out int fullYear) && fullYear >= 2011 && fullYear <= 2030)
            {
                return fullYear.ToString();
            }

            // Otherwise try to extract from version format like "24.0"
            string[] parts = versionString.Split('.');
            if (parts.Length > 0 && int.TryParse(parts[0], out int versionNum))
            {
                // Revit versions are typically 17-30 (for 2017-2030)
                if (versionNum >= 11 && versionNum <= 30)
                {
                    int year = 2000 + versionNum;
                    return year.ToString();
                }
            }

            return null;
        }

        private static bool IsRevitRunning()
        {
            return System.Diagnostics.Process.GetProcessesByName("Revit").Length > 0;
        }

        private void CleanupUpdateFolders(string addinsPath)
        {
            try
            {
                foreach (string dir in Directory.GetDirectories(addinsPath, "revit-ballet.update*"))
                    TryDeleteFolderIfUnused(dir);
                foreach (string dir in Directory.GetDirectories(addinsPath, "revit-ballet.staging.*"))
                    TryDeleteFolderIfUnused(dir);
            }
            catch { }
        }

        /// <summary>
        /// Deletes a folder only when nothing in it is in use. A directory cannot be renamed while any file below it is open
        /// (a loaded revit-ballet.dll is enough), so the rename is the probe: if it works the folder is free and is then
        /// deleted from its new name, if it fails the folder is left completely untouched. Never a partial delete of a live folder.
        /// </summary>
        internal static bool TryDeleteFolderIfUnused(string folder)
        {
            try
            {
                if (!Directory.Exists(folder)) return true;
                string trash = folder.TrimEnd('\\', '/') + ".trash." + Guid.NewGuid().ToString("N").Substring(0, 8);
                Directory.Move(folder, trash);
                try { Directory.Delete(trash, true); } catch { /* unused junk, retried by the next install */ }
                return true;
            }
            catch { return false; }
        }

        /// <summary>Null when the folder holds revit-ballet.dll and every engine under engines/ has its manifest and assembly.</summary>
        internal static string VerifyStagedInstall(string folder)
        {
            if (!File.Exists(Path.Combine(folder, "revit-ballet.dll"))) return "revit-ballet.dll missing";
            string engines = Path.Combine(folder, "engines");
            if (!Directory.Exists(engines)) return null; // installed with --engines none
            foreach (string dir in Directory.GetDirectories(engines))
            {
                string name = Path.GetFileName(dir);
                string manifest = Path.Combine(dir, "engine.json");
                if (!File.Exists(manifest)) return $"engine {name}: engine.json missing";
                var m = System.Text.RegularExpressions.Regex.Match(File.ReadAllText(manifest), "\"assembly\"\\s*:\\s*\"([^\"]+)\"");
                if (!m.Success) return $"engine {name}: engine.json has no assembly";
                if (!File.Exists(Path.Combine(dir, m.Groups[1].Value))) return $"engine {name}: {m.Groups[1].Value} missing";
            }
            return null;
        }

        /// <summary>Writes the .addin next to its final name and swaps it in, so Revit never reads a half-written manifest.</summary>
        private static void SaveManifestAtomic(XDocument doc, string path)
        {
            string tmp = path + ".tmp";
            doc.Save(tmp);
            if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
        }

        private void InstallToRevitVersions(string sourceDir)
        {
            var assembly = Assembly.GetExecutingAssembly();
            var addinResource = assembly.GetManifestResourceNames().FirstOrDefault(r => r.EndsWith("revit-ballet.addin"));

            if (addinResource == null)
            {
                throw new Exception("Required resource revit-ballet.addin not found in installer.");
            }

            bool revitRunning = IsRevitRunning();
            Log(2, $"Revit running: {revitRunning}");

            foreach (var installation in installations)
            {
              try
              {
                // Find version-specific DLL resource (e.g., installer._2024.revit-ballet.dll)
                string dllResourcePattern = $"_{installation.Year}.revit-ballet.dll";
                var dllResource = assembly.GetManifestResourceNames()
                    .FirstOrDefault(r => r.Contains(dllResourcePattern));

                if (dllResource == null)
                {
                    // Try without year prefix (fallback)
                    dllResource = assembly.GetManifestResourceNames()
                        .FirstOrDefault(r => r.EndsWith("revit-ballet.dll") && !r.Contains("._20"));
                }

                if (dllResource == null)
                {
                    Log(2, $"  [Revit {installation.Year}] No DLL resource found, skipping.");
                    continue;
                }

                string mainFolder = Path.Combine(installation.AddinsPath, "revit-ballet");
                string addinPath = Path.Combine(installation.AddinsPath, "revit-ballet.addin");

                Directory.CreateDirectory(mainFolder);

                bool wasInstalled = File.Exists(Path.Combine(mainFolder, "revit-ballet.dll"));
                Log(2, $"  [Revit {installation.Year}] {(wasInstalled ? "Updating" : "Fresh install")} -> {mainFolder}");

                // Only try main folder when Revit is NOT running. When Revit is running,
                // even if the main-folder DLL isn't locked (e.g. Revit loaded from an update
                // folder), we must not flip the manifest back to main folder — that would
                // silently swap in whatever DLL happens to be there.
                bool useMainFolder = false;
                if (!revitRunning)
                {
                    try
                    {
                        string mainDllPath = Path.Combine(mainFolder, "revit-ballet.dll");
                        ExtractResourceSafe(dllResource, mainDllPath);
                        Log(2, $"    revit-ballet.dll");

                        ExtractDependenciesSafe(installation.Year, mainFolder);
                        useMainFolder = true;
                    }
                    catch (IOException)
                    {
                        // Unexpectedly locked even with no Revit process — fall through to update folder
                        Log(2, $"  [Revit {installation.Year}] Unexpected file lock, falling back to update folder");
                    }
                }

                if (useMainFolder)
                {
                    string addinContent = GetResourceText(addinResource);
                    var doc = XDocument.Parse(addinContent);

                    foreach (var assemblyElement in doc.Descendants("Assembly"))
                    {
                        string currentValue = assemblyElement.Value;
                        if (!currentValue.Contains("\\") && !currentValue.Contains("/"))
                        {
                            assemblyElement.Value = Path.Combine(mainFolder, currentValue);
                        }
                    }

                    doc.Save(addinPath);
                    Log(2, $"    revit-ballet.addin -> {addinPath}");

                    // Clean up stale update folders — Revit is not running so none are in use
                    CleanupUpdateFolders(installation.AddinsPath);

                    installationResults.Add(new InstallationResult
                    {
                        Year = installation.Year,
                        State = wasInstalled ? InstallState.UpdatedSuccessfully : InstallState.FreshInstall,
                        AddinsPath = mainFolder
                    });
                }
                else
                {
                    // Revit is running (or lock prevented main-folder write): stage a COMPLETE copy in a brand-new,
                    // uniquely named folder and only then point the manifest at it. A folder a running Revit has loaded
                    // is never deleted, emptied or written to: partially deleting it (Windows keeps the locked files) used
                    // to leave the live agent without its engine.json files, i.e. "engine not installed".
                    string stamp = DateTime.Now.ToString("yyyyMMddHHmmssfff");
                    string stagingFolder = Path.Combine(installation.AddinsPath, $"revit-ballet.staging.{stamp}");
                    string actualUpdateFolder = Path.Combine(installation.AddinsPath, $"revit-ballet.update.{stamp}");
                    Log(2, $"  [Revit {installation.Year}] Revit running, staging {actualUpdateFolder}");

                    try
                    {
                        Directory.CreateDirectory(stagingFolder);
                        ExtractResource(dllResource, Path.Combine(stagingFolder, "revit-ballet.dll"));
                        ExtractDependencies(installation.Year, stagingFolder);

                        string problem = VerifyStagedInstall(stagingFolder);
                        if (problem != null) throw new IOException("staged install incomplete: " + problem);

                        // one rename publishes the finished folder: Revit never sees a half-written update folder
                        Directory.Move(stagingFolder, actualUpdateFolder);
                    }
                    catch
                    {
                        TryDeleteFolderIfUnused(stagingFolder);
                        throw; // the manifest still points at the previous, working install
                    }

                    string addinContent = GetResourceText(addinResource);
                    var doc = XDocument.Parse(addinContent);

                    foreach (var assemblyElement in doc.Descendants("Assembly"))
                    {
                        string currentValue = assemblyElement.Value;
                        if (!currentValue.Contains("\\") && !currentValue.Contains("/"))
                        {
                            assemblyElement.Value = Path.Combine(actualUpdateFolder, currentValue);
                        }
                    }

                    SaveManifestAtomic(doc, addinPath);

                    // older staged folders: removed only if nothing inside them is in use (the running session's stays)
                    foreach (string old in Directory.GetDirectories(installation.AddinsPath, "revit-ballet.update*"))
                        if (!string.Equals(old, actualUpdateFolder, StringComparison.OrdinalIgnoreCase)) TryDeleteFolderIfUnused(old);
                    foreach (string old in Directory.GetDirectories(installation.AddinsPath, "revit-ballet.staging.*"))
                        TryDeleteFolderIfUnused(old);

                    installationResults.Add(new InstallationResult
                    {
                        Year = installation.Year,
                        State = InstallState.UpdatedNeedsRestart,
                        AddinsPath = actualUpdateFolder
                    });
                }

                if (_hotReload)
                {
                    try
                    {
                        string hotReloadDir = Path.Combine(
                            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                            "revit-ballet", "hot-reload", installation.Year.ToString());
                        Directory.CreateDirectory(hotReloadDir);
                        ExtractResource(dllResource, Path.Combine(hotReloadDir, "revit-ballet.dll"));
                        ExtractDependencies(installation.Year, hotReloadDir, includeEngines: false);
                        Log(2, $"  [Revit {installation.Year}] Hot-reload dir updated -> {hotReloadDir}");
                    }
                    catch (Exception ex)
                    {
                        Log(2, $"  [Revit {installation.Year}] Hot-reload dir update failed: {ex.Message}");
                    }
                }
              }
              catch (Exception yearEx)
              {
                // one unwritable year folder (policy, redirected profile) must not stop the other years
                FailedYears.Add($"Revit {installation.Year}: {yearEx.Message}");
              }
            }
        }

        private readonly List<string> FailedYears = new List<string>();

        private void ExtractResourceSafe(string resourceName, string targetPath)
        {
            // This method throws IOException if file is locked
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (stream != null)
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(targetPath));
                    // Try to open target file exclusively to check if it's locked
                    using (FileStream fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        stream.CopyTo(fs);
                    }
                }
                else
                {
                    throw new Exception($"Resource {resourceName} not found");
                }
            }
        }

        private void ExtractDependenciesSafe(string year, string targetFolder, bool includeEngines = true)
        {
            RemoveDisabledEngines(targetFolder);
            // This method throws IOException if any file is locked
            var assembly = Assembly.GetExecutingAssembly();

            if (fileMappings != null && fileMappings.Count > 0)
            {
                // Use file mapping to extract deduplicated dependencies
                foreach (var mapping in fileMappings.Values)
                {
                    // Skip if this file doesn't apply to this year
                    if (!mapping.Years.Contains(year))
                        continue;

                    // Skip the main DLL (handled separately)
                    if (mapping.TargetFileName == "revit-ballet.dll")
                        continue;

                    // Engines the user did not ask for (--engines)
                    if (!EngineAllowed(mapping.TargetFileName) || (!includeEngines && mapping.TargetFileName.StartsWith("engines/", StringComparison.OrdinalIgnoreCase)))
                        continue;

                    // Find the resource with this name
                    var resourceName = assembly.GetManifestResourceNames()
                        .FirstOrDefault(r => r.EndsWith(mapping.ResourceName));

                    if (resourceName == null)
                        continue;

                    string targetPath = Path.Combine(targetFolder, mapping.TargetFileName);

                    // This will throw if file is locked
                    ExtractResourceSafe(resourceName, targetPath);
                }
            }
            else
            {
                // Fallback to old method if no mapping file
                string yearPattern = $"_{year}.";
                var dependencyResources = assembly.GetManifestResourceNames()
                    .Where(r => r.Contains(yearPattern) && r.EndsWith(".dll") && !r.EndsWith("revit-ballet.dll"))
                    .ToList();

                foreach (var depResource in dependencyResources)
                {
                    int yearDotIndex = depResource.IndexOf(yearPattern);
                    if (yearDotIndex < 0) continue;

                    string fileName = depResource.Substring(yearDotIndex + yearPattern.Length);
                    string targetPath = Path.Combine(targetFolder, fileName);

                    ExtractResourceSafe(depResource, targetPath);
                }
            }
        }

        private void ExtractDependencies(string year, string targetFolder, bool includeEngines = true)
        {
            if (includeEngines) RemoveDisabledEngines(targetFolder);
            var assembly = Assembly.GetExecutingAssembly();

            if (fileMappings != null && fileMappings.Count > 0)
            {
                // Use file mapping to extract deduplicated dependencies
                foreach (var mapping in fileMappings.Values)
                {
                    // Skip if this file doesn't apply to this year
                    if (!mapping.Years.Contains(year))
                        continue;

                    // Skip the main DLL (handled separately)
                    if (mapping.TargetFileName == "revit-ballet.dll")
                        continue;

                    // Engines the user did not ask for (--engines)
                    if (!EngineAllowed(mapping.TargetFileName) || (!includeEngines && mapping.TargetFileName.StartsWith("engines/", StringComparison.OrdinalIgnoreCase)))
                        continue;

                    // Find the resource with this name
                    var resourceName = assembly.GetManifestResourceNames()
                        .FirstOrDefault(r => r.EndsWith(mapping.ResourceName));

                    if (resourceName == null)
                        continue;

                    string targetPath = Path.Combine(targetFolder, mapping.TargetFileName);

                    try
                    {
                        ExtractResource(resourceName, targetPath);
                    }
                    catch
                    {
                        // Non-critical - continue
                    }
                }
            }
            else
            {
                // Fallback to old method if no mapping file
                string yearPattern = $"_{year}.";
                var dependencyResources = assembly.GetManifestResourceNames()
                    .Where(r => r.Contains(yearPattern) && r.EndsWith(".dll") && !r.EndsWith("revit-ballet.dll"))
                    .ToList();

                foreach (var depResource in dependencyResources)
                {
                    int lastDot = depResource.LastIndexOf('.');
                    if (lastDot <= 0) continue;

                    int yearDotIndex = depResource.IndexOf(yearPattern);
                    if (yearDotIndex < 0) continue;

                    string fileName = depResource.Substring(yearDotIndex + yearPattern.Length);
                    string targetPath = Path.Combine(targetFolder, fileName);

                    try
                    {
                        ExtractResource(depResource, targetPath);
                    }
                    catch
                    {
                        // Non-critical - continue
                    }
                }
            }
        }


        private string GetResourceText(string resourceName)
        {
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (stream != null)
                {
                    using (StreamReader reader = new StreamReader(stream))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            return null;
        }

        private void LoadFileMapping()
        {
            fileMappings = new Dictionary<string, FileMapping>();

            var assembly = Assembly.GetExecutingAssembly();
            var mappingResource = assembly.GetManifestResourceNames()
                .FirstOrDefault(r => r.EndsWith("file-mapping.txt"));

            if (mappingResource == null)
            {
                // No mapping file found - this is fine, might be an old-style installer
                return;
            }

            string mappingContent = GetResourceText(mappingResource);
            if (string.IsNullOrEmpty(mappingContent))
                return;

            // Parse the mapping file
            var lines = mappingContent.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);

            foreach (var line in lines)
            {
                // Skip comments and empty lines
                if (line.Trim().StartsWith("#") || string.IsNullOrWhiteSpace(line))
                    continue;

                // Format: ResourceName|TargetFileName|Years (comma-separated)
                var parts = line.Split('|');
                if (parts.Length != 3)
                    continue;

                string resourceName = parts[0].Trim();
                string targetFileName = parts[1].Trim();
                string yearsStr = parts[2].Trim();

                var years = yearsStr.Split(',').Select(y => y.Trim()).ToList();

                // Index by resource name for easy lookup
                fileMappings[resourceName] = new FileMapping
                {
                    ResourceName = resourceName,
                    TargetFileName = targetFileName,
                    Years = years
                };
            }
        }

        private void DeployKeyboardShortcuts(RevitInstallation installation, bool quietMode = false)
        {
            try
            {
                string kbPath = Path.Combine(installation.RevitDataPath, "KeyboardShortcuts.xml");
                bool fileExists = File.Exists(kbPath);

                // Get embedded keyboard shortcuts resource for this year
                var assembly = Assembly.GetExecutingAssembly();
                string kbResourceName = $"KeyboardShortcuts-{installation.Year}.xml";
                var kbResource = assembly.GetManifestResourceNames()
                    .FirstOrDefault(r => r.EndsWith(kbResourceName));

                if (kbResource == null)
                {
                    // No keyboard shortcuts resource for this version
                    return;
                }

                string resourceContent = GetResourceText(kbResource);
                var resourceDoc = XDocument.Parse(resourceContent);

                // Get all addin-specific shortcuts (matching UUIDs from .addin file)
                var addinDoc = XDocument.Parse(GetResourceText(
                    assembly.GetManifestResourceNames().FirstOrDefault(r => r.EndsWith("revit-ballet.addin"))));
                var addinUuids = addinDoc.Descendants("AddInId")
                    .Select(e => e.Value.Trim().ToLower())
                    .ToHashSet();

                if (!fileExists)
                {
                    // KeyboardShortcuts.xml doesn't exist - deploy the full merged version
                    // (contains both Revit defaults and revit-ballet customizations)
                    Directory.CreateDirectory(installation.RevitDataPath);
                    resourceDoc.Save(kbPath);
                }
                else
                {
                    // KeyboardShortcuts.xml exists - only add/update addin-specific shortcuts
                    var doc = XDocument.Load(kbPath);
                    var shortcutsRoot = doc.Element("Shortcuts");

                    if (shortcutsRoot == null)
                        return;

                    // Deduplicate by CommandId — keep last occurrence of each
                    var allItems = shortcutsRoot.Descendants("ShortcutItem").ToList();
                    var seen = new HashSet<string>();
                    bool modified = false;
                    foreach (var item in allItems.AsEnumerable().Reverse())
                    {
                        string cid = item.Attribute("CommandId")?.Value?.ToLower() ?? "";
                        if (!seen.Add(cid))
                        {
                            item.Remove();
                            modified = true;
                        }
                    }

                    // Get addin shortcuts from resource
                    var addinShortcuts = resourceDoc.Descendants("ShortcutItem")
                        .Where(e => {
                            string cmdId = e.Attribute("CommandId")?.Value?.ToLower();
                            return cmdId != null && addinUuids.Contains(cmdId);
                        })
                        .ToList();

                    // Add or update each addin shortcut
                    foreach (var shortcut in addinShortcuts)
                    {
                        string commandId = shortcut.Attribute("CommandId")?.Value?.ToLower();

                        if (string.IsNullOrEmpty(commandId))
                            continue;

                        // Find existing shortcut with matching CommandId
                        var existingShortcut = shortcutsRoot.Descendants("ShortcutItem")
                            .FirstOrDefault(e => e.Attribute("CommandId")?.Value?.ToLower() == commandId);

                        if (existingShortcut != null)
                        {
                            // Update existing shortcut
                            bool needsUpdate = false;

                            foreach (var attr in shortcut.Attributes())
                            {
                                var existingValue = existingShortcut.Attribute(attr.Name)?.Value;
                                if (existingValue != attr.Value)
                                {
                                    existingShortcut.SetAttributeValue(attr.Name, attr.Value);
                                    needsUpdate = true;
                                }
                            }

                            if (needsUpdate)
                            {
                                modified = true;
                            }
                        }
                        else
                        {
                            // Create new shortcut element
                            var newShortcut = new XElement("ShortcutItem");
                            foreach (var attr in shortcut.Attributes())
                            {
                                newShortcut.SetAttributeValue(attr.Name, attr.Value);
                            }
                            shortcutsRoot.Add(newShortcut);
                            modified = true;
                        }
                    }

                    if (modified)
                    {
                        doc.Save(kbPath);
                    }
                }
            }
            catch (Exception ex)
            {
                if (!quietMode)
                    MessageBox.Show($"Failed to deploy keyboard shortcuts for Revit {installation.Year}: {ex.Message}",
                        "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else
                    Console.Error.WriteLine($"Warning: failed to deploy keyboard shortcuts for Revit {installation.Year}: {ex.Message}");
            }
        }

        private void CopyInstallerForUninstall(string targetDir)
        {
            try
            {
                string source = Assembly.GetExecutingAssembly().Location;
                string dest = Path.Combine(targetDir, "uninstaller.exe");
                File.Copy(source, dest, true);
            }
            catch { }
        }

        private void RegisterUninstaller(string targetDir)
        {
            try
            {
                string uninstallerPath = Path.Combine(targetDir, "uninstaller.exe");

                using (var key = Registry.CurrentUser.CreateSubKey(UNINSTALL_KEY))
                {
                    key.SetValue("DisplayName", PRODUCT_NAME);
                    key.SetValue("DisplayVersion", "1.0.0");
                    key.SetValue("Publisher", "Revit Ballet");
                    key.SetValue("InstallLocation", targetDir);
                    key.SetValue("UninstallString", $"\"{uninstallerPath}\"");
                    key.SetValue("QuietUninstallString", $"\"{uninstallerPath}\" /quiet");
                    key.SetValue("NoModify", 1);
                    key.SetValue("NoRepair", 1);
                    key.SetValue("EstimatedSize", 1000);
                    key.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                    key.SetValue("DisplayIcon", uninstallerPath);
                }
            }
            catch { }
        }

        private void RegisterTrustedAddins()
        {
            try
            {
                // Read .addin file to extract all AddInId GUIDs
                var assembly = Assembly.GetExecutingAssembly();
                var addinResource = assembly.GetManifestResourceNames().FirstOrDefault(r => r.EndsWith("revit-ballet.addin"));

                if (addinResource == null)
                    return;

                string addinContent = GetResourceText(addinResource);
                var doc = XDocument.Parse(addinContent);

                // Extract all AddInId values
                var guids = doc.Descendants("AddInId")
                    .Select(e => e.Value.Trim())
                    .Where(g => !string.IsNullOrEmpty(g))
                    .ToList();

                if (guids.Count == 0)
                    return;

                // Register for each installed Revit version
                foreach (var installation in installations)
                {
                    string regPath = $@"SOFTWARE\Autodesk\Revit\Autodesk Revit {installation.Year}\CodeSigning";

                    try
                    {
                        using (var key = Registry.CurrentUser.CreateSubKey(regPath))
                        {
                            foreach (var guid in guids)
                            {
                                // Set DWORD value 1 to indicate "Always Load"
                                key.SetValue(guid, 1, RegistryValueKind.DWord);
                            }
                        }
                    }
                    catch
                    {
                        // Non-critical - continue with other versions
                    }
                }
            }
            catch
            {
                // Non-critical - installer can continue without this
            }
        }


        private void ExtractResource(string resourceName, string targetPath)
        {
            try
            {
                using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
                {
                    if (stream != null)
                    {
                        Directory.CreateDirectory(Path.GetDirectoryName(targetPath));
                        using (FileStream fs = new FileStream(targetPath, FileMode.Create))
                            stream.CopyTo(fs);
                    }
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Failed to extract resource {resourceName}: {ex.Message}");
            }
        }

        private class RevitInstallation
        {
            public string Year { get; set; }
            public string AddinsPath { get; set; }
            public string RevitDataPath { get; set; }
        }

        private class InstallationResult
        {
            public string Year { get; set; }
            public InstallState State { get; set; }
            public string AddinsPath { get; set; }
        }
    }

    public class BalletUninstaller
    {
        public void Run(bool quietMode = false, int verbosity = 1)
        {
            try
            {
                if (!quietMode)
                {
                    if (MessageBox.Show("Uninstall Revit Ballet?", "Revit Ballet",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        return;
                }

                RemoveFromRevit();
                RestoreKeyboardShortcuts();
                RemotePickerComponent.Remove(m => { if (quietMode) Console.WriteLine(m); });

                string targetDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "revit-ballet");
                if (Directory.Exists(targetDir))
                {
                    try
                    {
                        Directory.Delete(targetDir, true);
                    }
                    catch { }
                }

                RemoveFromRegistry();

                if (!quietMode)
                {
                    MessageBox.Show("Revit Ballet uninstalled successfully.", "Uninstaller",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    Console.WriteLine("Revit Ballet uninstalled successfully.");
                }
            }
            catch (Exception ex)
            {
                if (!quietMode)
                {
                    MessageBox.Show($"Uninstallation failed: {ex.Message}", "Uninstaller",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    Console.Error.WriteLine($"Uninstallation failed: {ex.Message}");
                    Console.Error.WriteLine(ex.StackTrace);
                    Environment.Exit(1);
                }
            }
        }

        private void RemoveFromRevit()
        {
            // Remove addins from user's AppData only (installer only writes to AppData)
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            string revitPath = Path.Combine(appData, "Autodesk", "Revit", "Addins");

            if (!Directory.Exists(revitPath))
                return;

            // Look for year folders (2011-2030)
            string[] yearDirs = Directory.GetDirectories(revitPath);

            foreach (string yearDir in yearDirs)
            {
                string addinFile = Path.Combine(yearDir, "revit-ballet.addin");
                if (File.Exists(addinFile))
                {
                    try { File.Delete(addinFile); } catch { }
                }

                string balletFolder = Path.Combine(yearDir, "revit-ballet");
                if (Directory.Exists(balletFolder))
                {
                    try { Directory.Delete(balletFolder, true); } catch { }
                }

                // staged updates left by an install that ran while Revit was open
                try
                {
                    foreach (string upd in Directory.GetDirectories(yearDir, "revit-ballet.update*")) BalletInstaller.TryDeleteFolderIfUnused(upd);
                    foreach (string upd in Directory.GetDirectories(yearDir, "revit-ballet.staging.*")) BalletInstaller.TryDeleteFolderIfUnused(upd);
                }
                catch { }
            }
        }

        private void RestoreKeyboardShortcuts()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            string autodeskPath = Path.Combine(appData, "Autodesk", "Revit");

            if (!Directory.Exists(autodeskPath))
                return;

            // Find all KeyboardShortcuts.xml files
            string[] kbFiles = Directory.GetFiles(autodeskPath, "KeyboardShortcuts.xml", SearchOption.AllDirectories);

            // Get addin UUIDs to remove
            var assembly = Assembly.GetExecutingAssembly();
            var addinResource = assembly.GetManifestResourceNames().FirstOrDefault(r => r.EndsWith("revit-ballet.addin"));

            HashSet<string> addinUuids = new HashSet<string>();
            if (addinResource != null)
            {
                try
                {
                    string addinContent = GetResourceText(addinResource);
                    var addinDoc = XDocument.Parse(addinContent);
                    addinUuids = addinDoc.Descendants("AddInId")
                        .Select(e => e.Value.Trim().ToLower())
                        .ToHashSet();
                }
                catch { }
            }

            foreach (string kbPath in kbFiles)
            {
                try
                {
                    if (!File.Exists(kbPath))
                        continue;

                    var doc = XDocument.Load(kbPath);
                    var shortcutsRoot = doc.Element("Shortcuts");

                    if (shortcutsRoot == null)
                        continue;

                    // Remove only revit-ballet shortcuts (matching our addin UUIDs)
                    var addinShortcuts = shortcutsRoot.Descendants("ShortcutItem")
                        .Where(e => {
                            string cmdId = e.Attribute("CommandId")?.Value?.ToLower();
                            return cmdId != null && addinUuids.Contains(cmdId);
                        })
                        .ToList();

                    bool modified = false;
                    foreach (var shortcut in addinShortcuts)
                    {
                        shortcut.Remove();
                        modified = true;
                    }

                    if (modified)
                    {
                        doc.Save(kbPath);
                    }
                }
                catch { }
            }
        }

        private string GetResourceText(string resourceName)
        {
            using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (stream != null)
                {
                    using (StreamReader reader = new StreamReader(stream))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            return null;
        }

        private void RemoveFromRegistry()
        {
            try
            {
                Registry.CurrentUser.DeleteSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\RevitBallet", false);
            }
            catch { }
        }
    }
}
