using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Shell;
using System.Windows.Threading;
using RevitBallet.Core.Grid;

namespace RevitBallet.Commands.GridUi
{
    /// <summary>
    /// The window around a <see cref="GridControl"/>: caption strip with the counts, rounded search box with history, footer hints.
    /// Borderless (WindowChrome keeps move, resize and snap). Works as a modal dialog or modeless, owned by Revit's main window.
    /// </summary>
    internal sealed class GridWindow : Window
    {
        readonly GridSession session;
        readonly GridTheme theme;
        readonly GridControl grid;
        readonly TextBox search;
        readonly TextBlock status, placeholder, close, historyButton;
        readonly Border searchBorder;
        bool framePending; Brush focusBrush;
        Border statusBar, frame;  TextBlock updateBadge; DispatcherTimer liveTimer; bool stale;
        Popup acPopup; ListBox acList; int acStart; bool acSetting;
        readonly System.Windows.Controls.Grid body;       // holds the grid, and a second one when a side pane is added
        GridSession side; GridControl sideGrid; bool sideActive; string sideTitle = "";
        readonly DispatcherTimer debounce;
        readonly string commandName;
        readonly bool debounceSearch;
        string lastRecorded = "";
        Popup historyPopup;

        // hooks the host (CustomGUIs) sets
        public Func<List<Dictionary<string, object>>, bool> DeleteHandler;
        public Action AdvancedEditHandler;
        public Action<string> ExportHandler;          // csv text
        public Func<int> PendingEditsCount = () => 0;
        public Action EditUnavailableHandler;
        public Action<string> InfoHandler;
        /// <summary>Raised when the user accepted (Enter, double click, Space-next). In modeless use this runs the command's action.</summary>
        public event Action Accepted;
        /// <summary>F5 / click on the badge / the live timer: the host reloads the rows from the model. Null = this grid cannot reload.</summary>
        public event Action RefreshRequested;
        /// <summary>True when the list should follow the model by itself (setting), else only the badge appears.</summary>
        public Func<bool> LiveUpdate;
        public bool Refreshable { get { return RefreshRequested != null; } }

        /// <summary>The model changed under the list (UI thread).</summary>
        public void MarkStale()
        {
            if (!Refreshable) return;
            if (LiveUpdate != null && LiveUpdate())
            {
                if (liveTimer == null) { liveTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(700) }; liveTimer.Tick += (s, e) => { liveTimer.Stop(); RequestRefresh(); }; }
                liveTimer.Stop(); liveTimer.Start();
                return;
            }
            stale = true; updateBadge.Visibility = Visibility.Visible;
        }

        /// <summary>Window border: a 1 px hairline inside the window; while the window has focus (or edits are pending) an extra accent ring of 1 px (3 px: 2) is drawn OUTSIDE it by a separate transparent click-through window that follows the grid. The grid itself never resizes, so nothing flickers or shifts.</summary>
        void UpdateFrame()
        {
            // Runs from window events and a timer on Revit's UI thread: nothing may escape, an unhandled exception there is a fatal Revit error.
            try
            {
            if (frame == null || closingDown) return;      // after Closing the ring must never be shown again (that threw and took Revit down)
            bool focused = IsForeground() || IsActive;
            int total = framePending ? 3 : focused ? 2 : 1;
            if (WindowState != WindowState.Normal || !IsLoaded) total = 1;
            var brush = framePending ? theme.Primary : focused ? FocusBrush() : theme.Outline;
            frame.BorderThickness = new Thickness(1);
            frame.BorderBrush = brush;
            int ringT = total - 1;
            frame.CornerRadius = new CornerRadius(CornerR() > 0 ? CornerR() - 0.5 : 0);
            if (ringT <= 0) { if (ring != null && ring.IsVisible) ring.Hide(); return; }
            EnsureRing();
            ringBorder.BorderBrush = brush;
            ringBorder.BorderThickness = new Thickness(ringT);
            double rIn = CornerR();                                    // 0 where Windows draws square corners (Windows 10, maximised), 8 DIP on Windows 11
            frame.CornerRadius = new CornerRadius(rIn > 0 ? rIn - 0.5 : 0);        // the hairline follows the window's own rounding
            ringBorder.CornerRadius = new CornerRadius(rIn > 0 ? rIn + ringT : 0); // the outer ring hugs it: inner radius + ring thickness
            ringThickness = ringT;
            if (!ring.IsVisible)
            {
                ring.WindowStartupLocation = WindowStartupLocation.Manual;       // already in place when it first appears
                ring.Left = Left - ringT; ring.Top = Top - ringT; ring.Width = ActualWidth + 2 * ringT; ring.Height = ActualHeight + 2 * ringT;
                ring.Show();
            }
            PlaceRing();
                    }
            catch (Exception ex) { Log.Info("DataGrid", "UpdateFrame failed: " + ex.GetType().Name + ": " + ex.Message); }
        }

        Window ring; Border ringBorder; int ringThickness; bool closingDown;

        void EnsureRing()
        {
            if (ring != null) return;
            ringBorder = new Border { Background = System.Windows.Media.Brushes.Transparent, IsHitTestVisible = false };
            ring = new Window
            {
                WindowStyle = WindowStyle.None, ResizeMode = ResizeMode.NoResize, AllowsTransparency = true,
                Background = System.Windows.Media.Brushes.Transparent, ShowInTaskbar = false, ShowActivated = false,
                Owner = this, Content = ringBorder, Focusable = false, IsHitTestVisible = false,
            };
            ring.SourceInitialized += (s, e) =>
            {
                var h = new WindowInteropHelper(ring).Handle;
                const int GWL_EXSTYLE = -20; const int WS_EX_TRANSPARENT = 0x20, WS_EX_TOOLWINDOW = 0x80, WS_EX_NOACTIVATE = 0x08000000;
                SetWindowLong(h, GWL_EXSTYLE, GetWindowLong(h, GWL_EXSTYLE) | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE);
            };
            LocationChanged += (s, e) => PlaceRing();
            SizeChanged += (s, e) => PlaceRing();
            StateChanged += (s, e) => UpdateFrame();
        }

        void CloseRing()
        {
            var r = ring; ring = null;
            if (r == null) return;
            try { r.Owner = null; r.Close(); }
            catch (Exception ex) { Log.Info("DataGrid", "ring close failed: " + ex.GetType().Name + ": " + ex.Message); }
        }

        void PlaceRing()
        {
            try { PlaceRingCore(); } catch (Exception ex) { Log.Info("DataGrid", "PlaceRing failed: " + ex.GetType().Name + ": " + ex.Message); }
        }

        void PlaceRingCore()
        {
            if (ring == null || !ring.IsVisible) return;
            var gh = new WindowInteropHelper(this).Handle; var rh = new WindowInteropHelper(ring).Handle;
            RECT r;
            if (gh == IntPtr.Zero || rh == IntPtr.Zero || !GetWindowRect(gh, out r)) return;
            double scale = 1; var src = PresentationSource.FromVisual(this);
            if (src != null && src.CompositionTarget != null) scale = src.CompositionTarget.TransformToDevice.M11;
            int d = (int)Math.Round(ringThickness * scale);
            const uint NOZORDER = 0x4, NOACTIVATE = 0x10;
            SetWindowPos(rh, IntPtr.Zero, r.L - d, r.T - d, (r.R - r.L) + 2 * d, (r.B - r.T) + 2 * d, NOZORDER | NOACTIVATE);
        }

        [DllImport("user32.dll")] static extern int GetWindowLong(IntPtr h, int i);
        [DllImport("user32.dll")] static extern int SetWindowLong(IntPtr h, int i, int v);
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [StructLayout(LayoutKind.Sequential)] struct RECT { public int L, T, R, B; }

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        DispatcherTimer focusPoll; bool lastFocused;

        /// <summary>Whether Windows says this window is the foreground window. WPF's own Activated/IsActive did not follow focus reliably when the grid is shown from inside Revit.</summary>
        bool IsForeground()
        {
            try { var h = new WindowInteropHelper(this).Handle; return h != IntPtr.Zero && GetForegroundWindow() == h; }
            catch (Exception) { return false; }
        }

        void StartFocusPoll()
        {
            if (focusPoll != null) return;
            focusPoll = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(120) };
            focusPoll.Tick += (s, e) => { try { bool f = IsForeground(); if (f != lastFocused) { lastFocused = f; UpdateFrame(); } } catch (Exception) { } };
            focusPoll.Start();
            Closed += (s, e) => focusPoll.Stop();
        }

        /// <summary>The Windows accent colour when it can be read, else the accent of the Revit theme.</summary>
        Brush FocusBrush()
        {
            if (focusBrush != null) return focusBrush;
            Brush b = null;
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\DWM"))
                {
                    object v = key == null ? null : key.GetValue("AccentColor");
                    if (v is int)
                    {
                        uint abgr = unchecked((uint)(int)v);          // 0xAABBGGRR
                        var c = Color.FromRgb((byte)(abgr & 0xFF), (byte)((abgr >> 8) & 0xFF), (byte)((abgr >> 16) & 0xFF));
                        b = new SolidColorBrush(c); b.Freeze();
                    }
                }
            }
            catch (Exception) { }
            return focusBrush = b ?? theme.Primary;
        }

        public void ClearStale() { stale = false; if (updateBadge != null) updateBadge.Visibility = Visibility.Collapsed; }

        void RequestRefresh() { var h = RefreshRequested; if (h != null) h(); }
        /// <summary>Right-click menu action: select the highlighted rows' elements in Revit (null = no menu). The grid never syncs selection by itself.</summary>
        public Action<List<Dictionary<string, object>>> SelectInRevit;
        public event Action Cancelled;
        /// <summary>Raised after a paste or an advanced edit changed cells (the modeless host applies them to Revit now).</summary>
        public event Action EditsCommitted;

        public bool Modeless;
        /// <summary>Modeless grids that apply edits on request: typed, pasted and advanced edits stay pending (shown on the bottom line) until Ctrl+S
        /// applies them and keeps the window open; Enter applies them and closes; Esc drops them. In edit mode Ctrl+Space selects the column, as in Excel.</summary>
        public bool ApplyOnDemand;
        /// <summary>Raised when Ctrl+Space asks for the pending edits to be applied to the model (the host runs it in a valid API context).</summary>
        public event Action ApplyRequested;
        public bool WasAccepted { get; private set; }
        public GridControl Grid { get { return grid; } }
        public GridSession Session { get { return session; } }
        public TextBox SearchBox { get { return search; } }
        public IntPtr Handle { get { return new WindowInteropHelper(this).Handle; } }

        // screen cycling (Alt+S)
        int screenState;
        Rect originalBounds;

        public GridWindow(GridSession session, GridTheme theme, string commandName, string search0 = "")
        {
            this.session = session; this.theme = theme; this.commandName = commandName;
            debounceSearch = session.TotalCount > 200;

            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.CanResize;
            ShowInTaskbar = true;
            Background = theme.Surface;
            WindowStartupLocation = WindowStartupLocation.Manual;
            SnapsToDevicePixels = true;
            UseLayoutRounding = true;
            MinWidth = 420; MinHeight = 260;
            WindowChrome.SetWindowChrome(this, new WindowChrome
            {
                CaptionHeight = 6, ResizeBorderThickness = new Thickness(6), GlassFrameThickness = new Thickness(0),
                CornerRadius = new CornerRadius(0), UseAeroCaptionButtons = false
            });

            grid = new GridControl(session, theme);
            grid.ContextMenuOpening += (s, e) =>
            {
                var menu = new ContextMenu();
                Func<string, string, Action, MenuItem> add = (header, keys, act) =>
                {
                    var mi = new MenuItem { Header = header, InputGestureText = keys };
                    mi.Click += (s2, e2) => { try { act(); } catch (Exception ex) { Log.Info("DataGrid", "menu action failed: " + ex); } };
                    menu.Items.Add(mi); return mi;
                };
                Action<string> query = q =>
                {
                    string t = search.Text.TrimEnd();
                    search.Text = (t.Length > 0 ? t + " " : "") + q; search.CaretIndex = search.Text.Length; FocusSearch();
                };
                string colKey = session.CursorColumn >= 0 && session.CursorColumn < session.Columns.Count
                    ? RevitBallet.Core.Query.QueryCompletion.KeyOf(session.Columns[session.CursorColumn].Name) : null;
                bool edit = session.EditMode, cells = edit && session.SelectedCellCount > 0;
                var rows = session.SelectedEntries();
                bool anyRows = rows != null && rows.Count > 0;
                Action sep = () => { if (menu.Items.Count > 0 && !(menu.Items[menu.Items.Count - 1] is Separator)) menu.Items.Add(new Separator()); };
                Action<GridCommand> run = c => Execute(GridKeyResult.Done(c));

                if (cells) add("Edit cells...", "Ctrl+H", () => run(GridCommand.AdvancedEdit));
                if (cells || (!edit && anyRows)) add("Copy", "Ctrl+C", () => run(GridCommand.Copy));
                if (edit) add("Paste", "Ctrl+V", () => run(GridCommand.Paste));
                if (cells)
                {
                    sep();
                    add("Fill down", "Ctrl+D", () => { session.FillDown(); run(GridCommand.CellsChanged); });
                    add("Fill right", "Ctrl+R", () => { session.FillRight(); run(GridCommand.CellsChanged); });
                    add("Clear contents", "", () => { session.ClearContents(); run(GridCommand.CellsChanged); });
                }
                sep();
                if (edit)
                {
                    add("Select row", "Shift+Space", () => { session.SelectRowsOfCells(); grid.InvalidateVisual(); RefreshStatus(); });
                    add("Select column", "Ctrl+Space", () => { session.SelectColumnsOfCells(); grid.InvalidateVisual(); RefreshStatus(); });
                }
                add("Select all", "Ctrl+A", () => { session.SelectAll(); grid.InvalidateVisual(); RefreshStatus(); });
                if (colKey != null)
                {
                    sep();
                    add("Sort A to Z", "", () => query("/s " + colKey + " asc"));
                    add("Sort Z to A", "", () => query("/s " + colKey + " desc"));
                    add("Show only this column", "", () => query("/ft " + colKey));
                    add("Hide this column", "", () => query("/rt " + colKey));
                }
                sep();
                var em = new MenuItem { Header = edit ? "Leave edit mode" : "Edit mode", InputGestureText = "F2" };
                em.Click += (s2, e2) => { var r = session.HandleKey(GridKey.F2, GridMods.None, GridFocus.Grid, false); if (r.Handled) Execute(r); };
                menu.Items.Add(em);
                add("Export to CSV", "Ctrl+E", () => run(GridCommand.Export));
                if (DeleteHandler != null && anyRows) add("Delete rows", "Delete", () => run(GridCommand.Delete));
                if (SelectInRevit != null && anyRows)
                {
                    sep();
                    add("Select in Revit", ApplyOnDemand ? (session.EditMode ? "Ctrl+S" : "Ctrl+Space") : "", () => SelectInRevit(session.SelectedEntries()));
                }
                while (menu.Items.Count > 0 && menu.Items[menu.Items.Count - 1] is Separator) menu.Items.RemoveAt(menu.Items.Count - 1);
                if (menu.Items.Count == 0) { e.Handled = true; return; }
                grid.ContextMenu = menu;
            };

            status = new TextBlock { Foreground = theme.TextDim, FontFamily = new FontFamily("Segoe UI"), FontSize = 11, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 12, 0), TextTrimming = TextTrimming.CharacterEllipsis };
            close = new TextBlock { Text = "✕", Foreground = theme.TextDim, FontFamily = new FontFamily("Segoe UI Symbol"), FontSize = 13, Padding = new Thickness(12, 0, 8, 0), VerticalAlignment = VerticalAlignment.Stretch, Cursor = Cursors.Hand };
            var closeHost = new Border { Background = Brushes.Transparent, Child = new Grid { Children = { close } } };
            close.VerticalAlignment = VerticalAlignment.Center;
            WindowChrome.SetIsHitTestVisibleInChrome(closeHost, true);
            closeHost.MouseEnter += (s, e) => { closeHost.Background = theme.Header; close.Foreground = theme.Danger; };
            closeHost.MouseLeave += (s, e) => { closeHost.Background = Brushes.Transparent; close.Foreground = theme.TextDim; };
            closeHost.MouseLeftButtonUp += (s, e) => Close();
            search = new TextBox
            {
                Background = Brushes.Transparent, Foreground = theme.Text, CaretBrush = theme.Primary, BorderThickness = new Thickness(0),
                FontFamily = new FontFamily("Segoe UI"), FontSize = 11, VerticalContentAlignment = VerticalAlignment.Center,
                Padding = new Thickness(0), SelectionBrush = theme.Primary, Text = search0 ?? ""
            };
            placeholder = new TextBlock { Text = "", Foreground = theme.TextFaint, FontFamily = new FontFamily("Segoe UI"), FontSize = 11, IsHitTestVisible = false, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 0, 0) };
            historyButton = new TextBlock { Text = "▾", Foreground = theme.TextDim, FontSize = 14, Padding = new Thickness(10, 0, 4, 0), VerticalAlignment = VerticalAlignment.Center, Cursor = Cursors.Hand, ToolTip = "Search history (F4)" };
            historyButton.MouseLeftButtonUp += (s, e) => ShowHistory();
            var searchInner = new Grid();
            searchInner.Children.Add(placeholder);
            searchInner.Children.Add(search);
            var searchDock = new DockPanel();
            searchDock.Children.Add(searchInner);
            // flat like the launcher: no rounded box, only a hairline under the input
            searchBorder = new Border
            {
                Background = Brushes.Transparent, BorderBrush = theme.Outline, BorderThickness = new Thickness(0, 0, 0, 1),
                Padding = new Thickness(4, 0, 0, 0), Height = grid.RowHeight + 1, Child = searchDock
            };

            // bottom line: command name and the counts, nothing else
            statusBar = new Border { Background = Brushes.Transparent, BorderBrush = theme.Outline, BorderThickness = new Thickness(0, 1, 0, 0), Height = grid.RowHeight + 1 };
            updateBadge = new TextBlock { Text = "\u25CF update available (F5)", Foreground = theme.Primary, FontFamily = new FontFamily("Segoe UI"), FontSize = 11, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12, 0, 12, 0), Visibility = Visibility.Collapsed, Cursor = Cursors.Hand, ToolTip = "The model changed. Click or press F5 to refresh the list." };
            updateBadge.MouseLeftButtonUp += (s0, e0) => RequestRefresh();
            var statusDock = new DockPanel();
            DockPanel.SetDock(updateBadge, Dock.Right);
            statusDock.Children.Add(updateBadge); statusDock.Children.Add(status);
            statusBar.Child = statusDock;
            statusBar.MouseLeftButtonDown += (s2, e2) => { if (e2.ButtonState == MouseButtonState.Pressed) { try { DragMove(); } catch { } } };

            var root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            body = new System.Windows.Controls.Grid();
            body.Children.Add(grid);
            System.Windows.Controls.Grid.SetRow(searchBorder, 0); System.Windows.Controls.Grid.SetRow(body, 1); System.Windows.Controls.Grid.SetRow(statusBar, 2);
            root.Children.Add(searchBorder); root.Children.Add(body); root.Children.Add(statusBar);
            WindowChrome.SetIsHitTestVisibleInChrome(searchBorder, true);
            frame = new Border { BorderBrush = theme.Outline, BorderThickness = new Thickness(1), Background = theme.Surface, Child = root };
            Content = frame;

            debounce = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            debounce.Tick += (s, e) => { debounce.Stop(); ApplySearch(); };
            search.TextChanged += (s, e) =>
            {
                placeholder.Visibility = search.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
                session.SearchInput = search.Text;   // the keys rules see the box as typed, not as last applied
                if (!acSetting && acPopup != null && acPopup.IsOpen) NarrowCompletion();
                if (debounceSearch) { debounce.Stop(); debounce.Start(); } else ApplySearch();
            };
            search.LostFocus += (s, e) => RecordHistory();
            session.Changed += RefreshStatus;
            grid.RowActivated += (r, c) => Accept();
            PreviewKeyDown += OnPreviewKeyDown;
            // The window has no frame: Win (the "mod" key), Alt or Shift held + left button drag anywhere moves it, as in a Linux window manager.
            PreviewMouseLeftButtonDown += (s2, e2) =>
            {
                // read the keys from Windows itself, not from WPF's input manager, which can miss Win under a WinForms loop or over RDP
                bool mod = KeyDown(0x5B) || KeyDown(0x5C) || KeyDown(0x12) || KeyDown(0x10);
                if (!mod || e2.ButtonState != MouseButtonState.Pressed) return;
                e2.Handled = true;
                bool win = KeyDown(0x5B) || KeyDown(0x5C);
                try { DragMove(); }
                catch (Exception ex) { Log.Info("DataGrid", "drag failed: " + ex.Message); }
                if (win) MaskWinRelease();
            };
            SourceInitialized += (s, e) => { RoundCorners(); };
            Activated += (s, e) => UpdateFrame();
            Closing += (s, e) => { closingDown = true; CloseRing(); };
            Loaded += (s, e) => StartFocusPoll();
            Deactivated += (s, e) => UpdateFrame();
            Loaded += (s, e) =>
            {
                FocusSearch(); RefreshStatus();
                if (session.TotalCount > 2000) Dispatcher.BeginInvoke(new Action(session.PrewarmIndex), DispatcherPriority.ApplicationIdle);
            };
            Closed += (s, e) => { debounce.Stop(); RecordHistory(); };
            placeholder.Visibility = search.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            RefreshStatus();
        }

        // ------------------------------------------------------------------ side pane (the launcher's "commands | instances" window)

        public GridSession SideSession { get { return side; } }

        /// <summary>Extra text at the end of the bottom line (the launcher says there that a dialog blocks Revit).</summary>
        public string Note { get { return note; } set { note = value ?? ""; RefreshStatus(); } }
        string note = "";

        /// <summary>Puts a second grid to the right of the first one. Tab goes search, left, right, search; the search box filters the left one only.
        /// Enter and double click accept like in a single grid; the host reads <see cref="Session"/> and <see cref="SideSession"/>.</summary>
        public void AddSidePane(GridSession sideSession, string title, double leftFraction = 0.68)
        {
            side = sideSession; sideTitle = title ?? "";
            sideGrid = new GridControl(sideSession, theme);
            body.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(leftFraction, GridUnitType.Star) });
            body.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1) });
            body.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1 - leftFraction, GridUnitType.Star) });
            var line = new Border { Background = theme.Outline };
            System.Windows.Controls.Grid.SetColumn(grid, 0); System.Windows.Controls.Grid.SetColumn(line, 1); System.Windows.Controls.Grid.SetColumn(sideGrid, 2);
            body.Children.Add(line); body.Children.Add(sideGrid);
            sideGrid.RowActivated += (r, c) => Accept();
            sideGrid.PreviewMouseDown += (s, e) => SetActivePane(true);
            grid.PreviewMouseDown += (s, e) => SetActivePane(false);
            sideSession.Changed += RefreshStatus;
            SetActivePane(false);
            RefreshStatus();
        }

        void SetActivePane(bool right)
        {
            sideActive = right && side != null;
            if (side == null) return;
            grid.Opacity = sideActive ? 0.6 : 1.0; sideGrid.Opacity = sideActive ? 1.0 : 0.6;
        }

        // ------------------------------------------------------------------ search

        void ApplySearch()
        {
            session.SetSearch(search.Text);   // column widths stay as they are: the user may have resized them
            grid.InvalidateVisual();
        }

        /// <summary>Apply pending debounced search text now (tests, accept).</summary>
        public void FlushSearch() { if (debounce.IsEnabled) { debounce.Stop(); ApplySearch(); } }

        void RecordHistory()
        {
            string t = (search.Text ?? "").Trim();
            if (!string.IsNullOrWhiteSpace(commandName) && t.Length > 0 && t != lastRecorded)
            {
                CustomGUIs.SearchQueryHistory.RecordQuery(commandName, t);
                lastRecorded = t;
            }
        }

        public void FocusSearch() { Activate(); search.Focus(); Keyboard.Focus(search); }
        public void FocusGrid() { var g = sideActive && sideGrid != null ? sideGrid : grid; g.Focus(); Keyboard.Focus(g); }

        void ShowHistory()
        {
            if (string.IsNullOrWhiteSpace(commandName)) return;
            var history = CustomGUIs.SearchQueryHistory.GetQueryHistory(commandName);
            if (history.Count == 0) return;
            history.Reverse();
            var list = new ListBox
            {
                Background = theme.Header, Foreground = theme.Text, BorderThickness = new Thickness(0), FontFamily = new FontFamily("Segoe UI"), FontSize = 13,
                MaxHeight = 280, Width = Math.Max(240, searchBorder.ActualWidth - 4), ItemsSource = history, Padding = new Thickness(4)
            };
            list.ItemContainerStyle = ThemedItemStyle();
            list.FocusVisualStyle = null;
            historyPopup = new Popup
            {
                PlacementTarget = searchBorder, Placement = PlacementMode.Bottom, StaysOpen = false, AllowsTransparency = true, PopupAnimation = PopupAnimation.None,
                Child = new Border { Background = theme.Header, BorderBrush = theme.Outline, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(10), Child = list, Margin = new Thickness(0, 4, 0, 8) }
            };
            Action<string> pick = q =>
            {
                historyPopup.IsOpen = false;
                search.Text = q; search.CaretIndex = q.Length; FocusSearch();
            };
            list.PreviewMouseLeftButtonUp += (s, e) => { if (list.SelectedItem != null) pick((string)list.SelectedItem); };
            list.KeyDown += (s, e) =>
            {
                if (e.Key == Key.Enter && list.SelectedItem != null) { pick((string)list.SelectedItem); e.Handled = true; }
                else if (e.Key == Key.Escape) { historyPopup.IsOpen = false; FocusSearch(); e.Handled = true; }
            };
            list.SelectedIndex = 0;
            historyPopup.IsOpen = true;
            list.Focus();
            var first = list.ItemContainerGenerator.ContainerFromIndex(0) as ListBoxItem;
            if (first != null) first.Focus();
        }

        // ------------------------------------------------------------------ query completion (Tab / Ctrl+Space in the search box)

        bool CompletionOpen { get { return acPopup != null && acPopup.IsOpen; } }

        RevitBallet.Core.Query.CompletionResult ComputeCompletion()
        {
            return RevitBallet.Core.Query.QueryCompletion.Complete(search.Text, session.Schema, session.DistinctValues);
        }

        /// <summary>Returns true when the key was a completion key. Tab (or Ctrl+Space where that is free) asks: one candidate completes at once, several open the popup.</summary>
        bool HandleCompletionKey(Key k, KeyEventArgs e)
        {
            var mods = Keyboard.Modifiers;
            if (CompletionOpen)
            {
                bool ctrl = (mods & ModifierKeys.Control) != 0;
                if (k == Key.Down || (ctrl && k == Key.J)) { MoveCompletion(1); e.Handled = true; return true; }
                if (k == Key.Up || (ctrl && k == Key.K)) { MoveCompletion(-1); e.Handled = true; return true; }
                if (k == Key.Tab || k == Key.Enter) { AcceptCompletion(acList.SelectedItem as RevitBallet.Core.Query.CompletionItem); e.Handled = true; return true; }
                if (k == Key.Escape) { acPopup.IsOpen = false; e.Handled = true; return true; }
                return false;                       // typing goes on and narrows the list
            }
            bool tab = k == Key.Tab && (mods == ModifierKeys.None);
            bool ctrlSpace = k == Key.Space && mods == ModifierKeys.Control && !ApplyOnDemand;
            if (!tab && !ctrlSpace) return false;
            var res = ComputeCompletion();
            Log.Info("DataGrid", "completion for '" + search.Text + "': stage=" + res.Stage + " items=" + res.Items.Count);
            if (res.Items.Count == 0) return false;               // Tab keeps its old job when there is nothing to complete
            e.Handled = true;
            if (res.Items.Count == 1) { Insert(res.Start, res.Items[0]); return true; }
            ShowCompletion(res);
            return true;
        }

        void Insert(int start, RevitBallet.Core.Query.CompletionItem item)
        {
            if (item == null) return;
            acSetting = true;
            try
            {
                string t = search.Text;
                search.Text = t.Substring(0, Math.Min(start, t.Length)) + item.Insert;
                search.CaretIndex = search.Text.Length;
            }
            finally { acSetting = false; }
        }

        void AcceptCompletion(RevitBallet.Core.Query.CompletionItem item)
        {
            if (acPopup != null) acPopup.IsOpen = false;
            Insert(acStart, item);
            FocusSearch();
        }

        void MoveCompletion(int d)
        {
            int n = acList.Items.Count; if (n == 0) return;
            int i = Math.Max(0, Math.Min(n - 1, acList.SelectedIndex + d));
            acList.SelectedIndex = i; acList.ScrollIntoView(acList.SelectedItem);
        }

        /// <summary>Typing while the popup is open recomputes the candidates from the text (the same computation Tab uses); nothing left closes it.</summary>
        void NarrowCompletion()
        {
            var res = ComputeCompletion();
            if (res.Items.Count == 0) { acPopup.IsOpen = false; return; }
            acStart = res.Start;
            acList.ItemsSource = res.Items;
            acList.SelectedIndex = 0;
            acList.ScrollIntoView(acList.SelectedItem);
        }

        void ShowCompletion(RevitBallet.Core.Query.CompletionResult res)
        {
            if (acPopup == null)
            {
                acList = new ListBox
                {
                    Background = theme.Header, Foreground = theme.Text, BorderThickness = new Thickness(0), FontFamily = new FontFamily("Segoe UI"), FontSize = 11,
                    Padding = new Thickness(2), Focusable = false
                };
                var row = new FrameworkElementFactory(typeof(StackPanel)); row.SetValue(StackPanel.OrientationProperty, Orientation.Horizontal);
                Action<string, double, Brush> col = (path, minW, brush) =>
                {
                    var tb = new FrameworkElementFactory(typeof(TextBlock));
                    tb.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding(path));
                    tb.SetValue(TextBlock.MinWidthProperty, minW);
                    tb.SetValue(TextBlock.ForegroundProperty, brush);
                    tb.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 0, 14, 0));
                    row.AppendChild(tb);
                };
                col("Label", 190, theme.Text); col("Alias", 100, theme.TextDim); col("Description", 0, theme.TextFaint);
                acList.ItemTemplate = new DataTemplate { VisualTree = row };
                acList.ItemContainerStyle = ThemedItemStyle(1);
                acList.PreviewMouseLeftButtonUp += (s, e) =>
                {
                    var item = (e.OriginalSource as FrameworkElement)?.DataContext as RevitBallet.Core.Query.CompletionItem;
                    if (item != null) { AcceptCompletion(item); e.Handled = true; }
                };
                acPopup = new Popup
                {
                    PlacementTarget = searchBorder, Placement = PlacementMode.Bottom, StaysOpen = false, AllowsTransparency = true, PopupAnimation = PopupAnimation.None,
                    Child = new Border { Background = theme.Header, BorderBrush = theme.Outline, BorderThickness = new Thickness(1), Child = acList, Margin = new Thickness(0, 0, 8, 8) }
                };
                Deactivated += (s, e) => { if (acPopup.IsOpen) acPopup.IsOpen = false; };
            }
            acStart = res.Start;
            acList.ItemsSource = res.Items;
            acList.MaxHeight = Math.Max(120, (grid.RowHeight + 2) * 12);
            acList.Width = Math.Max(300, searchBorder.ActualWidth - 20);
            acList.SelectedIndex = 0;
            acPopup.IsOpen = true;
        }

        /// <summary>List items without the stock blue selection: rounded, theme colours.</summary>
        Style ThemedItemStyle(double pad = 5)
        {
            var tpl = new ControlTemplate(typeof(ListBoxItem));
            var border = new FrameworkElementFactory(typeof(Border)) { Name = "bd" };
            border.SetValue(Border.CornerRadiusProperty, new CornerRadius(6));
            border.SetValue(Border.PaddingProperty, new Thickness(8, pad, 8, pad));
            border.SetValue(Border.BackgroundProperty, Brushes.Transparent);
            var presenter = new FrameworkElementFactory(typeof(ContentPresenter));
            border.AppendChild(presenter);
            tpl.VisualTree = border;
            var selected = new Trigger { Property = ListBoxItem.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Border.BackgroundProperty, theme.Selection, "bd"));
            tpl.Triggers.Add(selected);
            var hover = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
            hover.Setters.Add(new Setter(Border.BackgroundProperty, theme.SurfaceAlt, "bd"));
            tpl.Triggers.Add(hover);
            var style = new Style(typeof(ListBoxItem));
            style.Setters.Add(new Setter(Control.TemplateProperty, tpl));
            style.Setters.Add(new Setter(Control.ForegroundProperty, theme.Text));
            style.Setters.Add(new Setter(FrameworkElement.FocusVisualStyleProperty, null));
            return style;
        }

        // ------------------------------------------------------------------ status

        public void RefreshStatus()
        {
            int selected = session.EditMode ? session.SelectedCellRowCount : session.SelectedRowCount;
            int pending = PendingEditsCount();
            string edit = session.EditMode ? " [EDIT MODE]" : "";
            string pend = pending > 0 ? " (" + pending + " pending edits)" : "";
            Title = "Selected: " + selected + ", Filtered: " + session.RowCount + ", Total: " + session.TotalCount + edit + pend;
            status.Text = "Selected " + selected + "   Filtered " + session.RowCount + "   Total " + session.TotalCount
                + (note.Length > 0 ? "   " + note : "")
                + (side != null ? "   " + sideTitle + " " + side.SelectedRowCount + " of " + side.TotalCount : "")
                + (session.EditMode ? "   EDIT MODE" : "") + (pending > 0 ? "   " + pending + " pending" : "");
            status.Foreground = session.EditMode ? theme.Editable : theme.TextDim;
            // a pending transaction must be impossible to miss: accent line over the bottom bar, accent text, and what to press
            bool waiting = ApplyOnDemand && pending > 0;
            if (waiting)
            {
                status.Text = "\u25CF " + pending + " pending edit" + (pending == 1 ? "" : "s") + " - not in Revit yet.   Ctrl+S applies and selects   Enter applies, selects, closes   Esc discards";
                status.Foreground = theme.Primary;
                status.FontWeight = FontWeights.SemiBold;
            }
            else status.FontWeight = FontWeights.Normal;
            // the whole window gets the accent frame, so a pending transaction shows from across the screen
            framePending = waiting; UpdateFrame();
        }

        // ------------------------------------------------------------------ keys

        static GridKey Map(Key k)
        {
            switch (k)
            {
                case Key.Up: return GridKey.Up; case Key.Down: return GridKey.Down; case Key.Left: return GridKey.Left; case Key.Right: return GridKey.Right;
                case Key.PageUp: return GridKey.PageUp; case Key.PageDown: return GridKey.PageDown; case Key.Home: return GridKey.Home; case Key.End: return GridKey.End;
                case Key.Space: return GridKey.Space; case Key.Enter: return GridKey.Enter; case Key.Escape: return GridKey.Escape;
                case Key.Tab: return GridKey.Tab; case Key.Delete: return GridKey.Delete;
                case Key.F2: return GridKey.F2; case Key.F4: return GridKey.F4; case Key.F5: return GridKey.F5;
                case Key.A: return GridKey.A; case Key.C: return GridKey.C; case Key.D: return GridKey.D; case Key.E: return GridKey.E;
                case Key.H: return GridKey.H; case Key.R: return GridKey.R; case Key.S: return GridKey.S; case Key.V: return GridKey.V;
                case Key.OemPlus: case Key.Add: return GridKey.Plus;
                case Key.OemMinus: case Key.Subtract: return GridKey.Minus;
            }
            return GridKey.Other;
        }

        void OnPreviewKeyDown(object sender, KeyEventArgs e)
        {
            try { HandlePreviewKeyDown(e); }
            catch (Exception ex)
            {
                // never let a handler exception reach Revit's UI thread
                Log.Info("DataGrid", "key handling failed: " + ex);
                e.Handled = true;
            }
        }

        void HandlePreviewKeyDown(KeyEventArgs e)
        {
            if (historyPopup != null && historyPopup.IsOpen) return;
            Key k = e.Key == Key.System ? e.SystemKey : e.Key;
            var focus = search.IsKeyboardFocusWithin ? GridFocus.Search : GridFocus.Grid;
            if (k == Key.F5 && Refreshable && Keyboard.Modifiers == ModifierKeys.None) { e.Handled = true; RequestRefresh(); return; }
            if (focus == GridFocus.Search && HandleCompletionKey(k, e)) return;
            if (side != null && k == Key.Tab && Keyboard.Modifiers == ModifierKeys.None)
            {
                // search -> left -> right -> search
                if (focus == GridFocus.Search) { SetActivePane(false); FocusGrid(); }
                else if (!sideActive) { SetActivePane(true); FocusGrid(); }
                else { SetActivePane(false); FocusSearch(); }
                e.Handled = true; return;
            }
            var target = sideActive && focus == GridFocus.Grid ? side : session;
            var modsNow = Keyboard.Modifiers;
            bool ctrlNow = (modsNow & ModifierKeys.Control) != 0, shiftNow = (modsNow & ModifierKeys.Shift) != 0, altNow = (modsNow & ModifierKeys.Alt) != 0;
            // In edit mode Ctrl+Space is Excel's "select the whole column" (the session handles it); Ctrl+Alt+Space does the same where it is needed elsewhere.
            if (ApplyOnDemand && k == Key.Space && ctrlNow && altNow && !shiftNow)
            {
                e.Handled = true;
                var cols = session.HandleKey(GridKey.Space, GridControl.ToMods(ModifierKeys.Control), focus, false); if (cols.Handled) Execute(cols);
                return;
            }
            // Ctrl+S in edit mode (Excel's save) and Ctrl+Space outside it: pending edits go to the model first, then the highlighted rows become Revit's selection; the grid stays open
            bool applyKey = ApplyOnDemand && !shiftNow && !altNow && ctrlNow && ((k == Key.S && session.EditMode) || (k == Key.Space && !session.EditMode));
            if (applyKey)
            {
                e.Handled = true;
                if (PendingEditsCount() > 0) { var h = ApplyRequested; if (h != null) h(); }
                var rows = session.SelectedEntries();
                if (SelectInRevit != null && rows.Count > 0) SelectInRevit(rows);
                return;
            }
            // Ctrl+Space outside edit mode: run the same action as Enter on the highlighted rows, but keep the window open (Enter closes it)
            if (!ApplyOnDemand && k == Key.Space && ctrlNow && !shiftNow && !altNow)
            {
                e.Handled = true;
                Accept(keepOpen: true);
                return;
            }
            var res = target.HandleKey(Map(k), GridControl.ToMods(Keyboard.Modifiers), focus, DeleteHandler != null);
            if (!res.Handled) return;
            e.Handled = true;
            Execute(res);
        }

        /// <summary>Carry out what the session asked for. Public so tests can drive the same path as the keyboard.</summary>
        public void Execute(GridKeyResult res)
        {
            switch (res.Command)
            {
                case GridCommand.Accept: Accept(); break;
                case GridCommand.Cancel: RequestCancel(); break;
                case GridCommand.EditModeChanged: grid.InvalidateVisual(); RefreshStatus(); break;
                case GridCommand.EditUnavailable:
                    if (EditUnavailableHandler != null) EditUnavailableHandler();
                    break;
                case GridCommand.AdvancedEdit:
                    if (AdvancedEditHandler != null) AdvancedEditHandler();
                    grid.InvalidateVisual(); RefreshStatus();
                    RaiseEditsCommitted();
                    break;
                case GridCommand.Paste: Paste(); RaiseEditsCommitted(); break;
                case GridCommand.Copy:
                    { string t = session.SelectionAsText(); if (t.Length > 0) { try { Clipboard.SetText(t); } catch { } } }
                    break;
                case GridCommand.Delete: DeleteSelected(); break;
                case GridCommand.Export: if (ExportHandler != null) ExportHandler(session.ToCsv()); break;
                case GridCommand.FontLarger: grid.ZoomBy(1); break;
                case GridCommand.FontSmaller: grid.ZoomBy(-1); break;
                case GridCommand.CycleScreens: CycleScreens(); break;
                case GridCommand.FocusSearch: FocusSearch(); break;
                case GridCommand.FocusGrid: FocusGrid(); break;
                case GridCommand.ShowHistory: ShowHistory(); break;
                case GridCommand.CellsChanged: grid.InvalidateVisual(); RefreshStatus(); RaiseEditsCommitted(); break;
                case GridCommand.ScrollX: grid.ScrollBy(res.ScrollDx, 0); break;
            }
        }

        void RaiseEditsCommitted()
        {
            var h = EditsCommitted;
            if (h != null && session.ModifiedCount > 0) h();
        }

        void Paste()
        {
            string text = null;
            try { text = Clipboard.ContainsText() ? Clipboard.GetText() : null; } catch { }
            if (text == null) { if (InfoHandler != null) InfoHandler("Clipboard does not contain text data."); return; }
            var r = session.Paste(text);
            if (r.Error != null && InfoHandler != null) InfoHandler(r.Error);
            grid.InvalidateVisual(); RefreshStatus();
        }

        void DeleteSelected()
        {
            var victims = session.DeleteCandidates();
            if (victims.Count == 0 || DeleteHandler == null) return;
            if (DeleteHandler(victims)) session.RemoveEntries(victims);
        }

        /// <summary>True while an Accepted handler runs for Ctrl+Space (act on the rows, keep the window open) rather than Enter (act, then close).</summary>
        public bool KeepOpenRequested { get; private set; }

        public void Accept(bool keepOpen = false)
        {
            FlushSearch();
            WasAccepted = true;
            KeepOpenRequested = keepOpen;
            var h = Accepted; if (h != null) h();
            KeepOpenRequested = false;
            if (!Modeless && !keepOpen) Close();
        }

        public void RequestCancel()
        {
            session.MarkCancelled();
            var h = Cancelled; if (h != null) h();
            Close();
        }

        // ------------------------------------------------------------------ placement

        [DllImport("user32.dll")] static extern short GetAsyncKeyState(int vKey);
        [StructLayout(LayoutKind.Sequential)] struct KbdInput { public uint type; public ushort vk, scan; public uint flags, time; public IntPtr extra; public long pad1, pad2; }
        [DllImport("user32.dll", SetLastError = true)] static extern uint SendInput(uint n, KbdInput[] inputs, int size);

        /// <summary>Releasing Win with nothing else pressed opens the Start menu. A press of an unassigned key while Win is still down makes Windows treat
        /// Win as used (the trick key-remapping tools use), so a Win+drag move ends quietly.</summary>
        static void MaskWinRelease()
        {
            var down = new KbdInput { type = 1, vk = 0xE8 };
            var up = new KbdInput { type = 1, vk = 0xE8, flags = 2 };
            SendInput(2, new[] { down, up }, Marshal.SizeOf(typeof(KbdInput)));
        }

        static bool KeyDown(int vk) { return (GetAsyncKeyState(vk) & 0x8000) != 0; }

        static class Dwm
        {
            [DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
        }

        // Windows 11 rounds top-level windows by 8 effective pixels (4 for "small"); Windows 10 ignores the request and returns an error, and a
        // maximised or snapped-full window is drawn square. So: rounded when DWM accepted DWMWA_WINDOW_CORNER_PREFERENCE and we are in Normal state.
        bool dwmRounds;
        void RoundCorners()
        {
            try { int pref = 2; dwmRounds = Dwm.DwmSetWindowAttribute(Handle, 33, ref pref, 4) == 0; } catch { dwmRounds = false; }
        }

        /// <summary>Corner radius of the window in DIPs as Windows will draw it right now (0 = square).</summary>
        double CornerR() { return dwmRounds && WindowState == WindowState.Normal ? 8 : 0; }

        int cascadeIndex;
        /// <summary>Several grids of one command: the window opens down-right of the centred spot by <paramref name="index"/> steps, so they do not stack exactly. Call before Show.</summary>
        public void Cascade(int index) { cascadeIndex = index; }

        /// <summary>Size to the content (columns and rows) and centre on the given work area (device pixels), or span all of it.</summary>
        public void PlaceOn(System.Drawing.Rectangle workArea, bool span)
        {
            var dpi = VisualTreeHelper.GetDpi(this);
            double sx = dpi.DpiScaleX, sy = dpi.DpiScaleY;
            double waW = workArea.Width / sx, waH = workArea.Height / sy, waL = workArea.Left / sx, waT = workArea.Top / sy;
            double chromeH = 2 * (grid.RowHeight + 1) + 8;
            double w = span ? waW : Math.Min(waW - 40, Math.Max(MinWidth, grid.ContentWidth + 12));
            double h = Math.Min(waH - 40, Math.Max(MinHeight, chromeH + grid.HeaderHeight + Math.Max(3, session.RowCount) * grid.RowHeight + 12));
            Width = w; Height = h;
            Left = span ? waL : waL + (waW - w) / 2;
            Top = waT + (waH - h) / 2;
            if (!span && cascadeIndex > 0)
            {
                double off = 32 * cascadeIndex;
                Left = Math.Min(Left + off, Math.Max(waL, waL + waW - w)); Top = Math.Min(Top + off, Math.Max(waT, waT + waH - h));
            }
            originalBounds = new Rect(Left, Top, Width, Height);
            screenState = span ? System.Windows.Forms.Screen.AllScreens.Length : 0;
            UpdateFrame();
        }

        void CycleScreens()
        {
            var screens = System.Windows.Forms.Screen.AllScreens.OrderBy(s => s.Bounds.X).ToArray();
            var dpi = VisualTreeHelper.GetDpi(this);
            double sx = dpi.DpiScaleX, sy = dpi.DpiScaleY;
            WindowState = WindowState.Normal;
            var center = new System.Drawing.Point((int)((Left + Width / 2) * sx), (int)((Top + Height / 2) * sy));
            var current = System.Windows.Forms.Screen.FromPoint(center);
            Action<System.Drawing.Rectangle> set = r => { Left = r.Left / sx; Top = r.Top / sy; Width = r.Width / sx; Height = Math.Min(Height, r.Height / sy); };
            if (screens.Length <= 1)
            {
                if (screenState == 0) { WindowState = WindowState.Maximized; screenState = 1; }
                else { Left = originalBounds.Left; Top = originalBounds.Top; Width = originalBounds.Width; Height = originalBounds.Height; screenState = 0; }
                return;
            }
            if (screenState == 0 || screenState >= screens.Length)
            {
                if (screenState >= screens.Length) { Left = originalBounds.Left; Top = originalBounds.Top; Width = originalBounds.Width; Height = originalBounds.Height; screenState = 0; return; }
                int ci = Array.FindIndex(screens, s => s.DeviceName == current.DeviceName);
                var right = screens[(ci + 1) % screens.Length];
                set(System.Drawing.Rectangle.Union(current.WorkingArea, right.WorkingArea));
                screenState = 1;
            }
            else
            {
                screenState++;
                var include = screens.Take(screenState).ToArray();
                var u = include[0].WorkingArea; foreach (var s in include) u = System.Drawing.Rectangle.Union(u, s.WorkingArea);
                set(u);
            }
            Activate();
        }
    }
}
