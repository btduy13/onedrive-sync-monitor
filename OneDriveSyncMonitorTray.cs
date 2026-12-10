using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Management;
using System.Text;
using System.Text.RegularExpressions;
using System.Security.Principal;
using System.Collections.Generic;
using System.Collections;
using System.Web.Script.Serialization;
using System.Threading.Tasks;
using System.Windows.Forms;

internal sealed class TrayApplicationContext : ApplicationContext
{
    private readonly NotifyIcon notifyIcon;
    private readonly Timer timer;
    private readonly string installPath;
    private readonly string monitorScript;
    private readonly string statePath;
    private Process monitorProcess;
    private DashboardForm dashboard;
    private volatile bool exiting;
    private bool ticking;
    private readonly Control invoker;
    private readonly System.Threading.EventWaitHandle showEvent;
    // Continuations of background work run here. Taken once the first control exists: the
    // current synchronization context is not reliable later (a message loop that ends resets it).
    private readonly TaskScheduler ui;
    internal const string ShowEventName = "OneDriveSyncMonitorTray-ShowDashboard-CurrentUser";
    private const string AppTitle = "OneDrive Sync Monitor";

    // One WMI query answers "is the monitor running" and "is the supervisor running" for the tray
    // and the dashboard within the same 10-second tick.
    private readonly object probeLock = new object();
    private DateTime probeUtc = DateTime.MinValue;
    private bool probedMonitor, probedSupervisor;

    public TrayApplicationContext(bool showDashboard = false)
    {
        installPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OneDriveSyncMonitor");
        monitorScript = Path.Combine(installPath, "OneDriveSyncMonitor.ps1");
        statePath = Path.Combine(installPath, "state.json");

        var menu = new ContextMenuStrip();
        ui = TaskScheduler.FromCurrentSynchronizationContext();
        var status = new ToolStripMenuItem("Đang kiểm tra...") { Enabled = false };
        var openDashboard = new ToolStripMenuItem("Mở bảng theo dõi", null, (s, e) => ShowDashboard());
        var openLog = new ToolStripMenuItem("Mở log monitor", null, (s, e) => OpenFile(Path.Combine(installPath, "monitor.log")));
        var openFolder = new ToolStripMenuItem("Mở thư mục dữ liệu", null, (s, e) => OpenFile(installPath));
        var testAlert = new ToolStripMenuItem("Gửi test alert", null, (s, e) => {
            if (MessageBox.Show("Gửi một cảnh báo thử qua Power Automate?", AppTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            if (!File.Exists(monitorScript)) { MessageBox.Show("Không tìm thấy monitor: " + monitorScript, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            var item = (ToolStripMenuItem)s;
            item.Enabled = false;
            Task.Factory.StartNew(() => TestAlertResult(installPath, 120000)).ContinueWith(t =>
            {
                item.Enabled = true;
                if (t.IsFaulted) MessageBox.Show(t.Exception.GetBaseException().Message, "Không thể gửi cảnh báo thử", MessageBoxButtons.OK, MessageBoxIcon.Error);
                else MessageBox.Show(t.Result, AppTitle, MessageBoxButtons.OK, t.Result.StartsWith("Đã gửi", StringComparison.Ordinal) ? MessageBoxIcon.Information : MessageBoxIcon.Error);
            }, ui);
        });
        bool updatingEmailMenu = false;
        var emailToggle = new ToolStripMenuItem("Gửi email IT") { CheckOnClick = true, Checked = ReadItEmailEnabled() };
        emailToggle.CheckedChanged += (s, e) => {
            if (updatingEmailMenu) return;
            emailToggle.Enabled = false;
            SetItEmail(emailToggle.Checked, () => {
                updatingEmailMenu = true;
                emailToggle.Checked = ReadItEmailEnabled();
                updatingEmailMenu = false;
                emailToggle.Enabled = true;
            });
        };
        menu.Opening += (s, e) => { updatingEmailMenu = true; emailToggle.Checked = ReadItEmailEnabled(); updatingEmailMenu = false; };
        var restart = new ToolStripMenuItem("Khởi động lại monitor", null, (s, e) => RestartMonitor());
        var exitUi = new ToolStripMenuItem("Ẩn icon và tiếp tục chạy nền", null, (s, e) => Exit(false));
        var exitAll = new ToolStripMenuItem("Dừng monitor và thoát icon", null, (s, e) => Exit(true));
        menu.Items.Add(status);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(openDashboard);
        menu.Items.Add(openLog);
        menu.Items.Add(openFolder);
        menu.Items.Add(new ToolStripMenuItem("Trạng thái từng thư viện", null, (s, e) => OpenFile(Path.Combine(installPath, "libraries", "status.json"))));
        menu.Items.Add(testAlert);
        menu.Items.Add(emailToggle);
        menu.Items.Add(restart);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(exitUi);
        menu.Items.Add(exitAll);

        notifyIcon = new NotifyIcon
        {
            Icon = CreateIcon(),
            Text = AppTitle,
            Visible = true,
            ContextMenuStrip = menu
        };
        notifyIcon.DoubleClick += (s, e) => ShowDashboard();

        timer = new Timer { Interval = 10000 };
        timer.Tick += (s, e) => Tick(status);
        timer.Start();
        StartMonitor();
        Tick(status);

        // The desktop/Start menu shortcut launches a second copy with --dashboard; that copy
        // signals this event and exits, and this instance opens the dashboard on its UI thread.
        // The listener owns the event and disposes it when it stops, so exit never disposes it
        // under a pending wait.
        invoker = new Control();
        invoker.CreateControl();
        showEvent = new System.Threading.EventWaitHandle(false, System.Threading.EventResetMode.AutoReset, ShowEventName);
        var listener = new System.Threading.Thread(() =>
        {
            try
            {
                while (!exiting)
                {
                    if (!showEvent.WaitOne(1000)) continue;
                    if (exiting) break;
                    try { invoker.BeginInvoke((Action)ShowDashboard); } catch (InvalidOperationException) { }
                }
            }
            finally { showEvent.Dispose(); }
        }) { IsBackground = true };
        listener.Start();
        if (showDashboard) ShowDashboard();
    }

    private void ShowDashboard()
    {
        if (dashboard == null || dashboard.IsDisposed)
        {
            dashboard = new DashboardForm(installPath, () => Known(MonitorState()), () => Known(SupervisorState()), () => ReadItEmailEnabled(), RestartMonitor);
            dashboard.FormClosed += (s, e) => dashboard = null;
        }
        dashboard.Show();
        if (dashboard.WindowState == FormWindowState.Minimized) dashboard.WindowState = FormWindowState.Normal;
        dashboard.BringToFront();
        dashboard.Activate();
        dashboard.RefreshData();
    }

    // Every 10 seconds: probe processes and read the monitor state off the UI thread, then
    // update the menu and a visible dashboard. A tick still running is not started twice.
    private void Tick(ToolStripMenuItem status)
    {
        if (ticking || exiting) return;
        ticking = true;
        Task.Factory.StartNew(() => ReadTrayStatus()).ContinueWith(t =>
        {
            ticking = false;
            if (exiting) return;
            var text = t.IsFaulted ? "không đọc được state.json" : t.Result;
            status.Text = "Trạng thái: " + text;
            var tip = "OneDrive: " + text;
            notifyIcon.Text = tip.Length > 63 ? tip.Substring(0, 63) : tip;
            // A dashboard hidden while a bulk action finishes is refreshed when it is shown again.
            if (dashboard != null && !dashboard.IsDisposed && dashboard.Visible) dashboard.RefreshData();
        }, ui);
    }

    private string ReadTrayStatus()
    {
        string state = "Unknown";
        string detail = "chưa có state.json";
        if (File.Exists(statePath))
        {
            IDictionary<string, object> document = null;
            // Half-written while the monitor saves it: the status stays Unknown until the next tick.
            try { document = new JavaScriptSerializer().DeserializeObject(DashboardForm.ReadSharedText(statePath)) as IDictionary<string, object>; }
            catch (ArgumentException) { }
            catch (InvalidOperationException) { }
            object value;
            if (document != null && document.TryGetValue("Status", out value) && value != null) state = Convert.ToString(value);
            // A bare "Critical" says nothing: show what the first critical issue says.
            var issues = document != null && document.TryGetValue("Issues", out value) ? value as IList : null;
            foreach (object entry in issues ?? new object[0])
            {
                var issue = entry as IDictionary<string, object>;
                object severity, message;
                if (issue != null && issue.TryGetValue("Severity", out severity) && Convert.ToString(severity) == "Critical" &&
                    issue.TryGetValue("Message", out message) && !string.IsNullOrWhiteSpace(Convert.ToString(message)))
                { state = Convert.ToString(message).Trim(); break; }
            }
            if (state.Length > 120) state = state.Substring(0, 120) + "…";
            detail = "cập nhật " + File.GetLastWriteTime(statePath).ToString("HH:mm:ss");
            if (DateTime.UtcNow - File.GetLastWriteTimeUtc(statePath) > TimeSpan.FromMinutes(5)) state = "Stale";
        }
        var running = MonitorState();
        if (running == null) { state = "Unknown"; detail += ", chưa rõ monitor có chạy không"; }
        else if (!running.Value) state = "Stopped";
        return state + " (" + detail + ")";
    }

    private void StartMonitor()
    {
        if (!File.Exists(monitorScript) || IsMonitorRunning()) return;
        RunMonitor("", true);
    }

    private bool IsMonitorRunning()
    {
        return MonitorState() ?? false;
    }

    // null: the process probe failed, so nobody knows. Never shown as "stopped".
    private bool? MonitorState()
    {
        bool monitor, supervisor;
        if (Probe(out monitor, out supervisor)) return monitor;
        if (monitorProcess != null && !monitorProcess.HasExited) return true;
        return null;
    }

    private bool? SupervisorState()
    {
        bool monitor, supervisor;
        if (Probe(out monitor, out supervisor)) return supervisor;
        return null;
    }

    // For the dashboard: a probe that cannot answer throws, and the dashboard shows "unknown".
    private static bool Known(bool? running)
    {
        if (running == null) throw new InvalidOperationException("Không kiểm tra được tiến trình (WMI).");
        return running.Value;
    }

    private bool Probe(out bool monitor, out bool supervisor)
    {
        lock (probeLock)
        {
            if (DateTime.UtcNow - probeUtc > TimeSpan.FromSeconds(5))
            {
                var supervisorScript = Path.Combine(installPath, "MultiLibrarySync.ps1");
                try
                {
                    var ids = OwnedScriptIds(monitorScript, supervisorScript);
                    probedMonitor = ids[monitorScript].Count > 0;
                    probedSupervisor = ids[supervisorScript].Count > 0;
                    probeUtc = DateTime.UtcNow;
                }
                catch (Exception)
                {
                    monitor = supervisor = false;
                    return false;
                }
            }
            monitor = probedMonitor;
            supervisor = probedSupervisor;
            return true;
        }
    }

    // PowerShell processes of this user running each script with -File, in one WMI query.
    // Handle is the key of Win32_Process: without it InvokeMethod (GetOwnerSid) throws. The
    // timeout bounds a stuck WMI: the query runs under probeLock, so it would freeze the tray.
    private static Dictionary<string, List<int>> OwnedScriptIds(params string[] scriptPaths)
    {
        var ids = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
        foreach (var script in scriptPaths) ids[script] = new List<int>();
        var sid = WindowsIdentity.GetCurrent().User.Value;
        using (var searcher = new ManagementObjectSearcher(new ManagementScope(), new ObjectQuery("SELECT Handle, ProcessId, CommandLine FROM Win32_Process WHERE Name='powershell.exe'"),
            new EnumerationOptions { Timeout = TimeSpan.FromSeconds(15) }))
        using (var results = searcher.Get())
        foreach (ManagementObject item in results)
        {
            var command = item["CommandLine"] as string ?? "";
            var match = Regex.Match(command, @"(?i)(?:^|\s)-File\s+(?:""([^""]+)""|(\S+))");
            if (!match.Success) continue;
            if (Regex.IsMatch(command.Substring(0, match.Index), @"(?i)(?:^|\s)-(?:Command|EncodedCommand|C|Enc)(?:\s|$)")) continue;
            var path = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;
            List<int> list;
            if (!ids.TryGetValue(path, out list)) continue;
            using (var owner = item.InvokeMethod("GetOwnerSid", null, null))
                if (owner != null && (string)owner["Sid"] == sid) list.Add(Convert.ToInt32(item["ProcessId"]));
        }
        return ids;
    }

    private void RunMonitor(string arguments, bool hidden = false)
    {
        if (!File.Exists(monitorScript)) { MessageBox.Show("Không tìm thấy monitor: " + monitorScript, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
        try
        {
            var ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell\\v1.0\\powershell.exe");
            var config = Path.Combine(installPath, "config.json");
            var args = "-NoProfile -ExecutionPolicy Bypass -File \"" + monitorScript + "\" -ConfigPath \"" + config + "\"" + (string.IsNullOrWhiteSpace(arguments) ? "" : " " + arguments);
            monitorProcess = Process.Start(new ProcessStartInfo(ps, args) { UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden });
            lock (probeLock) probeUtc = DateTime.MinValue;
        }
        catch (Exception ex) { MessageBox.Show(ex.Message, "Không thể khởi động monitor", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }

    // Runs the monitor's -TestAlert (call it off the UI thread) and says whether it worked: the
    // monitor exits non-zero when the webhook is missing, invalid or refuses the alert.
    internal static string TestAlertResult(string installPath, int timeoutMs)
    {
        var ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell\\v1.0\\powershell.exe");
        var script = Path.Combine(installPath, "OneDriveSyncMonitor.ps1");
        var config = Path.Combine(installPath, "config.json");
        var args = "-NoProfile -ExecutionPolicy Bypass -File \"" + script + "\" -ConfigPath \"" + config + "\" -TestAlert";
        using (var process = Process.Start(new ProcessStartInfo(ps, args) { UseShellExecute = false, CreateNoWindow = true }))
        {
            if (!process.WaitForExit(timeoutMs)) return "Cảnh báo thử chưa xong sau " + timeoutMs / 1000 + " giây. Xem monitor.log.";
            return process.ExitCode == 0 ? "Đã gửi cảnh báo thử. Kiểm tra Power Automate hoặc hộp thư IT."
                : "Gửi cảnh báo thử không thành công (mã thoát " + process.ExitCode + "). Kiểm tra webhook trong Cài đặt và xem monitor.log.";
        }
    }

    private bool ReadItEmailEnabled()
    {
        try
        {
            var config = Path.Combine(installPath, "config.json");
            if (!File.Exists(config)) return true;
            var text = DashboardForm.ReadSharedText(config);
            var match = Regex.Match(text, "\"NotifyItEmailEnabled\"\\s*:\\s*(true|false)", RegexOptions.IgnoreCase);
            return !match.Success || !string.Equals(match.Groups[1].Value, "false", StringComparison.OrdinalIgnoreCase);
        }
        catch { return true; }
    }

    // Saved through the UI helper (same settings lock as the dashboard), off the UI thread.
    private void SetItEmail(bool enabled, Action done)
    {
        var helper = Path.Combine(installPath, "Manage-OneDriveSyncMonitorUi.ps1");
        Task.Factory.StartNew(() =>
        {
            var ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell\\v1.0\\powershell.exe");
            var args = "-NoProfile -ExecutionPolicy Bypass -File \"" + helper + "\" -Action SetPreference -Name Email -Value " + (enabled ? "true" : "false");
            using (var process = Process.Start(new ProcessStartInfo(ps, args) { UseShellExecute = false, CreateNoWindow = true }))
            {
                if (!process.WaitForExit(30000)) throw new TimeoutException("Lưu thiết lập quá thời gian. Kiểm tra log.");
                if (process.ExitCode != 0) throw new InvalidOperationException("Không thể lưu thiết lập email IT.");
            }
        }).ContinueWith(t =>
        {
            if (t.IsFaulted) MessageBox.Show(t.Exception.GetBaseException().Message, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error);
            done();
        }, ui);
    }

    // Stopping the monitor is not harmless: it also sends IT alerts and the forced-sync report,
    // installs updates, restarts a stuck OneDrive and lifts an abandoned manual pause.
    private const string MonitorDuties = "Khi monitor dừng: không gửi cảnh báo và báo cáo đồng bộ ép buộc cho IT, không tự cập nhật, " +
        "không tự khởi động lại OneDrive khi kẹt và không tự bật lại đồng bộ bị bỏ dở sau thao tác thủ công.";

    private void RestartMonitor()
    {
        if (MessageBox.Show("Khởi động lại monitor?\n\nMonitor dừng vài giây rồi chạy lại. " + MonitorDuties + "\nĐồng bộ thư viện vẫn chạy.",
            AppTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        Task.Factory.StartNew(() => { StopMonitor(); StartMonitor(); }).ContinueWith(t =>
        {
            if (t.IsFaulted) MessageBox.Show(t.Exception.GetBaseException().Message, "Không thể khởi động lại monitor", MessageBoxButtons.OK, MessageBoxIcon.Error);
            if (dashboard != null && !dashboard.IsDisposed) dashboard.RefreshData();
        }, ui);
    }

    private void StopMonitor()
    {
        foreach (int id in OwnedScriptIds(monitorScript)[monitorScript])
        {
            try
            {
                using (var process = Process.GetProcessById(id))
                {
                    process.Kill();
                    if (!process.WaitForExit(5000)) throw new TimeoutException("Monitor chưa dừng.");
                }
            }
            catch (ArgumentException) { } // already exited
            catch (InvalidOperationException) { }
        }
        lock (probeLock) probeUtc = DateTime.MinValue;
    }

    // Exit refuses while dashboard helpers are still working: their sync pause belongs to this
    // process. A pause this process still owns is lifted before it goes away.
    internal static string PrepareExit(string installPath, int processId)
    {
        int busy = DashboardForm.ActionsInFlight();
        if (busy > 0) return "Đang xử lý " + busy + " thao tác. Chờ xong rồi thoát, nếu không đồng bộ có thể bị tạm dừng.";
        DashboardForm.ResumeOwnedPause(installPath, processId);
        return null;
    }

    private void Exit(bool stopMonitor)
    {
        var refusal = PrepareExit(installPath, Process.GetCurrentProcess().Id);
        if (refusal != null) { MessageBox.Show(refusal, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
        if (!stopMonitor) { ExitThread(); return; }
        if (MessageBox.Show("Dừng monitor và thoát icon?\n\n" + MonitorDuties + "\nĐồng bộ thư viện vẫn chạy. Monitor chạy lại khi mở lại ứng dụng.",
            AppTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        Task.Factory.StartNew(StopMonitor).ContinueWith(t =>
        {
            if (t.IsFaulted) MessageBox.Show(t.Exception.GetBaseException().Message, "Không thể dừng monitor");
            ExitThread();
        }, ui);
    }

    // The app's own log and status files open in their viewer; the data folder only through
    // Explorer (DashboardForm.FolderOpener). Anything else is refused, never shell-executed.
    private static void OpenFile(string path)
    {
        try
        {
            var start = File.Exists(path) ? new ProcessStartInfo(path) { UseShellExecute = true } : DashboardForm.FolderOpener(path);
            if (start == null) { MessageBox.Show("Không tìm thấy: " + path, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            using (Process.Start(start)) { }
        }
        catch (Exception ex) { MessageBox.Show(ex.Message, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }

    internal static Icon CreateIcon()
    {
        return AppLogo.CreateIcon(32);
    }

    protected override void ExitThreadCore()
    {
        if (exiting) return;
        exiting = true;
        timer.Stop();
        notifyIcon.Visible = false;
        notifyIcon.Dispose();
        invoker.Dispose();
        base.ExitThreadCore();
    }
}

internal sealed partial class DashboardForm : Form
{
    private readonly string installPath;
    private readonly Func<bool> monitorRunning;
    private readonly Func<bool> supervisorRunning;
    private readonly Func<bool> emailEnabled;
    private readonly Action restartMonitor;
    // See TrayApplicationContext.ui.
    private readonly TaskScheduler ui;
    private readonly Label headline;
    private readonly Label summary;
    private readonly Label activity;
    private readonly Button pauseButton;
    private readonly DataGridView libraries;
    private readonly TextBox details;
    private readonly Button openLocal;
    private readonly Font statusFont;
    private readonly Bitmap logoImage;
    private readonly TabControl tabs;
    private readonly TableLayoutPanel overviewLayout;
    private readonly Dictionary<string, string> roots = new Dictionary<string, string>();
    private readonly Dictionary<string, string> urls = new Dictionary<string, string>();
    private readonly Dictionary<string, IDictionary<string, object>> rowData = new Dictionary<string, IDictionary<string, object>>();
    private bool rebuildingLibraries;
    public bool DataLoadSucceeded { get; private set; }
    public int LibraryCount { get { return libraries.Rows.Count; } }

    private static readonly Color Ok = Color.FromArgb(19, 116, 73);
    private static readonly Color Warn = Color.FromArgb(161, 105, 14);
    private static readonly Color Bad = Color.FromArgb(185, 45, 45);
    private static readonly Color Muted = Color.FromArgb(75, 91, 109);
    private static readonly Color Info = Color.FromArgb(30, 90, 160);
    // Headline colours on the dark header.
    private static readonly Color HeadGood = Color.FromArgb(150, 236, 188);
    private static readonly Color HeadInfo = Color.FromArgb(192, 215, 240);
    private static readonly Color HeadAttention = Color.FromArgb(255, 208, 140);
    private static readonly Color HeadBad = Color.FromArgb(255, 150, 150);

    public DashboardForm(string installPath, Func<bool> monitorRunning, Func<bool> supervisorRunning, Func<bool> emailEnabled, Action restartMonitor)
    {
        ui = TaskScheduler.FromCurrentSynchronizationContext();
        this.installPath = installPath;
        this.monitorRunning = monitorRunning;
        this.supervisorRunning = supervisorRunning;
        this.emailEnabled = emailEnabled;
        this.restartMonitor = restartMonitor;
        Text = "OneDrive Sync Monitor — Bảng theo dõi";
        Icon = TrayApplicationContext.CreateIcon();
        Font = new Font("Segoe UI", 9F);
        BackColor = Color.FromArgb(246, 248, 251);
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(900, 600);
        Size = new Size(1180, 760);
        statusFont = new Font(Font, FontStyle.Bold);

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(14) };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 74));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(layout);

        // Header: app identity, one-line health verdict, and the most used control.
        var header = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(21, 47, 78) };
        logoImage = AppLogo.Render(48);
        header.Controls.Add(new PictureBox { Image = logoImage, Location = new Point(14, 12), Size = new Size(48, 48), SizeMode = PictureBoxSizeMode.StretchImage });
        header.Controls.Add(new Label { Text = "OneDrive Sync Monitor", ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 15F), Location = new Point(72, 8), AutoSize = true });
        headline = new Label { Text = "Đang đọc trạng thái…", ForeColor = Color.FromArgb(192, 215, 240), Font = new Font("Segoe UI Semibold", 10.5F), Location = new Point(74, 42), AutoSize = false, AutoEllipsis = true, Size = new Size(600, 24) };
        header.Controls.Add(headline);
        pauseButton = new Button { Text = "Tạm dừng đồng bộ", Width = 215, Height = 34, FlatStyle = FlatStyle.Flat, ForeColor = Color.White,
            BackColor = Color.FromArgb(44, 78, 117), Anchor = AnchorStyles.Top | AnchorStyles.Right };
        pauseButton.FlatAppearance.BorderColor = Color.FromArgb(120, 150, 185);
        pauseButton.Click += (s, e) => ToggleSync();
        header.Controls.Add(pauseButton);
        // A long headline (the monitor's own message) ends in "…" left of the button, never under it.
        header.Resize += (s, e) =>
        {
            pauseButton.Location = new Point(header.ClientSize.Width - pauseButton.Width - 16, 20);
            headline.Width = Math.Max(100, pauseButton.Left - headline.Left - 12);
        };
        layout.Controls.Add(header, 0, 0);

        var overview = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
        summary = new Label { Location = new Point(14, 7), AutoSize = true, Font = new Font("Segoe UI Semibold", 11.5F), ForeColor = Color.FromArgb(29, 55, 84) };
        activity = new Label { Location = new Point(15, 34), AutoSize = true, ForeColor = Muted };
        overview.Controls.Add(summary);
        overview.Controls.Add(activity);
        layout.Controls.Add(overview, 0, 1);

        tabs = new TabControl { Dock = DockStyle.Fill, Font = new Font("Segoe UI", 10F) };
        var overviewTab = new TabPage("Tổng quan") { BackColor = Color.White };
        overviewLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(5) };
        overviewLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 140));
        overviewLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 104));
        overviewLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        overviewTab.Controls.Add(overviewLayout);
        tabs.TabPages.Add(overviewTab);
        layout.Controls.Add(tabs, 0, 2);

        libraries = new DataGridView {
            Dock = DockStyle.Fill, BackgroundColor = Color.White, BorderStyle = BorderStyle.None,
            ReadOnly = true, MultiSelect = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false,
            RowHeadersVisible = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            ColumnHeadersHeight = 32, RowTemplate = { Height = 32 }, EnableHeadersVisualStyles = false
        };
        libraries.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(230, 237, 245);
        libraries.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(32, 55, 79);
        libraries.DefaultCellStyle.SelectionBackColor = Color.FromArgb(216, 232, 250);
        libraries.DefaultCellStyle.SelectionForeColor = Color.FromArgb(20, 40, 62);
        libraries.Columns.Add("Name", "Thư viện");
        libraries.Columns.Add("Status", "Trạng thái");
        libraries.Columns.Add("Review", "Cần xử lý");
        libraries.Columns.Add("Pending", "Đang chờ");
        libraries.Columns.Add("Tracked", "Đã theo dõi");
        libraries.Columns.Add("Transfer", "Lần chuyển gần nhất");
        libraries.Columns.Add("Checked", "Kiểm tra lúc");
        float[] weights = { 190, 170, 75, 75, 85, 250, 85 };
        for (int i = 0; i < weights.Length; i++) libraries.Columns[i].FillWeight = weights[i];
        foreach (int i in new[] { 2, 3, 4 }) libraries.Columns[i].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        libraries.SelectionChanged += (s, e) => { if (!rebuildingLibraries) ShowSelection(); };
        libraries.CellDoubleClick += (s, e) => { if (e.RowIndex >= 0 && e.ColumnIndex == 3) tabs.SelectedIndex = 1; };
        overviewLayout.Controls.Add(libraries, 0, 0);

        // Below the table: library details on the left, its files awaiting a decision on the right.
        var bottom = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 38));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 62));
        var left = new Panel { Dock = DockStyle.Fill, Padding = new Padding(6) };
        details = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Color.White,
            ScrollBars = ScrollBars.Vertical, Text = "Chọn một thư viện để xem chi tiết." };
        var leftButtons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, FlowDirection = FlowDirection.LeftToRight, WrapContents = false };
        openLocal = new Button { Text = "Mở thư mục", Width = 105, Height = 30, Enabled = false };
        openLocal.Click += (s, e) => { var id = SelectedId(); if (id != null && roots.ContainsKey(id)) OpenFolder(roots[id]); };
        var refresh = new Button { Text = "Làm mới", Width = 85, Height = 30 };
        refresh.Click += (s, e) => RefreshData();
        var syncLog = new Button { Text = "Mở log sync", Width = 105, Height = 30 };
        syncLog.Click += (s, e) => OpenPath(Path.Combine(installPath, "cloud-backup.log"));
        leftButtons.Controls.Add(openLocal); leftButtons.Controls.Add(refresh); leftButtons.Controls.Add(syncLog);
        left.Controls.Add(details);
        left.Controls.Add(leftButtons);
        bottom.Controls.Add(left, 0, 0);
        bottom.Controls.Add(BuildReviewPanel(), 1, 0);
        overviewLayout.Controls.Add(BuildForcedPanel(), 0, 1);
        overviewLayout.Controls.Add(bottom, 0, 2);

        InitializeOperationsTabs(tabs);
        RefreshData();
        staleTimer = new Timer { Interval = 5000 };
        staleTimer.Tick += (s, e) => ShowIfStale();
        staleTimer.Start();
    }

    private static string Value(IDictionary<string, object> row, string key)
    {
        object value;
        return row != null && row.TryGetValue(key, out value) && value != null ? Convert.ToString(value) : "";
    }

    private static int Count(IDictionary<string, object> row, string key)
    {
        int count;
        return int.TryParse(Value(row, key), out count) ? count : 0;
    }

    private static string LabelFor(string status)
    {
        switch (status)
        {
            case "Monitoring": return "Đang theo dõi";
            case "InProgress": return "Đang kiểm tra";
            case "Pending": return "Đang xử lý";
            case "Retrying": return "Đang thử lại";
            case "Scanning": return "Đang quét ban đầu";
            case "BaselineRequired": return "Cần mốc đồng bộ";
            case "NeedsReview": return "Cần xử lý";
            case "Blocked": return "Bị chặn";
            case "ReadVerified_WriteNotVerified": return "Chưa xác minh quyền ghi";
            case "WriteVerified": return "Đã xác minh ghi";
            case "MappingMissing": return "Mất ánh xạ";
            case "Discovered": return "Đã phát hiện";
            case "MappingConflict": return "Xung đột ánh xạ";
            case "SourceUnavailable": return "Không dùng được thư mục nguồn";
            case "MappingUnverified": return "Chưa xác minh ánh xạ";
            default: return string.IsNullOrEmpty(status) ? "Chưa rõ" : "Chưa rõ (" + status + ")";
        }
    }

    // What each library status the supervisor publishes means for the headline. Only a state
    // known to be healthy is good; a status this version does not know is never good.
    private enum Health { Good, Working, Retrying, NeedsWriteCheck, NeedsReview, Broken, Unknown }

    private static Health HealthOf(string status)
    {
        switch (status)
        {
            case "Monitoring": return Health.Good;
            case "InProgress": case "Scanning": case "Pending": case "Discovered": case "WriteVerified": return Health.Working;
            case "Retrying": return Health.Retrying;
            case "ReadVerified_WriteNotVerified": return Health.NeedsWriteCheck;
            case "NeedsReview": return Health.NeedsReview;
            case "Blocked": case "MappingMissing": case "BaselineRequired": case "MappingConflict": case "SourceUnavailable": case "MappingUnverified": return Health.Broken;
            default: return Health.Unknown;
        }
    }

    private static Color StatusColor(string status)
    {
        var health = HealthOf(status);
        return health == Health.Good ? Ok : health == Health.Broken || health == Health.NeedsReview ? Bad : Warn;
    }

    private static string StatusText(IDictionary<string, object> row)
    {
        var status = Value(row, "Status");
        if (status == "InProgress")
        {
            var progress = ParseUtc(Value(row, "LastProgressUtc"));
            if (progress.HasValue && DateTime.UtcNow - progress.Value > TimeSpan.FromMinutes(5))
                return "Chưa có tiến triển · " + StageLabel(Value(row, "Stage"));
            return StageLabel(Value(row, "Stage"));
        }
        bool scanComplete = string.Equals(Value(row, "InitialScanComplete"), "True", StringComparison.OrdinalIgnoreCase);
        // A problem state always wins; scan progress is shown only for healthy, still-scanning libraries.
        if (status == "Scanning" || (!scanComplete && Count(row, "ScanRemainingFolders") > 0 && (status == "Monitoring" || status == "Pending")))
            return "Đang quét · " + Count(row, "ScanFoldersVisited").ToString("N0") + " thư mục";
        return LabelFor(status);
    }

    private static string StageLabel(string stage)
    {
        switch (stage)
        {
            case "ReadingEvents": return "Đang đọc sự kiện thay đổi file";
            case "LoadingState": return "Đang đọc trạng thái";
            case "Connecting": return "Đang kết nối Graph";
            case "CheckingPermission": return "Đang kiểm tra quyền";
            case "Reviewing": return "Đang kiểm tra xung đột";
            case "ScanningLocal": return "Đang kiểm tra file trên máy";
            case "ReadingCloudChanges": return "Đang đọc thay đổi cloud";
            case "PreparingQueue": return "Đang xét hàng đợi";
            case "Transferring": return "Đang đối chiếu / chuyển file";
            case "SavingState": return "Đang lưu kết quả";
            default: return "Đang kiểm tra";
        }
    }

    private static DateTime? ParseUtc(string text)
    {
        DateTime parsed;
        if (DateTime.TryParse(text, null, System.Globalization.DateTimeStyles.RoundtripKind, out parsed)) return parsed.ToUniversalTime();
        return null;
    }

    private static string TransferText(IDictionary<string, object> row)
    {
        int pushed = Count(row, "PushedToday"), pulled = Count(row, "PulledToday");
        var last = ParseUtc(Value(row, "LastTransferUtc"));
        var path = Value(row, "LastTransferPath");
        var leaf = string.IsNullOrEmpty(path) ? "" : path.Substring(path.LastIndexOf('\\') + 1);
        var parts = new List<string>();
        if (pushed > 0 || pulled > 0) parts.Add("↑" + pushed + " ↓" + pulled + " hôm nay");
        if (last.HasValue)
        {
            var local = last.Value.ToLocalTime();
            var arrow = Value(row, "LastTransferAction") == "Pulled" ? "↓ " : "↑ ";
            parts.Add((local.Date == DateTime.Today ? local.ToString("HH:mm") : local.ToString("dd/MM HH:mm")) + " " + arrow + leaf);
        }
        return parts.Count == 0 ? "Chưa có" : string.Join(" · ", parts);
    }

    private string SelectedId()
    {
        return libraries.SelectedRows.Count > 0 ? libraries.SelectedRows[0].Tag as string : null;
    }

    private void ShowSelection()
    {
        try
        {
            var id = SelectedId();
            openLocal.Enabled = id != null && roots.ContainsKey(id) && !string.IsNullOrEmpty(roots[id]);
            if (id == null || !rowData.ContainsKey(id)) { details.Text = "Chọn một thư viện để xem chi tiết."; RefreshReview(); return; }
            var row = rowData[id];
            var lines = new List<string>();
            lines.Add(Value(row, "Name"));
            lines.Add("Máy: " + Value(row, "SourceRoot"));
            lines.Add("Cloud: " + Value(row, "LibraryWebUrl"));
            if (!string.IsNullOrEmpty(Value(row, "Stage"))) lines.Add("Bước xử lý: " + StageLabel(Value(row, "Stage")));
            if (!string.IsNullOrEmpty(Value(row, "CurrentItem"))) lines.Add("File đang xét: " + Value(row, "CurrentItem"));
            var progressUtc = ParseUtc(Value(row, "LastProgressUtc"));
            if (progressUtc.HasValue) lines.Add("Tiến triển gần nhất: " + progressUtc.Value.ToLocalTime().ToString("dd/MM HH:mm:ss"));
            if (Value(row, "Status") == "InProgress" && progressUtc.HasValue && DateTime.UtcNow - progressUtc.Value > TimeSpan.FromMinutes(5))
                lines.Add("Bước này chưa cập nhật hơn 5 phút; chưa thể xác nhận đang tiến triển. Xem log sync.");
            bool scanComplete = string.Equals(Value(row, "InitialScanComplete"), "True", StringComparison.OrdinalIgnoreCase);
            int remaining = Count(row, "ScanRemainingFolders");
            if (scanComplete) lines.Add("Quét ban đầu: hoàn tất.");
            else if (remaining > 0) lines.Add("Quét ban đầu: đã duyệt " + Count(row, "ScanFoldersVisited").ToString("N0") + " thư mục, " +
                Count(row, "ScanEntriesVisited").ToString("N0") + " mục; còn " + remaining.ToString("N0") + " thư mục chờ quét.");
            lines.Add("Đã theo dõi " + Count(row, "FilesTracked").ToString("N0") + " · Đang chờ " + Count(row, "Pending").ToString("N0") +
                " · Cần xử lý " + Count(row, "ReviewRequired").ToString("N0"));
            lines.Add("Lần chuyển gần nhất: " + TransferText(row));
            int waitingForOneDrive = Count(row, "WaitingForOneDrive");
            if (waitingForOneDrive > 0) lines.Add("Đang chờ OneDrive tự đồng bộ: " + waitingForOneDrive.ToString("N0") + " file (tool chỉ ra tay nếu OneDrive bỏ sót).");
            object stuckRaw;
            var stuckList = row.TryGetValue("StuckFiles", out stuckRaw) ? stuckRaw as IEnumerable : null;
            if (stuckList != null && !(stuckRaw is string))
            {
                var stuckLines = new List<string>();
                foreach (object entry in stuckList)
                {
                    var stuck = entry as IDictionary<string, object>;
                    if (stuck == null) continue;
                    stuckLines.Add("  • " + Value(stuck, "Path") + " — " + Value(stuck, "Reason") + " (" + Value(stuck, "MinutesUnsynced") + " phút)");
                }
                if (stuckLines.Count > 0) { lines.Add(""); lines.Add("OneDrive chưa đồng bộ được lâu nhất:"); lines.AddRange(stuckLines); }
            }
            var error = Value(row, "Error");
            if (!string.IsNullOrEmpty(error))
            {
                var shown = error.Length > 300 ? error.Substring(0, 300).TrimEnd() + "… (xem Mở log sync)" : error;
                lines.Add("");
                lines.Add("Lỗi chu kỳ gần nhất: " + shown);
            }
            details.Text = string.Join(Environment.NewLine, lines);
            RefreshReview();
        }
        catch (Exception ex) { details.Text = "Không đọc được chi tiết: " + ex.Message; }
    }

    // Everything that touches the disk or WMI runs on one background task; only its result is
    // applied on the UI thread. A refresh asked for while one runs is done once afterwards.
    private bool refreshRunning, refreshAgain;
    private IDictionary<string, object> lastMonitor;
    private int statusReadFailures;
    // A refresh stuck behind a hung probe or disk must not leave the last (green) headline up.
    // Not readonly: the test lowers it.
    private static TimeSpan StaleAfter = TimeSpan.FromSeconds(60);
    private DateTime refreshedUtc = DateTime.UtcNow;
    private Timer staleTimer;

    public void RefreshData()
    {
        if (IsDisposed) return;
        if (refreshRunning) { refreshAgain = true; return; }
        refreshRunning = true;
        var request = NewSnapshot();
        OffUi(() => Collect(request), TaskCreationOptions.LongRunning).ContinueWith(t =>
        {
            refreshRunning = false;
            if (IsDisposed) return;
            if (t.IsFaulted) { SetHeadline("Không đọc được trạng thái thư viện", HeadAttention); activity.Text = t.Exception.GetBaseException().Message; }
            else { refreshedUtc = DateTime.UtcNow; Apply(t.Result); }
            if (refreshAgain) { refreshAgain = false; RefreshData(); }
        }, ui);
    }

    private void ShowIfStale()
    {
        var age = DateTime.UtcNow - refreshedUtc;
        if (IsDisposed || age <= StaleAfter) return;
        SetHeadline("Dữ liệu đã cũ — chưa làm mới được trong " + (int)age.TotalSeconds + " giây", HeadAttention);
    }

    // Synchronous refresh, for the --dashboard-smoke check only.
    internal void RefreshNow()
    {
        var s = Collect(NewSnapshot());
        refreshedUtc = DateTime.UtcNow;
        Apply(s);
    }

    private void Apply(Snapshot s)
    {
        lastSnapshot = s;
        try
        {
            DataLoadSucceeded = false;
            bool running = s.MonitorRunning, syncing = s.SupervisorRunning;
            // Pausing only writes the stop file, so it never needs the process probe: after a failed
            // probe the button offers the action the stop file alone decides.
            pauseButton.Text = s.StopKind != null && syncing ? "Sẽ dừng sau chu kỳ hiện tại" : s.StopKind == null && (syncing || s.ProcessesUnknown) ? "Tạm dừng đồng bộ" : "Tiếp tục đồng bộ";
            LoadStateIfShown(s, Count(LibraryRow(s.Status, s.StateId), "ReviewRequired"));
            var forced = ShowForced(s);
            // The monitor's state.json: a half-written file keeps the last good one; older than
            // 5 minutes it says nothing about now.
            if (!s.MonitorExists) lastMonitor = null; else if (s.Monitor != null) lastMonitor = s.Monitor;
            var monitorAge = s.NowUtc - s.MonitorWriteUtc;
            bool monitorStale = s.MonitorExists && monitorAge > TimeSpan.FromMinutes(5); // also when it was never readable
            var critical = lastMonitor != null && !monitorStale ? MonitorIssue(lastMonitor, "Critical") : null;
            var warning = lastMonitor != null && !monitorStale ? MonitorIssue(lastMonitor, "Warning") : null;
            if (critical != null) critical = "Monitor báo lỗi: " + critical;
            if (s.StatusOversize != null)
            {
                // Never parsed: keep the last rows and say why they are not updating.
                SetHeadline(critical ?? s.StatusOversize, critical != null ? HeadBad : HeadAttention);
                RefreshVisibleTab();
                return;
            }
            if (s.Status == null && s.StatusExists)
            {
                // A torn read while the supervisor writes keeps the last rows. A file that stays
                // unreadable, or stops changing, must not keep the last (green) headline.
                statusReadFailures++;
                var unreadAge = s.NowUtc - s.StatusWriteUtc;
                if (critical != null) SetHeadline(critical, HeadBad);
                else if (statusReadFailures >= 3) SetHeadline("Không đọc được status.json (" + statusReadFailures + " lần liên tiếp) — xem log sync", HeadAttention);
                else if (unreadAge > TimeSpan.FromMinutes(15)) SetHeadline("Đồng bộ chậm, chưa cập nhật " + (int)unreadAge.TotalMinutes + " phút", HeadAttention);
                return;
            }
            statusReadFailures = 0;
            object rawLibraries = null;
            if (s.Status == null || !s.Status.TryGetValue("Libraries", out rawLibraries))
            {
                SetHeadline(critical ?? (s.ProcessesUnknown ? UnknownProcesses : !syncing ? "Đồng bộ chưa chạy" : "Đang chờ kết quả kiểm tra đầu tiên…"), critical != null ? HeadBad : HeadAttention);
                summary.Text = "Chưa có dữ liệu thư viện";
                activity.Text = "Kiểm tra đăng nhập cloud trong tab Cài đặt.";
                libraries.Rows.Clear();
                return;
            }
            // A string, a number or an object where the list should be is a damaged or newer file.
            var items = rawLibraries as IList;
            var selected = SelectedId();
            rebuildingLibraries = true;
            roots.Clear(); urls.Clear(); rowData.Clear();
            libraries.Rows.Clear();
            int total = 0, pending = 0, review = 0, pushedToday = 0, pulledToday = 0, staleProgress = 0, unknown = items == null ? 1 : 0;
            var health = new Dictionary<Health, int>();
            foreach (Health h in Enum.GetValues(typeof(Health))) health[h] = 0;
            foreach (object item in items ?? new object[0])
            {
                var row = item as IDictionary<string, object>;
                if (row == null) { unknown++; continue; }
                var id = Value(row, "Id");
                var state = Value(row, "Status");
                var checkedUtc = ParseUtc(Value(row, "CheckedUtc"));
                if (state == "InProgress")
                {
                    var progress = ParseUtc(Value(row, "LastProgressUtc"));
                    if (progress.HasValue && s.NowUtc - progress.Value > TimeSpan.FromMinutes(5)) staleProgress++;
                }
                // Only the library whose state.json was read this refresh gets the up-to-date count.
                bool hasState = s.State != null && string.Equals(id, s.StateId, StringComparison.Ordinal);
                int reviewCount = hasState ? EffectiveReviewCount(s.State, s.Ignored, Count(row, "ReviewRequired")) : Count(row, "ReviewRequired");
                if (reviewCount == 0 && state == "NeedsReview") state = "Pending"; // resolved since the last cycle
                row["ReviewRequired"] = reviewCount;
                row["Status"] = state;
                var index = libraries.Rows.Add(Value(row, "Name"), StatusText(row), reviewCount.ToString("N0"),
                    Count(row, "Pending").ToString("N0"), Count(row, "FilesTracked").ToString("N0"), TransferText(row),
                    checkedUtc.HasValue ? checkedUtc.Value.ToLocalTime().ToString("HH:mm:ss") : "—");
                var gridRow = libraries.Rows[index];
                gridRow.Tag = id;
                gridRow.Cells[1].Style.ForeColor = reviewCount > 0 && state == "Monitoring" ? Warn : StatusColor(state);
                gridRow.Cells[1].Style.Font = statusFont;
                if (reviewCount > 0) { gridRow.Cells[2].Style.ForeColor = Bad; gridRow.Cells[2].Style.Font = statusFont; }
                if (checkedUtc.HasValue && s.NowUtc - checkedUtc.Value > TimeSpan.FromMinutes(5)) gridRow.Cells[6].Style.ForeColor = Warn;
                roots[id] = Value(row, "SourceRoot");
                urls[id] = Value(row, "LibraryWebUrl");
                rowData[id] = row;
                total++;
                health[HealthOf(state)]++;
                pending += Count(row, "Pending");
                review += reviewCount;
                pushedToday += Count(row, "PushedToday");
                pulledToday += Count(row, "PulledToday");
            }
            // Size the table to its rows so the details and review panel get the rest of the space.
            overviewLayout.RowStyles[0].Height = Math.Min(libraries.ColumnHeadersHeight + Math.Max(1, total) * libraries.RowTemplate.Height + 6, 300);
            var age = s.NowUtc - s.StatusWriteUtc;
            string forcedStatus = Value(forced, "Status");
            bool forcedActive = ForcedRunActive(forced, s.NowUtc);
            // Green only when every library is in a known healthy state and nothing else is wrong.
            // A long cycle alone is not a fault; a stopped or paused supervisor, silence, a
            // library that cannot sync, an unknown state, a failed or missed forced sync, and
            // what the monitor reports (OneDrive stopped, signed out, stalled) are.
            if (critical != null) SetHeadline(critical, HeadBad);
            else if (s.ProcessesUnknown) SetHeadline(UnknownProcesses, HeadAttention);
            else if (s.StopKind != null && syncing) SetHeadline("Sẽ dừng đồng bộ sau chu kỳ hiện tại", HeadAttention);
            else if (!syncing && s.StopKind == "interactive") SetHeadline("Đồng bộ tạm dừng trong lúc xử lý file thủ công", HeadAttention);
            else if (!syncing && s.StopKind != null) SetHeadline("Đồng bộ đang tạm dừng", HeadAttention);
            else if (!syncing) SetHeadline("Đồng bộ đã dừng — bấm Tiếp tục đồng bộ", HeadBad);
            else if (staleProgress > 0) SetHeadline(staleProgress + " thư viện chưa có tiến triển hơn 5 phút — xem bước xử lý bên dưới", HeadAttention);
            else if (age > TimeSpan.FromMinutes(15)) SetHeadline("Đồng bộ chậm, chưa cập nhật " + (int)age.TotalMinutes + " phút", HeadAttention);
            else if (health[Health.Broken] > 0) SetHeadline(health[Health.Broken] + " thư viện chưa đồng bộ được — xem lỗi bên dưới", HeadBad);
            else if (unknown > 0 || health[Health.Unknown] > 0) SetHeadline("Chưa rõ trạng thái " + (unknown + health[Health.Unknown]) + " thư viện — xem bảng bên dưới", HeadAttention);
            else if (total == 0) SetHeadline("Chưa có thư viện nào được đồng bộ", HeadAttention);
            else if (forcedStatus == "Running" && !forcedActive) SetHeadline("Đồng bộ ép buộc mất tín hiệu — xem mục Đồng bộ ép buộc", HeadBad);
            else if (forced != null && forcedStatus != "Running" && forcedStatus != "Completed")
                SetHeadline("Đồng bộ ép buộc gần nhất " + (forcedStatus == "Failed" ? "thất bại" : forcedStatus == "Incomplete" ? "chưa hoàn tất" : "chưa rõ kết quả") + " — xem mục Đồng bộ ép buộc", HeadAttention);
            else if (forcedScheduleLate) SetHeadline("Đồng bộ ép buộc hôm nay chưa chạy đúng lịch — xem mục Đồng bộ ép buộc", HeadAttention);
            else if (health[Health.NeedsWriteCheck] > 0) SetHeadline(health[Health.NeedsWriteCheck] + " thư viện cần kiểm tra quyền ghi — Cài đặt → Kiểm tra quyền ghi", HeadAttention);
            else if (health[Health.Retrying] > 0) SetHeadline(health[Health.Retrying] + " thư viện đang thử lại file lỗi — xem log sync", HeadAttention);
            else if (forcedActive) SetHeadline("Đang đồng bộ ép buộc · " + TranslateOrUnknown(StageNames, Value(forced, "Stage")), HeadInfo);
            else if (health[Health.Working] > 0) SetHeadline("Đang kiểm tra / xử lý " + health[Health.Working] + " thư viện — chưa hoàn tất chu kỳ", HeadInfo);
            else if (review > 0) SetHeadline(review + " file cần bạn quyết định", HeadAttention);
            else if (running && monitorStale) SetHeadline("Monitor chưa cập nhật trạng thái " + (int)monitorAge.TotalMinutes + " phút — xem log monitor", HeadAttention);
            else if (warning != null) SetHeadline("Monitor cảnh báo: " + warning, HeadAttention);
            else if (pending > 0) SetHeadline("Đang xử lý " + pending.ToString("N0") + " file", HeadInfo);
            else if (!running) SetHeadline("Đồng bộ ổn · Monitor cảnh báo chưa chạy", HeadAttention);
            else SetHeadline("Mọi thứ đã đồng bộ", HeadGood);
            summary.Text = total + " thư viện  ·  " + review + " file cần xử lý  ·  " + pending.ToString("N0") + " đang chờ  ·  ↑" + pushedToday + " ↓" + pulledToday + " hôm nay";
            activity.Text = "Monitor: " + (s.ProcessesUnknown ? "chưa rõ" : running ? "đang chạy" : "đã dừng") +
                "  ·  Đồng bộ: " + (s.ProcessesUnknown ? "chưa rõ" : syncing ? "đang chạy" : s.StopKind != null ? "tạm dừng" : "đã dừng") +
                "  ·  Email IT: " + (s.EmailEnabled ? "bật" : "tắt") + "  ·  Cập nhật lúc " + s.StatusWriteUtc.ToLocalTime().ToString("HH:mm:ss");
            libraries.ClearSelection();
            foreach (DataGridViewRow row in libraries.Rows)
                if (string.Equals(row.Tag as string, selected, StringComparison.Ordinal)) { row.Selected = true; break; }
            if (libraries.SelectedRows.Count == 0 && libraries.Rows.Count > 0) libraries.Rows[0].Selected = true;
            rebuildingLibraries = false;
            ShowSelection();
            RefreshVisibleTab();
            DataLoadSucceeded = total > 0;
        }
        catch (Exception ex)
        {
            SetHeadline("Không đọc được trạng thái thư viện", HeadAttention);
            activity.Text = ex.Message;
        }
        finally { rebuildingLibraries = false; }
    }

    // The first issue of this severity in the monitor's state.json (its own English text), or null.
    private static string MonitorIssue(IDictionary<string, object> monitor, string severity)
    {
        object raw;
        var issues = monitor.TryGetValue("Issues", out raw) ? raw as IList : null;
        var messages = new List<string>();
        foreach (object entry in issues ?? new object[0])
        {
            var issue = entry as IDictionary<string, object>;
            if (issue != null && Value(issue, "Severity") == severity)
                messages.Add(Value(issue, "Message").Trim().Length > 0 ? Value(issue, "Message").Trim() : Value(issue, "Code"));
        }
        if (messages.Count == 0) return null;
        var first = messages[0].Length > 110 ? messages[0].Substring(0, 110).TrimEnd() + "…" : messages[0];
        return messages.Count == 1 ? first : first + " (+" + (messages.Count - 1) + " vấn đề khác)";
    }

    private const string UnknownProcesses = "Chưa rõ monitor và đồng bộ có đang chạy không — không kiểm tra được tiến trình";

    private void SetHeadline(string text, Color color)
    {
        headline.Text = text;
        headline.ForeColor = color;
    }

    // For the install folder and its logs (local disk). Library files go through OpenLibraryFile.
    private void OpenPath(string path)
    {
        if (File.Exists(path)) RevealFile(path); else OpenFolder(path);
    }

    // Only an existing folder is opened. A missing one, or a file where the folder was (an
    // engineer can replace "Drawings" with "Drawings.cmd" on the share), is refused: handing
    // that path to the shell would run it.
    private void OpenFolder(string path)
    {
        var start = FolderOpener(path);
        if (start == null) { Tell("Không mở được: đây không phải thư mục có trên máy này.\n" + path, AppTitle, MessageBoxIcon.Warning); return; }
        try { using (Process.Start(start)) { } }
        catch (Exception ex) { Tell(ex.Message, AppTitle, MessageBoxIcon.Error); }
    }

    private static string ExplorerPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe"); } }

    // explorer.exe with the quoted folder as its argument, or null when the path is not an
    // existing directory. Never a shell-execute of the path itself.
    internal static ProcessStartInfo FolderOpener(string path)
    {
        if (string.IsNullOrEmpty(path) || path.IndexOf('"') >= 0) return null;
        bool exists = Directory.Exists(path) || (path.Length >= 248 && Directory.Exists(ToExtendedLocalPath(path)));
        return exists ? new ProcessStartInfo(ExplorerPath, (char)34 + path + (char)34) { UseShellExecute = false } : null;
    }

    internal static ProcessStartInfo FileRevealer(string path)
    {
        return new ProcessStartInfo(ExplorerPath, "/select," + (char)34 + path + (char)34) { UseShellExecute = false };
    }

    // Never shell-execute a synced file: reveal it in Explorer instead of running it.
    private static void RevealFile(string path)
    {
        try { using (Process.Start(FileRevealer(path))) { } }
        catch (Exception ex) { MessageBox.Show(ex.Message, "OneDrive Sync Monitor", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) { if (staleTimer != null) staleTimer.Dispose(); statusFont.Dispose(); logoImage.Dispose(); }
        base.Dispose(disposing);
    }
}

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        if (args.Length > 0 && args[0] == "--dashboard-smoke")
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            var root = args.Length > 1 ? args[1] : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OneDriveSyncMonitor");
            using (var form = new DashboardForm(root, () => true, () => true, () => false, () => {}))
            {
                form.RefreshNow();
                Environment.ExitCode = form.DataLoadSucceeded && form.LibraryCount > 0 ? 0 : 2;
            }
            return;
        }
        bool showDashboard = args.Any(a => string.Equals(a, "--dashboard", StringComparison.OrdinalIgnoreCase));
        bool created;
        using (var mutex = new System.Threading.Mutex(true, "OneDriveSyncMonitorTray-CurrentUser", out created))
        {
            if (!created)
            {
                // Already running (e.g. started at logon): ask that instance to open its dashboard.
                if (showDashboard)
                {
                    try { using (var show = System.Threading.EventWaitHandle.OpenExisting(TrayApplicationContext.ShowEventName)) show.Set(); }
                    catch (System.Threading.WaitHandleCannotBeOpenedException) { }
                }
                return;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new TrayApplicationContext(showDashboard));
        }
    }
}
