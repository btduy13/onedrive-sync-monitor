using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

internal sealed partial class DashboardForm
{
    private const string AppTitle = "OneDrive Sync Monitor";

    // Review panel (Tổng quan, right side): files that need the user's decision.
    private Label reviewTitle;
    private DataGridView reviewGrid;
    private Label compareText;
    private Button keepBothButton, keepLocalButton, keepCloudButton, ignoreButton, cloudInfoButton, openReviewLocal;
    private string reviewLibraryId;
    private bool reviewRestoring, reviewBusy;
    // What the review grid shows now (title and rows), to skip rebuilding an unchanged list.
    private string reviewShownKey;
    private const int ReviewRowLimit = 1000;
    // Test hooks: replace the helper call, the "is sync enabled" probe, and the dialogs.
    private Func<string, string, string> reviewRequest = null;
    private Func<bool> syncEnabledProbe = null;
    private Func<string, bool> askHook = null;
    private Action<string> tellHook = null;
    private int reviewTimeoutMs = 30 * 60 * 1000;
    private readonly Dictionary<string, string> cloudInfo = new Dictionary<string, string>();
    // Local file facts looked up off the UI thread ("libraryId|path"; null value: not on this machine).
    private readonly Dictionary<string, FileInfo> localInfo = new Dictionary<string, FileInfo>();
    private readonly HashSet<string> localLookups = new HashSet<string>();
    // Files with a helper still running ("libraryId|path"). Static so a dashboard reopened
    // while a batch or a PowerShell window is still working cannot submit the same file again.
    private static readonly HashSet<string> inFlightReviews = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private static readonly List<Process> visibleHelpers = new List<Process>();
    // Hidden helper actions still running (guarded by inFlightReviews), and which actions they are.
    private static int runningActions;
    private readonly HashSet<string> pendingActions = new HashSet<string>();

    // Forced sync and update panel (Tổng quan, under the library table).
    private Label forcedTitle, forcedDetail, forcedLibraries, forcedNext, updateLine;
    private FlowLayoutPanel forcedText;
    private Button forceNowButton, updateNowButton;
    private IDictionary<string, object> lastForced, lastUpdate;
    private bool forcedScheduleLate;
    private readonly ToolTip forcedTips = new ToolTip { AutoPopDelay = 30000 };

    // Queue tab.
    private TabPage queueTab, logTab, settingsTab;
    private DataGridView queueGrid;
    private Label queueSummary, queueLocal;
    private TextBox queueSearch;
    private Timer queueSearchDelay;
    private string selectedPendingPath, queueLibraryId;

    // Settings tab. Inputs are filled when the tab is entered and after a save, never under
    // the operator's unsaved edits.
    private Label configSummary;
    private TextBox machineLabel;
    private TextBox webhookInput;
    private Button emailButton, updateButton, recoveryButton, stallRestartButton;
    private Label ignoredTitle;
    private ListBox ignoredList;
    private Label versionLabel;
    private NumericUpDown handoffMinutes, transferThreads, endOfDayHour;
    private TextBox excludedPatterns, endOfDayExtensions, priorityExtensions;
    private CheckBox forcedEnabledBox;
    private TextBox forcedTimeBox;
    private bool loadSettingsInputs = true;
    // Buttons that write config.json from what the tab shows: off while config.json cannot be read.
    private readonly List<Button> configWriters = new List<Button>();
    private const string DefaultExcluded = "*.dwl, *.dwl2, *.lck, ~$*, *.tmp, Thumbs.db, *.nwc";
    private const string DefaultEndOfDay = ".bak, .sv$, .mdf, .ldf";
    private const string DefaultPriority = ".dwg, .dwt, .dxf, .dws, .rvt, .rfa, .rte, .nwd, .nwf, .ifc, .dgn, .step, .stp, .sldprt, .sldasm, .xlsx, .xlsm, .xls, .docx, .doc, .pdf, .pptx";

    // Log tab.
    private TextBox logText;
    private ComboBox logSource;
    private CheckBox errorsOnly;

    private Snapshot lastSnapshot;

    // The selected library's state.json, parsed on its own task (it can be 100+ MB and take
    // seconds), only while a tab shows it, and dropped when none does. Touched on the UI thread only.
    private sealed class StateEntry
    {
        public string Id, Warning;
        public DateTime Stamp, LoadedUtc;
        public IDictionary<string, object> State;
    }
    private StateEntry stateEntry;
    private bool stateLoading, stateReload;
    // A changed state.json is parsed again at most this often (tests lower it).
    private static TimeSpan StateReparseInterval = TimeSpan.FromMinutes(2);

    // Everything one refresh shows, read off the UI thread.
    private sealed class Snapshot
    {
        // Asked for on the UI thread.
        public string SelectedId, LogPath;
        public TabPage Tab;
        public bool ErrorsOnly;
        // Read in the background.
        public DateTime NowUtc, StatusWriteUtc, StateStamp, MonitorWriteUtc;
        public bool MonitorRunning, SupervisorRunning, EmailEnabled, StatusExists, ForcedExists, UpdateExists, ForcedRequested, UpdateRequested, MonitorExists;
        // The process probe failed: running and syncing are unknown, not false.
        public bool ProcessesUnknown;
        public string StatusOversize, StopKind, StateId, Version, LogError, ForcedHandledSlot;
        public IDictionary<string, object> Status, Config, Forced, Update, Monitor;
        public HashSet<string> Ignored = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public string[] LogLines;
        // From stateEntry, on the UI thread.
        public IDictionary<string, object> State;
        public string StateWarning;
        public bool StateKnown, StateLoading;
    }

    private static Button ActionButton(string title, EventHandler handler, int width = 145)
    {
        var button = new Button { Text = title, Width = width, Height = 31, Margin = new Padding(4) };
        button.Click += handler;
        return button;
    }

    private static FlowLayoutPanel ActionRow()
    {
        return new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, AutoScroll = true };
    }

    private static Label SectionTitle(string text)
    {
        return new Label { Text = text, Width = 900, Height = 30, Padding = new Padding(0, 10, 0, 0), Font = new Font("Segoe UI", 10F, FontStyle.Bold), ForeColor = Color.FromArgb(29, 55, 84) };
    }

    private static Label Note(string text, int height = 24)
    {
        return new Label { Text = text, Width = 900, Height = height, ForeColor = Color.FromArgb(75, 91, 109) };
    }

    private static DataGridView NewGrid()
    {
        var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, MultiSelect = false,
            AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false, RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            BackgroundColor = Color.White, BorderStyle = BorderStyle.None, EnableHeadersVisualStyles = false };
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(240, 244, 249);
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(216, 232, 250);
        grid.DefaultCellStyle.SelectionForeColor = Color.FromArgb(20, 40, 62);
        return grid;
    }

    private bool Ask(string text, string title, MessageBoxIcon icon, bool defaultYes)
    {
        if (askHook != null) return askHook(text);
        return MessageBox.Show(text, title, MessageBoxButtons.YesNo, icon, defaultYes ? MessageBoxDefaultButton.Button1 : MessageBoxDefaultButton.Button2) == DialogResult.Yes;
    }

    private void Tell(string text, string title = AppTitle, MessageBoxIcon icon = MessageBoxIcon.Information)
    {
        if (tellHook != null) { tellHook(text); return; }
        MessageBox.Show(text, title, MessageBoxButtons.OK, icon);
    }

    private Control BuildReviewPanel()
    {
        var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(6) };
        reviewTitle = new Label { Dock = DockStyle.Top, Height = 24, Font = new Font("Segoe UI", 9.5F, FontStyle.Bold), ForeColor = Color.FromArgb(29, 55, 84), Text = "File cần xử lý" };
        reviewGrid = NewGrid();
        reviewGrid.MultiSelect = true;
        reviewGrid.Columns.Add("File", "File");
        reviewGrid.Columns.Add("Folder", "Thư mục");
        reviewGrid.Columns.Add("Reason", "Lý do");
        reviewGrid.Columns[0].FillWeight = 150; reviewGrid.Columns[1].FillWeight = 150; reviewGrid.Columns[2].FillWeight = 230;
        reviewGrid.SelectionChanged += (s, e) => { if (!reviewRestoring) ShowComparison(); };
        compareText = new Label { Dock = DockStyle.Bottom, Height = 46, ForeColor = Color.FromArgb(32, 55, 79), Padding = new Padding(0, 4, 0, 0) };
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 76, FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
        keepBothButton = ActionButton("Giữ cả hai", (s, e) => ResolveSelected("ResolveBoth"), 110);
        keepBothButton.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        keepLocalButton = ActionButton("Giữ bản máy", (s, e) => ResolveSelected("ResolveLocal"), 110);
        keepCloudButton = ActionButton("Giữ bản cloud", (s, e) => ResolveSelected("ResolveCloud"), 115);
        ignoreButton = ActionButton("Bỏ qua file", (s, e) => IgnoreSelected(), 100);
        cloudInfoButton = ActionButton("Xem bản cloud", (s, e) => FetchCloudInfo(), 115);
        openReviewLocal = ActionButton("Mở trên máy", (s, e) => OpenLibraryFile(reviewLibraryId, SelectedReviewPaths().FirstOrDefault()), 105);
        foreach (var b in new[] { keepBothButton, keepLocalButton, keepCloudButton, ignoreButton, cloudInfoButton, openReviewLocal }) buttons.Controls.Add(b);
        panel.Controls.Add(reviewGrid);
        panel.Controls.Add(reviewTitle);
        panel.Controls.Add(compareText);
        panel.Controls.Add(buttons);
        ShowComparison();
        return panel;
    }

    // ---- Forced sync and update panel ------------------------------------------------

    private Control BuildForcedPanel()
    {
        var panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, BackColor = Color.FromArgb(246, 248, 251), Padding = new Padding(8, 4, 8, 4) };
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 196));
        forcedText = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true };
        forcedTitle = PanelLabel(true);
        forcedDetail = PanelLabel(false);
        forcedLibraries = PanelLabel(false);
        forcedNext = PanelLabel(false);
        updateLine = PanelLabel(false);
        foreach (var label in new[] { forcedTitle, forcedDetail, forcedLibraries, forcedNext, updateLine }) forcedText.Controls.Add(label);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false };
        forceNowButton = ActionButton("Đồng bộ ép buộc ngay", (s, e) => ForceSyncNow(), 180);
        updateNowButton = ActionButton("Cập nhật ngay", (s, e) => UpdateNow(), 180);
        forceNowButton.Enabled = updateNowButton.Enabled = false;
        buttons.Controls.Add(forceNowButton);
        buttons.Controls.Add(updateNowButton);
        panel.Controls.Add(forcedText, 0, 0);
        panel.Controls.Add(buttons, 1, 0);
        return panel;
    }

    private static Label PanelLabel(bool bold)
    {
        return new Label { AutoSize = true, Margin = new Padding(0, 1, 0, 1), Font = new Font("Segoe UI", bold ? 9.5F : 9F, bold ? FontStyle.Bold : FontStyle.Regular) };
    }

    private static void SetLine(Label label, string text, Color color)
    {
        label.Text = text;
        label.ForeColor = color;
        label.Visible = text.Length > 0;
    }

    // Vietnamese names for the values of forced-sync.json and update-status.json. A value this
    // version does not know (a newer writer, a damaged file) shows as "Chưa rõ" in amber.
    private const string Unknown = "Chưa rõ";
    private static readonly Dictionary<string, string> ForcedStatusNames = new Dictionary<string, string> {
        { "Running", "Đang chạy" }, { "Completed", "Hoàn tất" }, { "Incomplete", "Chưa hoàn tất" }, { "Failed", "Thất bại" } };
    private static readonly Dictionary<string, string> TriggerNames = new Dictionary<string, string> {
        { "Schedule", "Theo lịch" }, { "Manual", "Chạy tay" } };
    private static readonly Dictionary<string, string> StageNames = new Dictionary<string, string> {
        { "CloudChanges", "Đọc thay đổi trên cloud" }, { "LocalSweep", "Quét file trên máy" }, { "Transfers", "Đối chiếu và chuyển file" }, { "Settle", "Chờ OneDrive áp dụng nốt thay đổi" }, { "Done", "Đã xong" } };
    private static readonly Dictionary<string, string> ForcedLibraryNames = new Dictionary<string, string> {
        { "Completed", "Hoàn tất" }, { "Incomplete", "Chưa xong" }, { "Blocked", "Bị chặn" }, { "Skipped", "Bỏ qua" } };
    private static readonly Dictionary<string, string> UpdateResultNames = new Dictionary<string, string> {
        { "UpToDate", "Đã là bản mới nhất" }, { "Updating", "Đang cập nhật" }, { "Updated", "Đã cập nhật" }, { "Deferred", "Tạm hoãn" }, { "Failed", "Thất bại" } };

    private static string Translate(Dictionary<string, string> names, string value, ref bool unknown)
    {
        string text;
        if (value != null && names.TryGetValue(value, out text)) return text;
        unknown = true;
        return Unknown;
    }

    private static string TranslateOrUnknown(Dictionary<string, string> names, string value)
    {
        bool unknown = false;
        return Translate(names, value, ref unknown);
    }

    private static string Number(IDictionary<string, object> row, string key, ref bool unknown)
    {
        long number;
        if (long.TryParse(Value(row, key), NumberStyles.Integer, CultureInfo.InvariantCulture, out number)) return number.ToString("N0");
        unknown = true;
        return Unknown;
    }

    private static string LocalTime(string utc, ref bool unknown)
    {
        var parsed = ParseUtc(utc);
        if (parsed.HasValue) return parsed.Value.ToLocalTime().ToString("dd/MM HH:mm");
        unknown = true;
        return Unknown;
    }

    // DueLocal is already Vietnam local time: shown as written, never converted.
    private static string DueText(string due, ref bool unknown)
    {
        DateTime parsed;
        if (DateTime.TryParseExact(due, new[] { "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm" },
            CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed)) return parsed.ToString("yyyy-MM-dd HH:mm");
        unknown = true;
        return Unknown;
    }

    private static string Shorten(string text, int length)
    {
        return text.Length > length ? text.Substring(0, length).TrimEnd() + "…" : text;
    }

    // Same test as the helper and the monitor: Running, a heartbeat under 5 minutes old and a
    // deadline not yet passed. A Running record that fails it has lost its supervisor.
    private static bool ForcedRunActive(IDictionary<string, object> run, DateTime nowUtc)
    {
        if (run == null || Value(run, "Status") != "Running") return false;
        var heartbeat = ParseUtc(Value(run, "HeartbeatUtc"));
        var deadline = ParseUtc(Value(run, "DeadlineUtc"));
        if (!heartbeat.HasValue || nowUtc - heartbeat.Value > TimeSpan.FromMinutes(5)) return false;
        return !deadline.HasValue || deadline.Value > nowUtc;
    }

    private static bool UpdateInProgress(IDictionary<string, object> update, DateTime nowUtc)
    {
        if (update == null || Value(update, "Result") != "Updating") return false;
        var attempt = ParseUtc(Value(update, "AttemptUtc"));
        return attempt.HasValue && nowUtc - attempt.Value < TimeSpan.FromMinutes(15);
    }

    // The next daily run from ForcedSyncEnabled, ForcedSyncTime and ForcedSyncTimeZone: due from
    // that time each day until one run finishes that day. The supervisor starts it only within
    // ForcedSyncCatchUpHours of the due time; after that the day is missed. handledSlot is
    // forced-sync-schedule.json's LastScheduledRunId (yyyyMMdd-HHmm of the day's due time).
    private static string NextForcedText(IDictionary<string, object> config, IDictionary<string, object> run, string handledSlot, DateTime nowUtc, out bool warn)
    {
        warn = true;
        object raw = null;
        if (config != null && config.TryGetValue("ForcedSyncEnabled", out raw) && raw != null && !(raw is bool)) return "Lần tới: " + Unknown;
        if (ForcedScheduleOff(config)) return "Lịch đồng bộ ép buộc hằng ngày: đang tắt";
        var timeText = config != null && config.ContainsKey("ForcedSyncTime") ? Value(config, "ForcedSyncTime") : "05:00";
        var zoneId = config != null && config.ContainsKey("ForcedSyncTimeZone") ? Value(config, "ForcedSyncTimeZone") : "SE Asia Standard Time";
        if (!Regex.IsMatch(timeText, @"^([01]\d|2[0-3]):[0-5]\d$")) return "Lần tới: " + Unknown + " (giờ chạy không hợp lệ)";
        TimeZoneInfo zone;
        try { zone = TimeZoneInfo.FindSystemTimeZoneById(zoneId); }
        catch (Exception) { return "Lần tới: " + Unknown + " (múi giờ không hợp lệ)"; }
        var now = TimeZoneInfo.ConvertTimeFromUtc(nowUtc, zone);
        var due = now.Date + TimeSpan.ParseExact(timeText, @"hh\:mm", CultureInfo.InvariantCulture);
        var finished = ParseUtc(Value(run, "FinishedUtc"));
        bool doneToday = finished.HasValue && Value(run, "Status") != "Running" && TimeZoneInfo.ConvertTimeFromUtc(finished.Value, zone) >= due;
        // A run not started within ForcedSyncCatchUpHours is not started that day (engineers are working).
        int catchUp;
        if (!int.TryParse(Value(config, "ForcedSyncCatchUpHours"), NumberStyles.Integer, CultureInfo.InvariantCulture, out catchUp)) catchUp = 3;
        catchUp = Math.Min(12, Math.Max(0, catchUp));
        var daily = " (hằng ngày lúc " + timeText + ")";
        var tomorrow = " · Lần tới: " + due.AddDays(1).ToString("dd/MM HH:mm") + daily;
        warn = false;
        if (now < due) return "Lần tới: " + due.ToString("dd/MM HH:mm") + daily;
        if (doneToday || ForcedRunActive(run, nowUtc)) return "Lần tới: " + due.AddDays(1).ToString("dd/MM HH:mm") + daily;
        // The supervisor's first start after the due time marks the day handled without a run.
        if (handledSlot == due.ToString("yyyyMMdd-HHmm", CultureInfo.InvariantCulture) && Value(run, "Status") != "Running")
            return "Hôm nay không chạy theo lịch (supervisor khởi động lần đầu sau giờ chạy)" + tomorrow;
        warn = true;
        var lastStart = due.AddHours(catchUp);
        if (now < lastStart) return "Đến hạn lúc " + timeText + " hôm nay, chưa chạy — supervisor phải bắt đầu trước " + lastStart.ToString("HH:mm") + ", nếu không hôm nay bị lỡ" + daily;
        return "Hôm nay chưa chạy: không bắt đầu trong " + catchUp + " giờ sau " + timeText + " nên bị lỡ" + tomorrow;
    }

    private static bool ForcedScheduleOff(IDictionary<string, object> config)
    {
        object raw;
        return config != null && config.TryGetValue("ForcedSyncEnabled", out raw) && raw is bool && !(bool)raw;
    }

    // Shows the last forced run and the update state; returns the run record shown.
    private IDictionary<string, object> ShowForced(Snapshot s)
    {
        // A file being rewritten reads as nothing this tick: keep the last good record.
        if (!s.ForcedExists) lastForced = null; else if (s.Forced != null) lastForced = s.Forced;
        if (!s.UpdateExists) lastUpdate = null; else if (s.Update != null) lastUpdate = s.Update;
        var run = lastForced;
        bool active = ForcedRunActive(run, s.NowUtc);
        int libraryLines = 1;
        if (run == null)
        {
            SetLine(forcedTitle, "Đồng bộ ép buộc: " + (s.ForcedExists ? Unknown : "chưa có lần chạy nào"), Warn);
            SetLine(forcedDetail, s.ForcedExists ? "Không đọc được forced-sync.json; đang chờ supervisor ghi lại." : "", Muted);
            SetLine(forcedLibraries, "", Muted);
            forcedTips.SetToolTip(forcedLibraries, "");
        }
        else
        {
            bool unknown = false, partsUnknown = false;
            var status = Value(run, "Status");
            var statusText = Translate(ForcedStatusNames, status, ref unknown);
            var color = unknown ? Warn : status == "Completed" ? Ok : status == "Failed" ? Bad : status == "Incomplete" ? Warn : Info;
            if (status == "Running" && !active) { statusText = "Mất tín hiệu (supervisor có thể đã dừng giữa chừng)"; color = Bad; }
            var parts = new List<string> { "Đồng bộ ép buộc: " + statusText, Translate(TriggerNames, Value(run, "Trigger"), ref partsUnknown) };
            parts.Add("hạn " + DueText(Value(run, "DueLocal"), ref partsUnknown));
            if (status == "Running") parts.Add("bắt đầu " + LocalTime(Value(run, "StartedUtc"), ref partsUnknown));
            else parts.Add("xong " + LocalTime(Value(run, "FinishedUtc"), ref partsUnknown));
            SetLine(forcedTitle, string.Join(" · ", parts), partsUnknown && color == Ok ? Warn : color);

            if (status == "Running")
            {
                bool detailUnknown = false;
                var library = Value(run, "CurrentLibrary");
                var onedrive = Value(run, "OneDriveRunning");
                SetLine(forcedDetail, "Bước: " + Translate(StageNames, Value(run, "Stage"), ref detailUnknown) + " · Thư viện: " + (library.Length == 0 ? "—" : library) +
                    " · Tín hiệu lúc " + LocalTime(Value(run, "HeartbeatUtc"), ref detailUnknown) +
                    (onedrive == "True" ? " · OneDrive đang chạy" : onedrive == "False" ? " · OneDrive chưa chạy" : ""), detailUnknown ? Warn : Muted);
            }
            else SetLine(forcedDetail, Shorten(Value(run, "Summary"), 220), Muted);

            object rawLibraries;
            var items = run.TryGetValue("Libraries", out rawLibraries) ? rawLibraries as IList : null;
            bool libraryUnknown = items == null, libraryProblem = false;
            var lines = new List<string>();
            var tips = new List<string>();
            foreach (object entry in items ?? new object[0])
            {
                var library = entry as IDictionary<string, object>;
                if (library == null) { libraryUnknown = true; continue; }
                var libraryStatus = Value(library, "Status");
                if (libraryStatus != "Completed") libraryProblem = true;
                var name = Value(library, "Name");
                var line = (name.Length > 0 ? name : Value(library, "Id")) + ": " + Translate(ForcedLibraryNames, libraryStatus, ref libraryUnknown) +
                    " · thay đổi cloud " + Number(library, "CloudChanges", ref libraryUnknown) +
                    " · đã quét " + Number(library, "LocalSwept", ref libraryUnknown) +
                    " · tải về " + Number(library, "Pulled", ref libraryUnknown) +
                    " · tải lên " + Number(library, "Pushed", ref libraryUnknown) +
                    " · đã xác minh " + Number(library, "Verified", ref libraryUnknown) +
                    " · chờ OneDrive " + Number(library, "WaitingForOneDrive", ref libraryUnknown) +
                    " · kẹt " + Number(library, "Stuck", ref libraryUnknown) +
                    " · cần xử lý " + Number(library, "Review", ref libraryUnknown) +
                    " · còn chờ " + Number(library, "Pending", ref libraryUnknown);
                // Fields added later read as 0 or empty when a record does not have them.
                long failedPaths, notApplied, staleAwaiting;
                long.TryParse(Value(library, "Failed"), NumberStyles.Integer, CultureInfo.InvariantCulture, out failedPaths);
                long.TryParse(Value(library, "CloudNotApplied"), NumberStyles.Integer, CultureInfo.InvariantCulture, out notApplied);
                long.TryParse(Value(library, "StaleAwaiting"), NumberStyles.Integer, CultureInfo.InvariantCulture, out staleAwaiting);
                if (failedPaths > 0) { line += " · chuyển lỗi " + failedPaths.ToString("N0"); libraryProblem = true; }
                // Cloud changes OneDrive has not brought down for over 24 hours no longer hold a run
                // Incomplete, but they are still not on this machine.
                if (staleAwaiting > 0) { line += " · " + staleAwaiting.ToString("N0") + " thay đổi trên cloud quá 24 giờ chưa về máy"; libraryProblem = true; }
                if (notApplied > 0 || staleAwaiting > 0)
                {
                    if (notApplied > 0) line += " · Thay đổi trên cloud OneDrive chưa tải về: " + notApplied.ToString("N0");
                    libraryProblem = true;
                    object rawPaths;
                    var notAppliedPaths = library.TryGetValue("NotAppliedPaths", out rawPaths) ? StringList(rawPaths) : new List<string>();
                    if (notAppliedPaths.Count > 0) tips.Add((name.Length > 0 ? name : Value(library, "Id")) + ":" + Environment.NewLine + string.Join(Environment.NewLine, notAppliedPaths.Select(p => "  " + p)));
                }
                var error = Value(library, "Error");
                if (error.Length > 0) line += " · lỗi: " + Shorten(error, 160);
                lines.Add(line);
            }
            if (items == null) lines.Add("Số liệu thư viện: " + Unknown);
            else if (items.Count == 0) lines.Add("Chưa có số liệu thư viện.");
            libraryLines = Math.Max(1, lines.Count);
            SetLine(forcedLibraries, string.Join(Environment.NewLine, lines), libraryUnknown || libraryProblem ? Warn : Muted);
            forcedTips.SetToolTip(forcedLibraries, tips.Count == 0 ? "" : "Thay đổi trên cloud OneDrive chưa tải về:" + Environment.NewLine + string.Join(Environment.NewLine, tips));
        }

        bool nextWarn;
        var next = NextForcedText(s.Config, run, s.ForcedHandledSlot, s.NowUtc, out nextWarn);
        // Today's run late or missed, or a schedule that cannot run: not green (a schedule
        // turned off on purpose is only shown here).
        forcedScheduleLate = nextWarn && !ForcedScheduleOff(s.Config);
        if (s.ForcedRequested) next += " · Đã yêu cầu chạy ngay, chờ chu kỳ tới";
        SetLine(forcedNext, next, nextWarn ? Warn : Muted);
        ShowUpdate(s);

        forceNowButton.Enabled = !s.ForcedRequested && !active && !pendingActions.Contains("ForceSyncNow");
        updateNowButton.Enabled = !s.UpdateRequested && !UpdateInProgress(lastUpdate, s.NowUtc) && !pendingActions.Contains("UpdateNow");
        overviewLayout.RowStyles[1].Height = Math.Min(220, (4 + libraryLines) * 18 + 16);
        return run;
    }

    private void ShowUpdate(Snapshot s)
    {
        var update = lastUpdate;
        bool unknown = false;
        var version = Value(update, "CurrentVersion");
        if (version.Length == 0) version = s.Version ?? "";
        if (version.Length == 0) { version = Unknown; unknown = true; }
        var requested = s.UpdateRequested ? " · Đã yêu cầu cập nhật, chờ monitor" : "";
        if (update == null)
        {
            SetLine(updateLine, "Phiên bản " + version + " · Cập nhật: " + Unknown + requested, Warn);
            return;
        }
        var result = Value(update, "Result");
        var resultText = Translate(UpdateResultNames, result, ref unknown);
        var color = result == "UpToDate" || result == "Updated" ? Ok : result == "Updating" ? Info : result == "Failed" ? Bad : Warn;
        if (result == "Updating" && !UpdateInProgress(update, s.NowUtc)) { resultText += " (quá 15 phút)"; color = Warn; }
        var target = Value(update, "TargetVersion");
        if (target.Length > 0 && target != version && result != "UpToDate") resultText += " lên " + target;
        var detail = Value(update, "Detail");
        var attempt = ParseUtc(Value(update, "AttemptUtc")) ?? ParseUtc(Value(update, "CheckedUtc"));
        SetLine(updateLine, "Phiên bản " + version + " · Cập nhật: " + resultText + (detail.Length > 0 ? " — " + Shorten(detail, 160) : "") +
            " · " + (attempt.HasValue ? attempt.Value.ToLocalTime().ToString("dd/MM HH:mm") : Unknown) + requested, unknown ? Warn : color);
    }

    private void ForceSyncNow()
    {
        if (!Ask("Chạy đồng bộ ép buộc ngay?\n\nỞ chu kỳ tới, bộ đồng bộ đọc hết thay đổi trên cloud, quét toàn bộ file trên máy rồi đối chiếu và chuyển mọi file đang chờ. " +
            "Lần chạy có thể kéo dài hàng giờ; trong lúc đó không xử lý file thủ công được và cập nhật phần mềm phải chờ.", "Đồng bộ ép buộc", MessageBoxIcon.Question, false)) return;
        forceNowButton.Enabled = false;
        RunAction("ForceSyncNow", "", null, false, output => Tell(RequestResult(output, "đồng bộ ép buộc")));
    }

    private void UpdateNow()
    {
        if (!Ask("Cài bản mới nhất ngay?\n\nỞ chu kỳ tới, monitor tải bản mới và cài đặt; monitor, icon và đồng bộ được khởi động lại. " +
            "Bản cũ được giữ để tự quay lại nếu bản mới không chạy. Nếu đang đồng bộ ép buộc, cập nhật chờ đến khi xong.", "Cập nhật phần mềm", MessageBoxIcon.Question, false)) return;
        updateNowButton.Enabled = false;
        RunAction("UpdateNow", "", null, false, output => Tell(RequestResult(output, "cập nhật")));
    }

    // The helper answers in one English line; the operator reads Vietnamese.
    private static string RequestResult(string output, string what)
    {
        var line = (output ?? "").Trim();
        var text = line.Contains("already requested") ? "Đã có yêu cầu " + what + " đang chờ." : "Đã gửi yêu cầu " + what + ".";
        if (line.Contains("Sync is paused")) text += " Đồng bộ đang tạm dừng: chỉ chạy sau khi bấm Tiếp tục đồng bộ.";
        else if (line.Contains("supervisor is not running")) text += " Bộ đồng bộ chưa chạy: bắt đầu khi đồng bộ chạy lại.";
        else if (line.Contains("monitor is not running")) text += " Monitor chưa chạy: bản mới được cài khi monitor chạy lại.";
        else if (line.Contains("forced sync is running")) text += " Đang đồng bộ ép buộc: cập nhật chờ đến khi xong.";
        else text += " Bắt đầu ở chu kỳ tới (vài phút).";
        return text;
    }

    private void InitializeOperationsTabs(TabControl tabs)
    {
        queueTab = new TabPage("Hàng đợi") { BackColor = Color.White, Padding = new Padding(10) };
        queueSummary = new Label { Dock = DockStyle.Top, Height = 28, ForeColor = Color.FromArgb(75, 91, 109),
            Text = "File đang chờ đồng bộ của thư viện đang chọn. Đang chờ không phải là lỗi." };
        queueLocal = new Label { Dock = DockStyle.Bottom, Height = 24, ForeColor = Color.FromArgb(32, 55, 79), Padding = new Padding(0, 4, 0, 0) };
        queueGrid = NewGrid();
        queueGrid.Columns.Add("File", "File");
        queueGrid.Columns.Add("Folder", "Thư mục");
        queueGrid.Columns.Add("Baseline", "Mốc");
        queueGrid.Columns[0].FillWeight = 200; queueGrid.Columns[1].FillWeight = 260; queueGrid.Columns[2].FillWeight = 85;
        queueGrid.SelectionChanged += (s, e) =>
        {
            selectedPendingPath = queueGrid.SelectedRows.Count > 0 ? queueGrid.SelectedRows[0].Tag as string : null;
            ShowQueueLocal();
        };
        var queueActions = ActionRow();
        queueActions.Controls.Add(new Label { Text = "Tìm:", AutoSize = true, Margin = new Padding(4, 12, 0, 0) });
        queueSearch = new TextBox { Width = 260, Margin = new Padding(4, 8, 4, 4) };
        // Filtering a large queue on every keystroke made typing lag: wait for a 300 ms pause.
        queueSearchDelay = new Timer { Interval = 300 };
        queueSearchDelay.Tick += (s, e) => { queueSearchDelay.Stop(); RenderQueue(); };
        queueSearch.TextChanged += (s, e) => { queueSearchDelay.Stop(); queueSearchDelay.Start(); };
        queueActions.Controls.Add(queueSearch);
        queueActions.Controls.Add(ActionButton("Làm mới", (s, e) => { ForgetState(null); RefreshData(); }, 95));
        queueActions.Controls.Add(ActionButton("Mở trên máy", (s, e) => OpenLibraryFile(queueLibraryId, selectedPendingPath), 115));
        queueTab.Controls.Add(queueGrid);
        queueTab.Controls.Add(queueActions);
        queueTab.Controls.Add(queueSummary);
        queueTab.Controls.Add(queueLocal);
        tabs.TabPages.Add(queueTab);

        logTab = new TabPage("Nhật ký") { BackColor = Color.White, Padding = new Padding(10) };
        logText = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both,
            WordWrap = false, Font = new Font("Consolas", 9F), BackColor = Color.FromArgb(249, 251, 253) };
        var logActions = ActionRow();
        logSource = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 230, Margin = new Padding(4, 8, 4, 4) };
        logSource.Items.AddRange(new object[] { "Đồng bộ (cloud-backup.log)", "Monitor (monitor.log)", "Lỗi bộ đồng bộ (supervisor-error.log)" });
        logSource.SelectedIndex = 0;
        logSource.SelectedIndexChanged += (s, e) => RefreshData();
        errorsOnly = new CheckBox { Text = "Chỉ lỗi và cảnh báo", AutoSize = true, Margin = new Padding(10, 11, 4, 4) };
        errorsOnly.CheckedChanged += (s, e) => RefreshData();
        logActions.Controls.Add(logSource);
        logActions.Controls.Add(errorsOnly);
        logActions.Controls.Add(ActionButton("Làm mới", (s, e) => RefreshData(), 95));
        logActions.Controls.Add(ActionButton("Mở file log", (s, e) => OpenPath(LogPath()), 110));
        logTab.Controls.Add(logText); logTab.Controls.Add(logActions);
        tabs.TabPages.Add(logTab);

        settingsTab = new TabPage("Cài đặt") { BackColor = Color.White, Padding = new Padding(16), AutoScroll = true };
        var stack = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true };

        stack.Controls.Add(SectionTitle("ĐỒNG BỘ"));
        var syncRow = ActionRow(); syncRow.Width = 900;
        syncRow.Controls.Add(ActionButton("Đăng nhập cloud", (s, e) => RunVisibleAction("SignIn"), 140));
        syncRow.Controls.Add(ActionButton("Kiểm tra quyền ghi (thư viện đang chọn)", (s, e) => VerifyWrite(), 270));
        syncRow.Controls.Add(ActionButton("Khởi động lại monitor", (s, e) => { restartMonitor(); RefreshData(); }, 170));
        stack.Controls.Add(syncRow);
        var handoffRow = ActionRow(); handoffRow.Width = 900;
        handoffRow.Controls.Add(new Label { Text = "Chờ OneDrive (phút):", AutoSize = true, Margin = new Padding(4, 12, 4, 0) });
        handoffMinutes = new NumericUpDown { Minimum = 1, Maximum = 240, Value = 10, Width = 60, Margin = new Padding(4, 9, 14, 4) };
        handoffRow.Controls.Add(handoffMinutes);
        handoffRow.Controls.Add(new Label { Text = "Số luồng tải song song:", AutoSize = true, Margin = new Padding(4, 12, 4, 0) });
        transferThreads = new NumericUpDown { Minimum = 1, Maximum = 8, Value = 4, Width = 50, Margin = new Padding(4, 9, 14, 4) };
        handoffRow.Controls.Add(transferThreads);
        handoffRow.Controls.Add(new Label { Text = "Quét file cuối ngày lúc (giờ):", AutoSize = true, Margin = new Padding(4, 12, 4, 0) });
        endOfDayHour = new NumericUpDown { Minimum = 0, Maximum = 23, Value = 18, Width = 50, Margin = new Padding(4, 9, 4, 4) };
        handoffRow.Controls.Add(endOfDayHour);
        stack.Controls.Add(handoffRow);
        stack.Controls.Add(Note("Tool chỉ ra tay khi OneDrive chưa đồng bộ được file sau thời gian chờ, nên không tạo bản trùng (conflict). File có dấu tích xanh chỉ được kiểm tra.", 24));
        excludedPatterns = PatternRow(stack, "Bỏ qua hẳn (file khóa, cache):");
        endOfDayExtensions = PatternRow(stack, "Chỉ quét cuối ngày:");
        priorityExtensions = PatternRow(stack, "Ưu tiên (bản vẽ, file native):");
        var optionsRow = ActionRow(); optionsRow.Width = 900;
        optionsRow.Controls.Add(ConfigWriter(ActionButton("Lưu thiết lập đồng bộ", (s, e) => SaveSyncOptions(), 180)));
        optionsRow.Controls.Add(ActionButton("Khôi phục mặc định", (s, e) => { handoffMinutes.Value = 10; transferThreads.Value = 4; endOfDayHour.Value = 18; excludedPatterns.Text = DefaultExcluded; endOfDayExtensions.Text = DefaultEndOfDay; priorityExtensions.Text = DefaultPriority; }, 160));
        stack.Controls.Add(optionsRow);
        stack.Controls.Add(Note("Đăng nhập và kiểm tra quyền ghi mở cửa sổ PowerShell để bạn xác nhận tài khoản. Đồng bộ tạm dừng trong lúc thao tác rồi tự chạy lại.", 36));

        stack.Controls.Add(SectionTitle("ĐỒNG BỘ ÉP BUỘC HẰNG NGÀY"));
        var forcedRow = ActionRow(); forcedRow.Width = 900;
        forcedEnabledBox = new CheckBox { Text = "Chạy mỗi ngày lúc", AutoSize = true, Margin = new Padding(4, 11, 4, 4) };
        forcedRow.Controls.Add(forcedEnabledBox);
        forcedTimeBox = new TextBox { Width = 60, Margin = new Padding(4, 8, 4, 4), Text = "05:00" };
        forcedRow.Controls.Add(forcedTimeBox);
        forcedRow.Controls.Add(new Label { Text = "(HH:mm, giờ Việt Nam)", AutoSize = true, Margin = new Padding(4, 12, 14, 0) });
        forcedRow.Controls.Add(ConfigWriter(ActionButton("Lưu lịch", (s, e) => SaveForcedSchedule(), 100)));
        stack.Controls.Add(forcedRow);
        stack.Controls.Add(Note("Đồng bộ ép buộc đọc hết thay đổi trên cloud, quét toàn bộ file trên máy và chuyển mọi file đang chờ, để sáng ra dữ liệu trên máy chủ đã mới.", 24));

        stack.Controls.Add(SectionTitle("THÔNG BÁO"));
        var alertRow = ActionRow(); alertRow.Width = 900;
        emailButton = ActionButton("Email IT: —", (s, e) => TogglePreference("Email", "email IT"), 140);
        alertRow.Controls.Add(ConfigWriter(emailButton));
        alertRow.Controls.Add(ActionButton("Gửi cảnh báo thử", (s, e) => SendTestAlert(), 150));
        stack.Controls.Add(alertRow);
        var webhookRow = ActionRow(); webhookRow.Width = 900;
        webhookRow.Controls.Add(new Label { Text = "Webhook Power Automate:", AutoSize = true, Margin = new Padding(4, 12, 4, 0) });
        webhookInput = new TextBox { Width = 330, Margin = new Padding(4, 8, 4, 4), UseSystemPasswordChar = true };
        webhookRow.Controls.Add(webhookInput);
        webhookRow.Controls.Add(ActionButton("Lưu URL", (s, e) => SaveWebhook(), 90));
        webhookRow.Controls.Add(ActionButton("Xóa URL", (s, e) => ClearWebhook(), 90));
        stack.Controls.Add(webhookRow);
        var machineRow = ActionRow(); machineRow.Width = 900;
        machineRow.Controls.Add(new Label { Text = "Tên máy trong cảnh báo:", AutoSize = true, Margin = new Padding(4, 12, 4, 0) });
        machineLabel = new TextBox { Width = 260, Margin = new Padding(4, 8, 4, 4) };
        machineRow.Controls.Add(machineLabel);
        machineRow.Controls.Add(ConfigWriter(ActionButton("Lưu tên máy", (s, e) => SaveMachineName(), 110)));
        stack.Controls.Add(machineRow);
        configSummary = Note("", 24);
        stack.Controls.Add(configSummary);

        stack.Controls.Add(SectionTitle("DANH SÁCH BỎ QUA"));
        ignoredTitle = Note("Chọn một thư viện ở tab Tổng quan.", 22);
        stack.Controls.Add(ignoredTitle);
        ignoredList = new ListBox { Width = 880, Height = 110, HorizontalScrollbar = true };
        stack.Controls.Add(ignoredList);
        var ignoredRow = ActionRow(); ignoredRow.Width = 900;
        ignoredRow.Controls.Add(ActionButton("Đồng bộ lại file này", (s, e) => UnignoreSelected(), 170));
        stack.Controls.Add(ignoredRow);

        stack.Controls.Add(SectionTitle("HỆ THỐNG"));
        var systemRow = ActionRow(); systemRow.Width = 900;
        updateButton = ActionButton("Tự cập nhật: —", (s, e) => TogglePreference("AutoUpdate", "tự cập nhật"), 150);
        recoveryButton = ActionButton("Tự khắc phục: —", (s, e) => TogglePreference("SafeRecovery", "tự khắc phục an toàn"), 160);
        stallRestartButton = ActionButton("Tự khởi động lại OneDrive khi kẹt: —", (s, e) => TogglePreference("StallRestart", "tự khởi động lại OneDrive khi OneDrive kẹt quá 30 phút (tối đa 1 lần/2 giờ, không xóa hay sửa file)"), 260);
        systemRow.Controls.Add(ConfigWriter(updateButton)); systemRow.Controls.Add(ConfigWriter(recoveryButton)); systemRow.Controls.Add(ConfigWriter(stallRestartButton));
        systemRow.Controls.Add(ActionButton("Mở thư mục cấu hình", (s, e) => OpenPath(installPath), 170));
        stack.Controls.Add(systemRow);
        versionLabel = Note("", 24);
        stack.Controls.Add(versionLabel);

        settingsTab.Controls.Add(stack);
        tabs.TabPages.Add(settingsTab);

        tabs.SelectedIndexChanged += (s, e) =>
        {
            if (tabs.SelectedTab == settingsTab) loadSettingsInputs = true;
            RefreshVisibleTab(false);
            RefreshData();
        };
        // A hidden dashboard keeps no parsed state.json.
        VisibleChanged += (s, e) => { if (!Visible) stateEntry = null; };
    }

    private Button ConfigWriter(Button button)
    {
        configWriters.Add(button);
        return button;
    }

    // ---- JSON and path helpers -------------------------------------------------

    // A runaway writer once produced a 1.28 GB status.json; parsing that every 10 seconds froze
    // the window and ran out of memory. Oversized files are skipped instead. Not readonly: the
    // test lowers the state.json limit to prove the guard in ReadJsonValue.
    private static long JsonSizeLimit = 50L * 1024 * 1024;
    private static long StateJsonSizeLimit = 400L * 1024 * 1024;

    // Returns a short warning when the file is too large to read safely, otherwise null.
    private static string OversizeJsonWarning(string path)
    {
        try
        {
            var info = new FileInfo(path);
            if (!info.Exists) return null;
            long limit = string.Equals(info.Name, "state.json", StringComparison.OrdinalIgnoreCase) ? StateJsonSizeLimit : JsonSizeLimit;
            if (info.Length <= limit) return null;
            return info.Name + " quá lớn (" + (info.Length / (1024 * 1024)).ToString("N0") + " MB) — đang chờ supervisor ghi lại.";
        }
        catch (IOException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
        catch (ArgumentException) { return null; }
        catch (NotSupportedException) { return null; }
    }

    private static object ReadJsonValue(string path)
    {
        if (!File.Exists(path)) return null;
        if (OversizeJsonWarning(path) != null) return null;
        // PowerShell rewrites these files while the UI polls them: a torn file or sharing
        // violation must read as "no data this tick", not crash the tray.
        try { return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.DeserializeObject(ReadSharedText(path)); }
        catch (OutOfMemoryException) { return null; }
        catch (IOException) { return null; }
        catch (ArgumentException) { return null; }
        catch (InvalidOperationException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
    }

    // Every read of a file the monitor or the supervisor rewrites: sharing write and delete
    // lets their File.Replace go through while the dashboard or the tray is reading.
    internal static FileStream OpenShared(string path)
    {
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
    }

    // UTF-8 unless the file has another byte order mark, as File.ReadAllText.
    internal static string ReadSharedText(string path)
    {
        using (var reader = new StreamReader(OpenShared(path), Encoding.UTF8, true)) return reader.ReadToEnd();
    }

    private static IDictionary<string, object> ReadJson(string path)
    {
        return ReadJsonValue(path) as IDictionary<string, object>;
    }

    private static List<string> StringList(object raw)
    {
        var items = raw as IEnumerable;
        if (items == null || raw is string) return new List<string>();
        return items.Cast<object>().Select(x => Convert.ToString(x)).Where(x => !string.IsNullOrWhiteSpace(x)).ToList();
    }

    // Runs on its own task. Keeps only what the review list and the queue show: the whole
    // file (Files holds every tracked file) is hundreds of MB once parsed.
    private static StateEntry ParseState(string path, string id, StateEntry previous)
    {
        var entry = new StateEntry { Id = id, LoadedUtc = DateTime.UtcNow };
        if (!File.Exists(path)) return entry;
        entry.Stamp = File.GetLastWriteTimeUtc(path);
        entry.Warning = OversizeJsonWarning(path);
        if (entry.Warning != null) return entry;
        // The supervisor replaces this file often; retry briefly instead of showing an empty list.
        IDictionary<string, object> state = null;
        for (int attempt = 0; attempt < 4 && state == null; attempt++)
        {
            if (attempt > 0) System.Threading.Thread.Sleep(60);
            state = ReadJson(path);
        }
        if (state == null)
        {
            if (previous == null) return entry;
            return new StateEntry { Id = id, Warning = previous.Warning, Stamp = previous.Stamp, LoadedUtc = entry.LoadedUtc, State = previous.State };
        }
        var kept = new Dictionary<string, object>();
        object raw;
        foreach (var key in new[] { "ReviewPaths", "ReviewReasons", "PendingPaths" })
            if (state.TryGetValue(key, out raw)) kept[key] = raw;
        var files = state.TryGetValue("Files", out raw) ? raw as IDictionary<string, object> : null;
        if (files != null)
        {
            // The queue only asks whether a pending file is already tracked.
            var tracked = new Dictionary<string, object>(StringComparer.Ordinal);
            foreach (var pending in StringList(kept.TryGetValue("PendingPaths", out raw) ? raw : null))
                if (files.ContainsKey(pending)) tracked[pending] = null;
            kept["Files"] = tracked;
        }
        entry.State = kept;
        return entry;
    }

    // Puts the parsed state.json of the library shown into the snapshot, and starts a parse
    // when a visible tab needs it: the queue, or the review list when status.json reports files
    // to review. The headline and the forced panel never wait for it.
    private void LoadStateIfShown(Snapshot s, int reportedReview)
    {
        bool shown = Visible && s.StateId != null && (tabs.SelectedTab == queueTab || (tabs.SelectedIndex == 0 && reportedReview > 0));
        if (!shown) stateEntry = null;
        var entry = stateEntry != null && stateEntry.Id == s.StateId ? stateEntry : null;
        s.State = entry == null ? null : entry.State;
        s.StateWarning = entry == null ? null : entry.Warning;
        s.StateKnown = entry != null;
        s.StateLoading = stateLoading;
        if (!shown || stateLoading) return;
        if (entry != null && !stateReload && (entry.Stamp == s.StateStamp || s.NowUtc - entry.LoadedUtc < StateReparseInterval)) return;
        stateReload = false;
        stateLoading = s.StateLoading = true;
        var id = s.StateId;
        var path = Path.Combine(installPath, "libraries", id, "state.json");
        OffUi(() => ParseState(path, id, entry), TaskCreationOptions.LongRunning).ContinueWith(t =>
        {
            stateLoading = false;
            if (IsDisposed) return;
            if (!t.IsFaulted && Visible) stateEntry = t.Result;
            RefreshData();
        }, ui);
    }

    // After a manual action or "Làm mới": parse state.json again at the next refresh.
    private void ForgetState(string id)
    {
        stateReload = true;
    }

    // status.json is only rewritten when a library finishes its cycle, which can take minutes.
    // A manual resolve or ignore changes state.json/ignored.json immediately, so count from those.
    private static int EffectiveReviewCount(IDictionary<string, object> state, HashSet<string> ignored, int reported)
    {
        object reviewRaw;
        if (reported <= 0 || state == null || !state.TryGetValue("ReviewPaths", out reviewRaw)) return reported;
        return StringList(reviewRaw).Where(p => !ignored.Contains(p)).Distinct(StringComparer.OrdinalIgnoreCase).Count();
    }

    private HashSet<string> IgnoredPaths(string id)
    {
        return new HashSet<string>(StringList(ReadJsonValue(Path.Combine(installPath, "libraries", id, "ignored.json"))), StringComparer.OrdinalIgnoreCase);
    }

    private static string StopKind(string path)
    {
        if (!File.Exists(path)) return null;
        // An empty or unreadable stop file is an operator pause.
        try { return Regex.IsMatch(ReadSharedText(path), @"^\s*interactive\s+\d+") ? "interactive" : "operator"; }
        catch (IOException) { return "operator"; }
        catch (UnauthorizedAccessException) { return "operator"; }
    }

    private static IDictionary<string, object> LibraryRow(IDictionary<string, object> status, string id)
    {
        object raw;
        var items = status != null && status.TryGetValue("Libraries", out raw) ? raw as IList : null;
        foreach (object item in items ?? new object[0])
        {
            var row = item as IDictionary<string, object>;
            if (row != null && Value(row, "Id") == id) return row;
        }
        return null;
    }

    private static string FirstLibraryId(IDictionary<string, object> status)
    {
        object raw;
        var items = status != null && status.TryGetValue("Libraries", out raw) ? raw as IList : null;
        if (items == null) return null;
        foreach (object item in items)
        {
            var row = item as IDictionary<string, object>;
            if (row != null) return Value(row, "Id");
        }
        return null;
    }

    private Snapshot NewSnapshot()
    {
        return new Snapshot { SelectedId = SelectedId(), Tab = tabs.SelectedTab, LogPath = LogPath(), ErrorsOnly = errorsOnly.Checked };
    }

    // Runs on the refresh task: WMI, every file read and every parse happen here.
    private Snapshot Collect(Snapshot s)
    {
        s.NowUtc = DateTime.UtcNow;
        try { s.MonitorRunning = monitorRunning(); s.SupervisorRunning = supervisorRunning(); }
        catch (Exception) { s.ProcessesUnknown = true; s.MonitorRunning = s.SupervisorRunning = false; }
        s.EmailEnabled = emailEnabled();
        var libraryRoot = Path.Combine(installPath, "libraries");
        var statusPath = Path.Combine(libraryRoot, "status.json");
        s.StatusExists = File.Exists(statusPath);
        s.StatusOversize = OversizeJsonWarning(statusPath);
        if (s.StatusOversize == null) s.Status = ReadJson(statusPath);
        if (s.StatusExists) s.StatusWriteUtc = File.GetLastWriteTimeUtc(statusPath);
        s.StopKind = StopKind(Path.Combine(libraryRoot, "supervisor.stop"));
        // The library whose files are shown: the selected one, or the first row on the first load.
        s.StateId = s.SelectedId ?? FirstLibraryId(s.Status);
        if (s.StateId != null)
        {
            // Only its time here: the file itself is parsed by LoadStateIfShown.
            var statePath = Path.Combine(libraryRoot, s.StateId, "state.json");
            if (File.Exists(statePath)) s.StateStamp = File.GetLastWriteTimeUtc(statePath);
            s.Ignored = IgnoredPaths(s.StateId);
        }
        // The monitor's own verdict, rewritten every cycle.
        var monitorPath = Path.Combine(installPath, "state.json");
        s.MonitorExists = File.Exists(monitorPath);
        if (s.MonitorExists) { s.MonitorWriteUtc = File.GetLastWriteTimeUtc(monitorPath); s.Monitor = ReadJson(monitorPath); }
        s.ForcedHandledSlot = Value(ReadJson(Path.Combine(libraryRoot, "forced-sync-schedule.json")), "LastScheduledRunId");
        s.Config = ReadJson(Path.Combine(installPath, "config.json"));
        s.Version = Value(ReadJson(Path.Combine(installPath, "version.json")), "version");
        var forcedPath = Path.Combine(libraryRoot, "forced-sync.json");
        s.ForcedExists = File.Exists(forcedPath);
        s.Forced = ReadJson(forcedPath);
        var updatePath = Path.Combine(installPath, "update-status.json");
        s.UpdateExists = File.Exists(updatePath);
        s.Update = ReadJson(updatePath);
        s.ForcedRequested = File.Exists(Path.Combine(libraryRoot, "forced-sync.request"));
        s.UpdateRequested = File.Exists(Path.Combine(installPath, "update.request"));
        if (s.Tab == logTab) s.LogLines = ReadLogTail(s.LogPath, s.ErrorsOnly, out s.LogError);
        return s;
    }

    // Keep the UI on the same long-path-safe code path as the background
    // worker. Path.GetFullPath in the .NET Framework tray application can
    // reject a valid company path past legacy MAX_PATH before File.Exists gets
    // a chance to use the extended Windows API.
    private static string FromExtendedLocalPath(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) return path;
        if (path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) return @"\\" + path.Substring(8);
        if (path.StartsWith(@"\\?\", StringComparison.OrdinalIgnoreCase)) return path.Substring(4);
        return path;
    }

    private static string ToExtendedLocalPath(string path)
    {
        if (path.StartsWith(@"\\?\", StringComparison.OrdinalIgnoreCase)) return path;
        if (path.StartsWith(@"\\", StringComparison.Ordinal)) return @"\\?\UNC\" + path.Substring(2);
        return @"\\?\" + path;
    }

    private static bool TryResolveLibraryLocalPath(string root, string relativePath, out string displayPath, out string ioPath)
    {
        displayPath = null;
        ioPath = null;
        root = FromExtendedLocalPath(root);
        if (string.IsNullOrWhiteSpace(root) || string.IsNullOrWhiteSpace(relativePath) || !Path.IsPathRooted(root)) return false;

        var relative = relativePath.Replace('/', '\\');
        if (Path.IsPathRooted(relative) || relative.IndexOf(':') >= 0) return false;
        foreach (var segment in relative.Split('\\'))
        {
            if (string.IsNullOrWhiteSpace(segment) || segment == "." || segment == ".." ||
                segment.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return false;
        }

        var normalizedRoot = root.TrimEnd('\\');
        if (normalizedRoot.Length == 2 && normalizedRoot[1] == ':') normalizedRoot += "\\";
        if (string.IsNullOrWhiteSpace(normalizedRoot)) return false;
        displayPath = normalizedRoot.EndsWith("\\", StringComparison.Ordinal) ? normalizedRoot + relative : normalizedRoot + "\\" + relative;
        ioPath = displayPath.Length >= 248 ? ToExtendedLocalPath(displayPath) : displayPath;
        return true;
    }

    private static string ParentLocalPath(string path)
    {
        var separator = path == null ? -1 : path.LastIndexOf('\\');
        return separator > 2 ? path.Substring(0, separator) : path;
    }

    private static string Leaf(string relative)
    {
        return relative.Substring(relative.LastIndexOf('\\') + 1);
    }

    private static string Folder(string relative)
    {
        var separator = relative.LastIndexOf('\\');
        return separator > 0 ? relative.Substring(0, separator) : "(gốc thư viện)";
    }

    // Touches the library folder (on the file server, possibly over SMB): never on the UI thread.
    private static FileInfo LocalFile(string root, string relative)
    {
        string full, ioFull;
        if (root == null || relative == null || !TryResolveLibraryLocalPath(root, relative, out full, out ioFull)) return null;
        try { var info = new FileInfo(ioFull); return info.Exists ? info : null; } catch { return null; }
    }

    // Looks up one local file in the background and remembers the answer for the comparison text.
    private void LookupLocal(string id, string relative, Action then)
    {
        string root;
        var key = id + "|" + relative;
        if (id == null || relative == null || !roots.TryGetValue(id, out root) || !localLookups.Add(key)) return;
        OffUi(() => LocalFile(root, relative)).ContinueWith(t =>
        {
            localLookups.Remove(key);
            localInfo[key] = t.IsFaulted ? null : t.Result;
            if (!IsDisposed) then();
        }, ui);
    }

    private void OpenLibraryFile(string id, string relative)
    {
        string root, full, ioFull;
        if (id == null || relative == null || !roots.TryGetValue(id, out root) || !TryResolveLibraryLocalPath(root, relative, out full, out ioFull)) return;
        OffUi(() => File.Exists(ioFull)).ContinueWith(t =>
        {
            if (t.IsFaulted || !t.Result) OpenFolder(ParentLocalPath(full));
            else RevealFile(full);
        }, ui);
    }

    private static string FormatSize(long bytes)
    {
        if (bytes >= 1024L * 1024 * 1024) return (bytes / (1024.0 * 1024 * 1024)).ToString("0.0") + " GB";
        if (bytes >= 1024L * 1024) return (bytes / (1024.0 * 1024)).ToString("0.0") + " MB";
        if (bytes >= 1024) return (bytes / 1024.0).ToString("0") + " KB";
        return bytes + " B";
    }

    private static string FriendlyReason(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "Cần kiểm tra thủ công.";
        var text = raw;
        if (text.Contains("no verified common baseline")) return "Hai bản khác nhau, chưa có bản gốc chung để so.";
        if (text.Contains("both changed")) return "Cả bản máy và bản cloud đều đã sửa.";
        if (text.Contains("Local deletion conflicts")) return "Đã xóa trên máy nhưng bản cloud vừa được sửa.";
        if (text.Contains("Local file was deleted independently")) return "Đã xóa trên máy; bản cloud vẫn còn.";
        if (text.Contains("Cloud file was deleted independently")) return "Đã xóa trên cloud; bản máy vẫn còn.";
        if (text.Contains("Cloud-only file has no verified baseline")) return "Chỉ có trên cloud, chưa từng đồng bộ với máy này.";
        if (text.Contains("Local-only file has no verified baseline")) return "Chỉ có trên máy, chưa từng đồng bộ.";
        if (text.Contains("appeared during create-only upload")) return "Bản cloud xuất hiện cùng lúc với nội dung khác.";
        if (text.Contains("changed during")) return "File thay đổi trong lúc đang chuyển; cần kiểm tra lại.";
        var colon = text.IndexOf(": ", StringComparison.Ordinal);
        return colon > 0 && colon < text.Length - 2 ? text.Substring(colon + 2) : text;
    }

    private static bool ConfigFlag(IDictionary<string, object> config, string name)
    {
        object value;
        try { return config != null && config.TryGetValue(name, out value) && value != null && Convert.ToBoolean(value); }
        catch (FormatException) { return false; }
        catch (InvalidCastException) { return false; }
    }

    // Only the end of a log is shown, so only its last 256 KB are read.
    private const int LogTailBytes = 256 * 1024;

    private static string[] ReadLogTail(string path, bool onlyProblems, out string error)
    {
        error = null;
        try
        {
            if (!File.Exists(path)) { error = "Chưa có " + Path.GetFileName(path); return null; }
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                long start = Math.Max(0, stream.Length - LogTailBytes);
                stream.Seek(start, SeekOrigin.Begin);
                string text;
                using (var reader = new StreamReader(stream)) text = reader.ReadToEnd();
                IEnumerable<string> lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
                if (start > 0) lines = lines.Skip(1); // the seek cut the first line
                if (onlyProblems) lines = lines.Where(l => Regex.IsMatch(l, @"(?i)\b(error|warn|warning|fail|failed|blocked|review)\b"));
                var list = lines.ToList();
                return list.Skip(Math.Max(0, list.Count - 300)).ToArray();
            }
        }
        catch (IOException ex) { error = "Không đọc được log: " + ex.Message; }
        catch (UnauthorizedAccessException ex) { error = "Không đọc được log: " + ex.Message; }
        return null;
    }

    // ---- Refresh -----------------------------------------------------------------

    // Only the visible tab is rebuilt. fresh: the snapshot was just read (settings inputs are
    // filled only from a fresh read, on tab entry or after a save).
    private void RefreshVisibleTab(bool fresh = true)
    {
        if (tabs.SelectedTab == queueTab) RenderQueue();
        else if (tabs.SelectedTab == logTab) RenderLog();
        else if (tabs.SelectedTab == settingsTab) RenderSettings(fresh);
    }

    private void RenderSettings(bool fresh)
    {
        var s = lastSnapshot;
        if (s == null) return;
        try
        {
            var config = s.Config;
            bool mail = ConfigFlag(config, "NotifyItEmailEnabled");
            emailButton.Text = "Email IT: " + (mail ? "bật" : "tắt");
            updateButton.Text = "Tự cập nhật: " + (ConfigFlag(config, "AutoUpdateEnabled") ? "bật" : "tắt");
            recoveryButton.Text = "Tự khắc phục: " + (ConfigFlag(config, "SafeRecoveryEnabled") ? "bật" : "tắt");
            stallRestartButton.Text = "Tự khởi động lại OneDrive khi kẹt: " + (ConfigFlag(config, "StallRestartEnabled") ? "bật" : "tắt");
            var configured = !string.IsNullOrWhiteSpace(Value(config, "WebhookUrlProtected")) || !string.IsNullOrWhiteSpace(Value(config, "WebhookUrl"));
            configSummary.Text = "Webhook: " + (configured ? "đã lưu (mã hóa cho tài khoản Windows này)" : "chưa thiết lập") + "  ·  Email IT: " + (mail ? "bật" : "tắt");
            // Inputs filled with defaults would overwrite the real values at the next save: wait
            // for a good read (every refresh tries again) before filling them or allowing a save.
            foreach (var button in configWriters) button.Enabled = config != null;
            if (config == null) configSummary.Text = "Không đọc được config.json — chưa lưu được thiết lập, đang thử đọc lại…";
            versionLabel.Text = "Phiên bản " + s.Version + "  ·  Dữ liệu: " + installPath;
            if (fresh && loadSettingsInputs && config != null)
            {
                loadSettingsInputs = false;
                machineLabel.Text = Value(config, "ComputerName");
                handoffMinutes.Value = NumberSetting(config, "HandoffMinutes", 1, 240, 10);
                transferThreads.Value = NumberSetting(config, "TransferThreads", 1, 8, 4);
                endOfDayHour.Value = NumberSetting(config, "EndOfDayHour", 0, 23, 18);
                excludedPatterns.Text = ListSetting(config, "ExcludedPatterns", DefaultExcluded);
                endOfDayExtensions.Text = ListSetting(config, "EndOfDayExtensions", DefaultEndOfDay);
                priorityExtensions.Text = ListSetting(config, "PriorityExtensions", DefaultPriority);
                object enabled;
                forcedEnabledBox.Checked = config == null || !config.TryGetValue("ForcedSyncEnabled", out enabled) || !(enabled is bool) || (bool)enabled;
                var time = Value(config, "ForcedSyncTime");
                forcedTimeBox.Text = time.Length > 0 ? time : "05:00";
            }

            var id = SelectedId();
            var previous = ignoredList.SelectedItem as string;
            ignoredList.Items.Clear();
            if (id == null) { ignoredTitle.Text = "Chọn một thư viện ở tab Tổng quan."; return; }
            if (s.StateId != id) { ignoredTitle.Text = "Đang đọc danh sách…"; return; }
            var ignored = s.Ignored.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList();
            ignoredTitle.Text = (rowData.ContainsKey(id) ? Value(rowData[id], "Name") : id) + ": " + ignored.Count + " file đang bị bỏ qua (không đồng bộ).";
            foreach (var path in ignored) ignoredList.Items.Add(path);
            if (previous != null && ignoredList.Items.Contains(previous)) ignoredList.SelectedItem = previous;
        }
        catch (Exception ex) { configSummary.Text = "Không đọc được thiết lập: " + ex.Message; }
    }

    private void RefreshReview()
    {
        if (reviewGrid == null) return;
        var id = SelectedId();
        var s = lastSnapshot;
        bool sameLibrary = id != null && id == reviewLibraryId;
        bool otherLibrary = id != null && (s == null || s.StateId != id);
        if (id == null || otherLibrary || !s.StateKnown)
        {
            // state.json not parsed (yet, or dropped while hidden): the same library keeps the
            // rows it shows until the next parse, unless status.json says nothing is left.
            bool nothingLeft = id != null && rowData.ContainsKey(id) && Count(rowData[id], "ReviewRequired") == 0;
            if (id == null || otherLibrary || !sameLibrary || nothingLeft)
            {
                reviewShownKey = null;
                reviewRestoring = true;
                reviewGrid.Rows.Clear();
                reviewLibraryId = id;
                reviewRestoring = false;
                reviewTitle.Text = id == null ? "File cần xử lý" : nothingLeft && !otherLibrary ? "Không có file cần xử lý" : "Đang đọc danh sách…";
            }
            ShowComparison();
            // Another library was picked: its state.json is read in the background.
            if (otherLibrary) RefreshData();
            return;
        }
        try
        {
            var state = s.State;
            object reviewRaw, reasonsRaw;
            var reviewPaths = state != null && state.TryGetValue("ReviewPaths", out reviewRaw) ? StringList(reviewRaw) : new List<string>();
            var reasons = state != null && state.TryGetValue("ReviewReasons", out reasonsRaw) ? reasonsRaw as IDictionary<string, object> : null;
            var paths = reviewPaths.Where(p => !s.Ignored.Contains(p)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            // Each grid row costs the UI thread about 0.3 ms: show the first rows only, like the queue.
            var rows = paths.Take(ReviewRowLimit).Select(path =>
            {
                object reason = null;
                if (reasons != null) reasons.TryGetValue(path, out reason);
                return new { Path = path, Reason = Convert.ToString(reason), Busy = IsInFlight(id, path) };
            }).ToList();
            var title = state == null && s.StateWarning != null ? s.StateWarning :
                paths.Count == 0 ? "Không có file cần xử lý" :
                paths.Count > ReviewRowLimit ? "File cần xử lý (" + paths.Count.ToString("N0") + ", hiện " + ReviewRowLimit.ToString("N0") + " file đầu)" :
                "File cần xử lý (" + paths.Count + ")";
            // Nothing changed since the last refresh: keep the rows, the selection and the scroll.
            var key = title + "\n" + string.Join("\n", rows.Select(r => r.Path + "\t" + r.Reason + "\t" + r.Busy));
            if (sameLibrary && key == reviewShownKey)
            {
                localInfo.Clear();
                ShowComparison();
                return;
            }
            reviewShownKey = key;
            var keepSelected = new HashSet<string>(sameLibrary ? SelectedRowPaths() : new List<string>(), StringComparer.Ordinal);
            var currentRow = sameLibrary ? reviewGrid.CurrentRow : null;
            var keepCurrent = currentRow == null ? null : currentRow.Tag as string;
            int firstIndex = sameLibrary && reviewGrid.Rows.Count > 0 ? reviewGrid.FirstDisplayedScrollingRowIndex : -1;
            var keepFirst = firstIndex >= 0 && firstIndex < reviewGrid.Rows.Count ? reviewGrid.Rows[firstIndex].Tag as string : null;
            reviewRestoring = true;
            reviewGrid.Rows.Clear();
            reviewLibraryId = id;
            foreach (var row in rows)
            {
                int index = reviewGrid.Rows.Add(Leaf(row.Path), Folder(row.Path), row.Busy ? "Đang xử lý…" : FriendlyReason(row.Reason));
                reviewGrid.Rows[index].Tag = row.Path;
                reviewGrid.Rows[index].Cells[2].ToolTipText = row.Reason;
                if (row.Busy) reviewGrid.Rows[index].DefaultCellStyle.ForeColor = Color.Gray;
            }
            reviewTitle.Text = title;
            // Rows were rebuilt, so put back what the operator had: same files selected, same current row, same first visible row.
            DataGridViewRow current = null, first = null;
            foreach (DataGridViewRow row in reviewGrid.Rows)
            {
                if (keepCurrent != null && string.Equals(row.Tag as string, keepCurrent, StringComparison.Ordinal)) current = row;
                if (keepFirst != null && string.Equals(row.Tag as string, keepFirst, StringComparison.Ordinal)) first = row;
            }
            if (current != null) reviewGrid.CurrentCell = current.Cells[0];
            reviewGrid.ClearSelection();
            foreach (DataGridViewRow row in reviewGrid.Rows)
                if (keepSelected.Contains(row.Tag as string)) row.Selected = true;
            // Only a newly shown library gets a default selection. If the selected files were
            // resolved meanwhile, select nothing rather than a neighbour the user never chose.
            if (reviewGrid.SelectedRows.Count == 0 && reviewGrid.Rows.Count > 0 && !sameLibrary)
                reviewGrid.Rows[0].Selected = true;
            int scrollTo = first != null ? first.Index : Math.Min(firstIndex, reviewGrid.Rows.Count - 1);
            if (scrollTo >= 0) try { reviewGrid.FirstDisplayedScrollingRowIndex = scrollTo; } catch (InvalidOperationException) { }
        }
        catch (Exception ex) { reviewShownKey = null; reviewTitle.Text = "Không đọc được danh sách: " + ex.Message; }
        reviewRestoring = false;
        // Local file facts are looked up again on every refresh.
        localInfo.Clear();
        ShowComparison();
    }

    private List<string> SelectedRowPaths()
    {
        return reviewGrid.Rows.Cast<DataGridViewRow>().Where(r => r.Selected).Select(r => r.Tag as string).Where(p => p != null).ToList();
    }

    // Selected files the user can act on: files whose helper is still running are left out.
    private List<string> SelectedReviewPaths()
    {
        var id = reviewLibraryId;
        return SelectedRowPaths().Where(p => id == null || !IsInFlight(id, p)).ToList();
    }

    private static string InFlightKey(string id, string path) { return id + "|" + path; }

    private static bool IsInFlight(string id, string path)
    {
        lock (inFlightReviews) return inFlightReviews.Contains(InFlightKey(id, path));
    }

    private static int InFlightCount()
    {
        lock (inFlightReviews) return inFlightReviews.Count;
    }

    // Files and helper actions still running: the tray does not exit while any remain.
    internal static int ActionsInFlight()
    {
        lock (inFlightReviews) return inFlightReviews.Count + runningActions;
    }

    private static void MarkInFlight(string id, IEnumerable<string> paths)
    {
        lock (inFlightReviews) foreach (var path in paths) inFlightReviews.Add(InFlightKey(id, path));
    }

    private static void ClearInFlight(string id, string path)
    {
        lock (inFlightReviews) inFlightReviews.Remove(InFlightKey(id, path));
    }

    // Marshal work from a helper thread back to the form. The form may have been closed and
    // disposed meanwhile (the batch keeps running): then the update is simply dropped.
    private void PostToUi(Action action)
    {
        if (IsDisposed || Disposing || !IsHandleCreated) return;
        try { BeginInvoke(action); }
        catch (InvalidOperationException) { } // includes ObjectDisposedException
    }

    // Task.Factory.StartNew alone uses TaskScheduler.Current, which is the UI thread inside a
    // ContinueWith(..., ui): a parse or helper started from there would freeze the window.
    private static Task<T> OffUi<T>(Func<T> work, TaskCreationOptions options = TaskCreationOptions.None)
    {
        return Task.Factory.StartNew(work, System.Threading.CancellationToken.None, options, TaskScheduler.Default);
    }

    private void ShowComparison()
    {
        if (compareText == null) return;
        var id = reviewLibraryId;
        var paths = id == null ? new List<string>() : SelectedReviewPaths();
        bool any = paths.Count > 0 && !reviewBusy;
        foreach (var b in new[] { keepBothButton, keepLocalButton, keepCloudButton, ignoreButton }) b.Enabled = any;
        cloudInfoButton.Enabled = openReviewLocal.Enabled = any && paths.Count == 1;
        if (reviewBusy) return;
        if (paths.Count == 0 && id != null && reviewGrid.SelectedRows.Count > 0) { compareText.Text = "File đã chọn đang được xử lý. Chờ xong rồi bấm Làm mới."; return; }
        if (paths.Count == 0) { compareText.Text = "Chọn một file để so sánh bản máy và bản cloud."; return; }
        if (paths.Count > 1) { compareText.Text = "Đã chọn " + paths.Count + " file. Nút bên dưới áp dụng cho tất cả file đã chọn."; return; }
        var path = paths[0];
        var key = id + "|" + path;
        FileInfo local;
        string localLine;
        if (!localInfo.TryGetValue(key, out local))
        {
            keepLocalButton.Enabled = keepBothButton.Enabled = false;
            localLine = "Bản máy: đang kiểm tra…";
            LookupLocal(id, path, ShowComparison);
        }
        else
        {
            keepLocalButton.Enabled = keepBothButton.Enabled = local != null;
            localLine = local == null ? "Bản máy: không có trên máy." :
                "Bản máy: " + FormatSize(local.Length) + " · sửa " + local.LastWriteTime.ToString("dd/MM/yyyy HH:mm");
        }
        string cloud;
        var cloudLine = cloudInfo.TryGetValue(key, out cloud) ? cloud : "Bản cloud: bấm \"Xem bản cloud\" để tải thông tin.";
        compareText.Text = localLine + Environment.NewLine + cloudLine;
    }

    private void RenderQueue()
    {
        if (queueGrid == null) return;
        var id = SelectedId();
        var s = lastSnapshot;
        var oldPath = selectedPendingPath;
        queueGrid.Rows.Clear();
        selectedPendingPath = null;
        queueLibraryId = id;
        if (id == null || !roots.ContainsKey(id)) { queueSummary.Text = "Chọn thư viện ở tab Tổng quan để xem file đang chờ."; ShowQueueLocal(); return; }
        if (s == null || s.StateId != id || !s.StateKnown) { queueSummary.Text = "Đang đọc hàng đợi…"; ShowQueueLocal(); return; }
        try
        {
            var state = s.State;
            if (state == null && s.StateWarning != null) { queueSummary.Text = s.StateWarning; ShowQueueLocal(); return; }
            object pendingRaw, reviewRaw, filesRaw;
            var pending = state != null && state.TryGetValue("PendingPaths", out pendingRaw) ? StringList(pendingRaw) : new List<string>();
            var review = new HashSet<string>(state != null && state.TryGetValue("ReviewPaths", out reviewRaw) ? StringList(reviewRaw) : new List<string>(), StringComparer.OrdinalIgnoreCase);
            var files = state != null && state.TryGetValue("Files", out filesRaw) ? filesRaw as IDictionary<string, object> : null;
            var filter = queueSearch.Text.Trim();
            var shown = pending.Where(p => !review.Contains(p) && (filter.Length == 0 || p.IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0))
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            const int limit = 1000;
            foreach (string path in shown.Take(limit))
            {
                bool baseline = files != null && files.ContainsKey(path);
                int index = queueGrid.Rows.Add(Leaf(path), Folder(path), baseline ? "Đã theo dõi" : "Chưa có");
                queueGrid.Rows[index].Tag = path;
            }
            var name = rowData.ContainsKey(id) ? Value(rowData[id], "Name") : id;
            queueSummary.Text = name + ": " + shown.Count.ToString("N0") + " file đang chờ" + (filter.Length > 0 ? " khớp \"" + filter + "\"" : "") +
                (shown.Count > limit ? " (hiện " + limit + " file đầu)" : "") + ". Đang chờ không phải là lỗi; file cần xử lý nằm ở tab Tổng quan.";
            queueGrid.ClearSelection();
            foreach (DataGridViewRow row in queueGrid.Rows)
                if (string.Equals(row.Tag as string, oldPath, StringComparison.Ordinal)) { row.Selected = true; break; }
        }
        catch (Exception ex) { queueSummary.Text = "Không đọc được hàng đợi: " + ex.Message; }
        ShowQueueLocal();
    }

    // The local copy is looked up for the selected queue row only, in the background.
    private void ShowQueueLocal()
    {
        var id = queueLibraryId;
        var path = selectedPendingPath;
        if (id == null || path == null) { queueLocal.Text = "Chọn một file để xem bản trên máy."; return; }
        queueLocal.Text = "Bản trên máy: đang kiểm tra…";
        string root;
        if (!roots.TryGetValue(id, out root)) return;
        OffUi(() => LocalFile(root, path)).ContinueWith(t =>
        {
            if (IsDisposed || queueLibraryId != id || selectedPendingPath != path) return;
            var local = t.IsFaulted ? null : t.Result;
            queueLocal.Text = local == null ? "Bản trên máy: không có sẵn." : "Bản trên máy: có file · " + FormatSize(local.Length) + " · sửa " + local.LastWriteTime.ToString("dd/MM HH:mm");
        }, ui);
    }

    private string LogPath()
    {
        switch (logSource == null ? 0 : logSource.SelectedIndex)
        {
            case 1: return Path.Combine(installPath, "monitor.log");
            case 2: return Path.Combine(installPath, "libraries", "supervisor-error.log");
            default: return Path.Combine(installPath, "cloud-backup.log");
        }
    }

    private void RenderLog()
    {
        var s = lastSnapshot;
        if (s == null || s.Tab != logTab || s.LogPath != LogPath() || s.ErrorsOnly != errorsOnly.Checked) { logText.Text = "Đang đọc log…"; return; }
        if (s.LogLines == null) { logText.Text = s.LogError ?? ""; return; }
        logText.Lines = s.LogLines;
        logText.SelectionStart = logText.TextLength;
        logText.ScrollToCaret();
    }

    // ---- Actions -----------------------------------------------------------------

    private const string ForcedBusyText = "Đang đồng bộ ép buộc nên chưa thể thao tác này (cần tạm dừng đồng bộ). Thử lại khi đồng bộ ép buộc xong.";

    private bool ForcedSyncBusy()
    {
        if (!ForcedRunActive(lastForced, DateTime.UtcNow)) return false;
        Tell(ForcedBusyText, AppTitle, MessageBoxIcon.Warning);
        return true;
    }

    private void ResolveSelected(string action)
    {
        var id = reviewLibraryId; var paths = SelectedReviewPaths();
        if (id == null || paths.Count == 0 || reviewBusy) { Tell("Chọn một file cần xử lý trước."); return; }
        if (ForcedSyncBusy()) return;
        bool many = paths.Count > 1;
        var subject = many ? paths.Count + " file đã chọn:\n" + FileListText(paths) : paths[0];
        string message;
        if (action == "ResolveBoth")
            message = "Giữ cả hai bản của:\n" + subject + "\n\nBản trên máy được đổi tên thành \"" +
                (many ? "<tên file>" : Path.GetFileNameWithoutExtension(Leaf(paths[0]))) + " (bản máy <ngày giờ>)" + (many ? "<đuôi file>" : Path.GetExtension(paths[0])) +
                "\" và tải lên như file mới.\nBản cloud được tải về đúng tên cũ.\nKhông bản nào bị mất.";
        else if (action == "ResolveLocal")
            message = "Giữ bản MÁY cho:\n" + subject + "\n\nBản trên cloud sẽ bị THAY THẾ bằng bản trên máy.\n(OneDrive/SharePoint vẫn giữ lịch sử phiên bản trên web.)";
        else
            message = "Giữ bản CLOUD cho:\n" + subject + "\n\nBản trên máy sẽ bị THAY THẾ bằng bản trên cloud.";
        var icon = action == "ResolveBoth" ? MessageBoxIcon.Question : MessageBoxIcon.Warning;
        if (!Ask(message, "Xác nhận xử lý file", icon, action == "ResolveBoth")) return;
        if (many) RunReviewBatch(action, id, paths); else RunVisibleAction(action, id, paths[0]);
    }

    private void IgnoreSelected()
    {
        var id = reviewLibraryId; var paths = SelectedReviewPaths();
        if (id == null || paths.Count == 0 || reviewBusy) return;
        bool many = paths.Count > 1;
        if (!Ask((many ? "Bỏ qua " + paths.Count + " file đã chọn?\n" + FileListText(paths) : "Bỏ qua file này?\n" + paths[0]) +
            "\n\nApp sẽ không đồng bộ " + (many ? "các file này" : "file này") + " nữa (cả hai bản giữ nguyên). Có thể đồng bộ lại trong Cài đặt → Danh sách bỏ qua.",
            "Bỏ qua file", MessageBoxIcon.Question, false)) return;
        if (many) RunReviewBatch("IgnorePath", id, paths);
        else RunAction("IgnorePath", ReviewRequestArgs("IgnorePath", id, paths[0]), null, false, output => ForgetState(id));
    }

    private static string ConfirmDirectionFor(string action)
    {
        return action == "ResolveLocal" ? "LocalToCloud" : action == "ResolveCloud" ? "CloudToLocal" : "KeepBoth";
    }

    private static string ReviewRequestArgs(string action, string id, string path)
    {
        return ReviewRequestArgs(action, id, path, false);
    }

    // Batch requests name this process as the owner of the sync pause, so the pause outlives
    // each helper but not the dashboard.
    private static string ReviewRequestArgs(string action, string id, string path, bool keepSyncPaused)
    {
        return " -LibraryId " + Quote(id) + " -RelativePath " + Quote(path) + (action == "IgnorePath" ? "" : " -ConfirmDirection " + ConfirmDirectionFor(action)) +
            (PausesSync(action) ? " -OwnerProcessId " + Process.GetCurrentProcess().Id : "") + (keepSyncPaused ? " -KeepSyncPaused" : "");
    }

    // Resolve actions stop the supervisor for the transfer and turn it back on when done.
    private static bool PausesSync(string action)
    {
        return action == "ResolveLocal" || action == "ResolveCloud" || action == "ResolveBoth";
    }

    // Same test the helper uses to decide whether to turn sync back on: the per-user Run entry.
    private bool SyncEnabled()
    {
        if (syncEnabledProbe != null) return syncEnabledProbe();
        try
        {
            using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
                return key != null && key.GetValue("OneDriveMultiLibrarySync") != null;
        }
        catch (System.Security.SecurityException) { return false; }
        catch (UnauthorizedAccessException) { return false; }
        catch (IOException) { return false; }
    }

    private static string FileListText(List<string> paths)
    {
        var text = string.Join("\n", paths.Take(10).Select(p => "  • " + Leaf(p)));
        return paths.Count > 10 ? text + "\n  +" + (paths.Count - 10) + " file khác" : text;
    }

    // Closing the window mid-batch must not strand the batch: hide instead, so it finishes and reports.
    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (e.CloseReason == CloseReason.UserClosing && reviewBusy)
        {
            e.Cancel = true;
            if (Ask("Đang xử lý " + InFlightCount() + " file. Đóng cửa sổ vẫn tiếp tục chạy nền?", AppTitle, MessageBoxIcon.Question, true)) Hide();
        }
        base.OnFormClosing(e);
    }

    // One helper process per selected file, run hidden one after another off the UI thread.
    private void RunReviewBatch(string action, string id, List<string> paths)
    {
        string root;
        roots.TryGetValue(id, out root);
        bool needsLocal = action == "ResolveLocal" || action == "ResolveBoth";
        int total = paths.Count;
        MarkInFlight(id, paths);
        reviewBusy = true;
        ShowComparison();
        compareText.Text = "Đang xử lý " + total + " file…";
        RefreshReview();
        Action<int> progress = done => PostToUi(() => { if (reviewBusy) compareText.Text = "Đang xử lý " + done + "/" + total + " file…"; });
        OffUi(() =>
        {
            // A file with no local copy cannot be kept from this machine; checking needs the library folder.
            var todo = needsLocal ? paths.Where(p => LocalFile(root, p) != null).ToList() : paths.ToList();
            foreach (var path in paths.Except(todo)) ClearInFlight(id, path);
            return RunReviewRequests(action, id, todo, total - todo.Count, progress);
        }, TaskCreationOptions.LongRunning).ContinueWith(t =>
        {
            reviewBusy = false;
            if (IsDisposed) return;
            ForgetState(id);
            RefreshData();
            Tell(t.IsFaulted ? t.Exception.GetBaseException().Message : t.Result);
        }, ui);
    }

    private string RunReviewRequests(string action, string id, List<string> paths, int skipped, Action<int> progress)
    {
        var run = reviewRequest ?? ExecuteReviewRequest;
        bool pausesSync = PausesSync(action);
        // Read before the first helper turns sync off: later helpers find it off and would not turn it back on.
        bool resumeSync = pausesSync && SyncEnabled();
        int ok = 0, failed = skipped, notRun = 0;
        var reasons = new List<string>();
        if (skipped > 0) reasons.Add("không có bản trên máy");
        string syncNote = "";
        try
        {
            for (int i = 0; i < paths.Count; i++)
            {
                var path = paths[i];
                string error;
                // Every helper but the last leaves sync paused, so the supervisor is not restarted
                // (and waited for, up to 3 minutes) between two files of the same batch.
                try { error = run(action, ReviewRequestArgs(action, id, path, pausesSync && i < paths.Count - 1)); }
                finally { ClearInFlight(id, path); }
                if (string.IsNullOrEmpty(error)) ok++; else { failed++; if (!reasons.Contains(error)) reasons.Add(error); }
                try { progress(ok + failed - skipped); }
                catch (InvalidOperationException) { }
                // The supervisor is busy (a forced sync, or a cycle that would not stop): every
                // further file would wait and fail the same way.
                if (error != null && error.Contains("Sync is busy")) { notRun = paths.Count - i - 1; break; }
            }
        }
        finally
        {
            foreach (var path in paths) ClearInFlight(id, path);
            // A batch that stopped early, or a helper killed on timeout (its cleanup never ran),
            // leaves sync off: turn it back on once if it was on before the batch, unless the
            // operator paused sync meanwhile.
            if (resumeSync && !SyncEnabled() && StopKind(Path.Combine(installPath, "libraries", "supervisor.stop")) != "operator")
            {
                var error = run("StartSync", "");
                if (!string.IsNullOrEmpty(error)) syncNote = " Đồng bộ vẫn đang tạm dừng (" + error + ") — bấm Tiếp tục đồng bộ.";
            }
        }
        return "Đã xử lý " + ok + " file" +
            (failed > 0 ? "; " + failed + " file không áp dụng được: " + string.Join("; ", reasons.Take(3)) : "") +
            (notRun > 0 ? "; dừng lô, " + notRun + " file chưa xử lý" : "") + "." + syncNote;
    }

    // The first line of a helper error without the "C:\...\x.ps1 :" prefix PowerShell adds.
    private static string HelperError(string raw)
    {
        var reason = Regex.Replace((raw ?? "").Trim().Split('\n')[0].Trim(), @"^.*\.ps1\s*:\s*", "");
        if (reason.Contains("A forced sync is already running"))
            return "Đồng bộ ép buộc đang chạy (forced-sync.json ghi Đang chạy) nên không gửi thêm yêu cầu. " +
                "Nếu mục Đồng bộ ép buộc báo mất tín hiệu, supervisor sẽ chạy tiếp hoặc đóng lần chạy đó khi chạy lại; thử lại sau khi lần chạy kết thúc.";
        return reason.Length == 0 ? "lỗi không rõ" : reason;
    }

    private string ExecuteReviewRequest(string action, string extra)
    {
        try { RunCapture(action, extra, action == "StartSync" ? 60000 : reviewTimeoutMs); return null; }
        catch (Exception ex) { return HelperError(ex.Message); }
    }

    private void UnignoreSelected()
    {
        var id = SelectedId(); var path = ignoredList.SelectedItem as string;
        if (id == null || path == null) { Tell("Chọn một file trong danh sách bỏ qua."); return; }
        RunAction("UnignorePath", " -LibraryId " + Quote(id) + " -RelativePath " + Quote(path), null, false);
    }

    private void FetchCloudInfo()
    {
        var id = reviewLibraryId; var paths = SelectedReviewPaths();
        if (id == null || paths.Count != 1) return;
        var path = paths[0];
        var key = id + "|" + path;
        cloudInfo[key] = "Bản cloud: đang tải thông tin…";
        ShowComparison();
        cloudInfoButton.Enabled = false;
        OffUi(() => RunCapture("CloudInfo", " -LibraryId " + Quote(id) + " -RelativePath " + Quote(path)))
            .ContinueWith(t =>
            {
                string line;
                if (t.IsFaulted) line = "Bản cloud: không tải được (" + HelperError(t.Exception.GetBaseException().Message) + ")";
                else
                {
                    var info = new JavaScriptSerializer().DeserializeObject(t.Result.Trim().Split('\n').Last()) as IDictionary<string, object>;
                    if (info == null || !string.Equals(Value(info, "Exists"), "True", StringComparison.OrdinalIgnoreCase)) line = "Bản cloud: không có trên cloud.";
                    else
                    {
                        long size; long.TryParse(Value(info, "Size"), out size);
                        var modified = ParseUtc(Value(info, "LastModifiedUtc"));
                        FileInfo local;
                        localInfo.TryGetValue(key, out local);
                        var newer = modified.HasValue && local != null ? (modified.Value > local.LastWriteTimeUtc ? "  (cloud mới hơn)" : "  (máy mới hơn)") : "";
                        var by = Value(info, "ModifiedBy");
                        line = "Bản cloud: " + FormatSize(size) + (modified.HasValue ? " · sửa " + modified.Value.ToLocalTime().ToString("dd/MM/yyyy HH:mm") : "") +
                            (string.IsNullOrEmpty(by) ? "" : " bởi " + by) + newer;
                    }
                }
                cloudInfo[key] = line;
                if (!IsDisposed) { cloudInfoButton.Enabled = true; ShowComparison(); }
            }, ui);
    }

    private void VerifyWrite()
    {
        var id = SelectedId();
        if (id == null) { Tell("Chọn thư viện ở tab Tổng quan trước."); return; }
        if (!Ask("Kiểm tra quyền ghi sẽ tạo một file thử riêng trên thư viện đã chọn rồi xóa nó. Tiếp tục?", "Kiểm tra quyền ghi", MessageBoxIcon.Question, true)) return;
        RunVisibleAction("VerifyWrite", id);
    }

    private string HelperPath { get { return Path.Combine(installPath, "Manage-OneDriveSyncMonitorUi.ps1"); } }
    private static string Quote(string text) { return "\"" + text.Replace("\"", "") + "\""; }
    private static string PowerShellPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell\\v1.0\\powershell.exe"); } }

    private ProcessStartInfo ActionProcess(string action, string extra = "")
    {
        if (!File.Exists(HelperPath)) throw new FileNotFoundException("Thiếu bộ điều khiển UI; hãy cài lại bản mới.", HelperPath);
        return new ProcessStartInfo(PowerShellPath, "-NoProfile -ExecutionPolicy Bypass -File " + Quote(HelperPath) + " -Action " + action + extra)
            { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
              StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8 };
    }

    // Runs a helper action (call it off the UI thread). Both pipes are drained asynchronously so a
    // chatty child cannot fill one and deadlock, and so the timeout really applies: a synchronous
    // ReadToEnd would block until the helper exits, however long that takes.
    private string RunCapture(string action, string extra, int timeoutMs = 60000, string secret = null)
    {
        var start = ActionProcess(action, extra);
        if (secret != null) start.RedirectStandardInput = true;
        using (var process = Process.Start(start))
        {
            if (secret != null) { process.StandardInput.WriteLine(secret); process.StandardInput.Close(); }
            var errorTask = process.StandardError.ReadToEndAsync();
            var outputTask = process.StandardOutput.ReadToEndAsync();
            if (!process.WaitForExit(timeoutMs))
            {
                try { process.Kill(); }
                catch (InvalidOperationException) { } // already exited
                catch (System.ComponentModel.Win32Exception) { }
                try { process.WaitForExit(5000); } catch (SystemException) { }
                throw new TimeoutException("Quá " + (timeoutMs / 60000 > 1 ? timeoutMs / 60000 + " phút" : timeoutMs / 1000 + " giây") +
                    ": helper không phản hồi nên đã bị dừng.");
            }
            // A child the helper started (e.g. the supervisor) may keep the pipes open: bounded wait.
            Task.WaitAll(new Task[] { outputTask, errorTask }, 30000);
            var output = outputTask.IsCompleted ? outputTask.Result : ""; var error = errorTask.IsCompleted ? errorTask.Result : "";
            if (process.ExitCode != 0) throw new InvalidOperationException(string.IsNullOrWhiteSpace(error) ? output : error);
            return output;
        }
    }

    // Runs a hidden helper action off the UI thread, then reports and refreshes on it.
    private void RunAction(string action, string extra = "", string secret = null, bool showResult = true, Action<string> onSuccess = null)
    {
        pendingActions.Add(action);
        lock (inFlightReviews) runningActions++;
        OffUi(() => RunCapture(action, extra, 30000, secret)).ContinueWith(t =>
        {
            lock (inFlightReviews) runningActions--;
            pendingActions.Remove(action);
            if (IsDisposed) return;
            if (t.IsFaulted) Tell(HelperError(t.Exception.GetBaseException().Message), "Thao tác không thành công", MessageBoxIcon.Error);
            else
            {
                if (showResult) Tell(string.IsNullOrWhiteSpace(t.Result) ? "Đã hoàn tất." : t.Result.Trim());
                if (onSuccess != null) onSuccess(t.Result);
            }
            RefreshData();
        }, ui);
    }

    private void RunVisibleAction(string action, string id = null, string path = null)
    {
        if (ForcedSyncBusy()) return;
        try
        {
            var start = ActionProcess(action,
                (id == null ? "" : " -LibraryId " + Quote(id)) +
                (path == null ? "" : " -RelativePath " + Quote(path) + " -ConfirmDirection " + ConfirmDirectionFor(action)));
            start.Arguments = "-NoExit " + start.Arguments;
            start.CreateNoWindow = false;
            start.RedirectStandardOutput = false; start.RedirectStandardError = false;
            start.StandardOutputEncoding = null; start.StandardErrorEncoding = null;
            if (id == null || path == null) { using (Process.Start(start)) { } }
            else
            {
                // The file counts as in progress until its PowerShell window is closed, so a second
                // click or a batch that includes it cannot start a second helper on the same file.
                MarkInFlight(id, new[] { path });
                Process process;
                try { process = Process.Start(start); }
                catch { ClearInFlight(id, path); throw; }
                if (process == null) ClearInFlight(id, path);
                else
                {
                    int helperId = process.Id;
                    var root = installPath;
                    lock (inFlightReviews) visibleHelpers.Add(process);
                    process.Exited += (s, e) =>
                    {
                        // A window closed mid-action never ran its cleanup: lift the pause it owned.
                        ResumeOwnedPause(root, helperId);
                        ClearInFlight(id, path);
                        lock (inFlightReviews) visibleHelpers.Remove(process);
                        process.Dispose();
                        PostToUi(() => { ForgetState(id); RefreshData(); });
                    };
                    process.EnableRaisingEvents = true;
                }
                RefreshReview();
            }
            Tell("Đã mở cửa sổ PowerShell để thực hiện. Xem kết quả trong cửa sổ đó, rồi bấm Làm mới.");
        }
        catch (Exception ex) { Tell(ex.Message, "Không mở được thao tác", MessageBoxIcon.Error); }
    }

    // A pause written as "interactive <pid>" by a helper that pid owns. When that process is
    // gone (or exiting) without lifting it, sync is turned back on through the helper.
    internal static bool ResumeOwnedPause(string installPath, int ownerId)
    {
        try
        {
            var text = ReadSharedText(Path.Combine(installPath, "libraries", "supervisor.stop"));
            var match = Regex.Match(text, @"^\s*interactive\s+(\d+)");
            if (!match.Success || match.Groups[1].Value != ownerId.ToString(CultureInfo.InvariantCulture)) return false;
            var helper = Path.Combine(installPath, "Manage-OneDriveSyncMonitorUi.ps1");
            if (!File.Exists(helper)) return false;
            using (Process.Start(new ProcessStartInfo(PowerShellPath, "-NoProfile -ExecutionPolicy Bypass -File " + Quote(helper) + " -Action StartSync")
                { UseShellExecute = false, CreateNoWindow = true })) { }
            return true;
        }
        catch (IOException) { return false; }
        catch (UnauthorizedAccessException) { return false; }
        catch (System.ComponentModel.Win32Exception) { return false; }
    }

    // The pause button follows the request: pause when sync runs; otherwise (paused, pausing
    // after the current cycle, or stopped) turn it back on.
    private void ToggleSync()
    {
        var s = lastSnapshot;
        if (s == null) return;
        bool pause = s.StopKind == null && (s.SupervisorRunning || s.ProcessesUnknown);
        if (!pause && s.StopKind == "interactive" && ActionsInFlight() > 0)
        {
            Tell("Đồng bộ đang tạm dừng cho thao tác xử lý file. Đồng bộ tự chạy lại khi thao tác xong.");
            return;
        }
        var question = pause ? "Tạm dừng đồng bộ cho tài khoản Windows này?\n\nChu kỳ đang chạy làm xong rồi mới dừng." :
            s.SupervisorRunning ? "Hủy yêu cầu tạm dừng và tiếp tục đồng bộ?" : "Tiếp tục đồng bộ cho tài khoản Windows này?";
        if (!Ask(question, "Đồng bộ", MessageBoxIcon.Question, true)) return;
        RunAction(pause ? "StopSync" : "StartSync", "", null, false);
    }

    private void TogglePreference(string name, string title)
    {
        string property = name == "Email" ? "NotifyItEmailEnabled" : name == "AutoUpdate" ? "AutoUpdateEnabled" : name == "StallRestart" ? "StallRestartEnabled" : "SafeRecoveryEnabled";
        bool next = !ConfigFlag(lastSnapshot == null ? null : lastSnapshot.Config, property);
        if (!Ask((next ? "Bật " : "Tắt ") + title + "?", "Xác nhận thiết lập", MessageBoxIcon.Question, true)) return;
        RunAction("SetPreference", " -Name " + name + " -Value " + (next ? "true" : "false"), null, false);
    }

    private void SendTestAlert()
    {
        if (!Ask("Gửi một cảnh báo thử qua Power Automate? Nếu email IT đang bật, IT cũng sẽ nhận thư thử.", "Gửi cảnh báo thử", MessageBoxIcon.Question, false)) return;
        RunAction("TestAlert");
    }

    private TextBox PatternRow(FlowLayoutPanel stack, string title)
    {
        var row = ActionRow(); row.Width = 900;
        row.Controls.Add(new Label { Text = title, Width = 215, Margin = new Padding(4, 12, 4, 0) });
        var box = new TextBox { Width = 620, Margin = new Padding(4, 8, 4, 4) };
        row.Controls.Add(box);
        stack.Controls.Add(row);
        return box;
    }

    private static int NumberSetting(IDictionary<string, object> config, string name, int min, int max, int fallback)
    {
        int value;
        return int.TryParse(Value(config, name), out value) && value >= min && value <= max ? value : fallback;
    }

    private static string ListSetting(IDictionary<string, object> config, string name, string fallback)
    {
        object raw;
        if (config == null || !config.TryGetValue(name, out raw) || raw == null) return fallback;
        var list = raw as IEnumerable;
        var text = raw is string || list == null ? Convert.ToString(raw) : string.Join(", ", list.Cast<object>().Select(x => Convert.ToString(x)));
        return string.IsNullOrWhiteSpace(text) ? fallback : text;
    }

    private void SaveSyncOptions()
    {
        var options = new Dictionary<string, object> {
            { "HandoffMinutes", (int)handoffMinutes.Value }, { "TransferThreads", (int)transferThreads.Value }, { "EndOfDayHour", (int)endOfDayHour.Value },
            { "ExcludedPatterns", excludedPatterns.Text }, { "EndOfDayExtensions", endOfDayExtensions.Text }, { "PriorityExtensions", priorityExtensions.Text } };
        RunAction("SetSyncOptions", "", new JavaScriptSerializer().Serialize(options), false, output => loadSettingsInputs = true);
    }

    private void SaveForcedSchedule()
    {
        var time = forcedTimeBox.Text.Trim();
        if (!Regex.IsMatch(time, @"^([01]\d|2[0-3]):[0-5]\d$")) { Tell("Giờ chạy phải có dạng HH:mm, ví dụ 05:00."); return; }
        var enabled = forcedEnabledBox.Checked ? "true" : "false";
        RunAction("SetPreference", " -Name ForcedSync -Value " + enabled, null, false, first =>
            RunAction("SetPreference", " -Name ForcedSyncTime -Value " + time, null, false, second =>
            {
                loadSettingsInputs = true;
                Tell(forcedEnabledBox.Checked ? "Đã lưu: đồng bộ ép buộc mỗi ngày lúc " + time + "." : "Đã tắt đồng bộ ép buộc hằng ngày.");
            }));
    }

    private void SaveMachineName()
    {
        var value = machineLabel.Text.Trim();
        if (!Regex.IsMatch(value, @"^[\p{L}\p{N}_.-]{1,64}$")) { Tell("Tên máy phải dài 1–64 ký tự: chữ, số, dấu chấm, gạch ngang hoặc gạch dưới."); return; }
        RunAction("SetPreference", " -Name ComputerName -Value " + Quote(value), null, true, output => loadSettingsInputs = true);
    }

    private void SaveWebhook()
    {
        var url = webhookInput.Text.Trim();
        Uri parsed;
        if (!Uri.TryCreate(url, UriKind.Absolute, out parsed) || parsed.Scheme != "https" || !string.IsNullOrEmpty(parsed.UserInfo))
        { Tell("Dán URL HTTPS đầy đủ từ Power Automate."); return; }
        RunAction("SetWebhook", "", url, true, output => webhookInput.Clear());
    }

    private void ClearWebhook()
    {
        if (!Ask("Xóa webhook đã lưu? App sẽ không gửi cảnh báo ra ngoài cho đến khi có URL mới.", "Xóa webhook", MessageBoxIcon.Warning, false)) return;
        RunAction("ClearWebhook");
    }
}
