using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

internal sealed partial class DashboardForm
{
    // Review panel (Tổng quan, right side): files that need the user's decision.
    private Label reviewTitle;
    private DataGridView reviewGrid;
    private Label compareText;
    private Button keepBothButton, keepLocalButton, keepCloudButton, ignoreButton, cloudInfoButton, openReviewLocal;
    private string reviewLibraryId;
    private bool reviewRestoring, reviewBusy;
    // Test hooks: replace the helper call and the "is sync enabled" probe.
    private Func<string, string, string> reviewRequest = null;
    private Func<bool> syncEnabledProbe = null;
    private int reviewTimeoutMs = 30 * 60 * 1000;
    private readonly Dictionary<string, string> cloudInfo = new Dictionary<string, string>();
    // Files with a helper still running ("libraryId|path"). Static so a dashboard reopened
    // while a batch or a PowerShell window is still working cannot submit the same file again.
    private static readonly HashSet<string> inFlightReviews = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private static readonly List<Process> visibleHelpers = new List<Process>();

    // Queue tab.
    private TabPage queueTab, logTab, settingsTab;
    private DataGridView queueGrid;
    private Label queueSummary;
    private TextBox queueSearch;
    private string selectedPendingPath;

    // Settings tab.
    private Label configSummary;
    private TextBox machineLabel;
    private TextBox webhookInput;
    private Button emailButton, updateButton, recoveryButton, stallRestartButton;
    private Label ignoredTitle;
    private ListBox ignoredList;
    private Label versionLabel;
    private NumericUpDown handoffMinutes, transferThreads, endOfDayHour;
    private TextBox excludedPatterns, endOfDayExtensions, priorityExtensions;
    private const string DefaultExcluded = "*.dwl, *.dwl2, *.lck, ~$*, *.tmp, Thumbs.db, *.nwc";
    private const string DefaultEndOfDay = ".bak, .sv$, .mdf, .ldf";
    private const string DefaultPriority = ".dwg, .dwt, .dxf, .dws, .rvt, .rfa, .rte, .nwd, .nwf, .ifc, .dgn, .step, .stp, .sldprt, .sldasm, .xlsx, .xlsm, .xls, .docx, .doc, .pdf, .pptx";

    // Log tab.
    private TextBox logText;
    private ComboBox logSource;
    private CheckBox errorsOnly;

    private bool isRefreshingOperations;
    private readonly Dictionary<string, KeyValuePair<DateTime, IDictionary<string, object>>> stateCache =
        new Dictionary<string, KeyValuePair<DateTime, IDictionary<string, object>>>();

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
        openReviewLocal = ActionButton("Mở trên máy", (s, e) => OpenLibraryFile(SelectedReviewPaths().FirstOrDefault()), 105);
        foreach (var b in new[] { keepBothButton, keepLocalButton, keepCloudButton, ignoreButton, cloudInfoButton, openReviewLocal }) buttons.Controls.Add(b);
        panel.Controls.Add(reviewGrid);
        panel.Controls.Add(reviewTitle);
        panel.Controls.Add(compareText);
        panel.Controls.Add(buttons);
        ShowComparison();
        return panel;
    }

    private void InitializeOperationsTabs(TabControl tabs)
    {
        queueTab = new TabPage("Hàng đợi") { BackColor = Color.White, Padding = new Padding(10) };
        queueSummary = new Label { Dock = DockStyle.Top, Height = 28, ForeColor = Color.FromArgb(75, 91, 109),
            Text = "File đang chờ đồng bộ của thư viện đang chọn. Đang chờ không phải là lỗi." };
        queueGrid = NewGrid();
        queueGrid.Columns.Add("File", "File");
        queueGrid.Columns.Add("Folder", "Thư mục");
        queueGrid.Columns.Add("Baseline", "Mốc");
        queueGrid.Columns.Add("Local", "Trên máy");
        queueGrid.Columns.Add("Modified", "Sửa lúc");
        queueGrid.Columns[0].FillWeight = 200; queueGrid.Columns[1].FillWeight = 260; queueGrid.Columns[2].FillWeight = 85;
        queueGrid.Columns[3].FillWeight = 90; queueGrid.Columns[4].FillWeight = 110;
        queueGrid.SelectionChanged += (s, e) => selectedPendingPath = queueGrid.SelectedRows.Count > 0 ? queueGrid.SelectedRows[0].Tag as string : null;
        var queueActions = ActionRow();
        queueActions.Controls.Add(new Label { Text = "Tìm:", AutoSize = true, Margin = new Padding(4, 12, 0, 0) });
        queueSearch = new TextBox { Width = 260, Margin = new Padding(4, 8, 4, 4) };
        queueSearch.TextChanged += (s, e) => RefreshQueue();
        queueActions.Controls.Add(queueSearch);
        queueActions.Controls.Add(ActionButton("Làm mới", (s, e) => { stateCache.Clear(); RefreshQueue(); }, 95));
        queueActions.Controls.Add(ActionButton("Mở trên máy", (s, e) => OpenLibraryFile(selectedPendingPath), 115));
        queueTab.Controls.Add(queueGrid);
        queueTab.Controls.Add(queueActions);
        queueTab.Controls.Add(queueSummary);
        tabs.TabPages.Add(queueTab);

        logTab = new TabPage("Nhật ký") { BackColor = Color.White, Padding = new Padding(10) };
        logText = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both,
            WordWrap = false, Font = new Font("Consolas", 9F), BackColor = Color.FromArgb(249, 251, 253) };
        var logActions = ActionRow();
        logSource = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 230, Margin = new Padding(4, 8, 4, 4) };
        logSource.Items.AddRange(new object[] { "Đồng bộ (cloud-backup.log)", "Monitor (monitor.log)", "Lỗi bộ đồng bộ (supervisor-error.log)" });
        logSource.SelectedIndex = 0;
        logSource.SelectedIndexChanged += (s, e) => RefreshLog();
        errorsOnly = new CheckBox { Text = "Chỉ lỗi và cảnh báo", AutoSize = true, Margin = new Padding(10, 11, 4, 4) };
        errorsOnly.CheckedChanged += (s, e) => RefreshLog();
        logActions.Controls.Add(logSource);
        logActions.Controls.Add(errorsOnly);
        logActions.Controls.Add(ActionButton("Làm mới", (s, e) => RefreshLog(), 95));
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
        optionsRow.Controls.Add(ActionButton("Lưu thiết lập đồng bộ", (s, e) => SaveSyncOptions(), 180));
        optionsRow.Controls.Add(ActionButton("Khôi phục mặc định", (s, e) => { handoffMinutes.Value = 10; transferThreads.Value = 4; endOfDayHour.Value = 18; excludedPatterns.Text = DefaultExcluded; endOfDayExtensions.Text = DefaultEndOfDay; priorityExtensions.Text = DefaultPriority; }, 160));
        stack.Controls.Add(optionsRow);
        stack.Controls.Add(Note("Đăng nhập và kiểm tra quyền ghi mở cửa sổ PowerShell để bạn xác nhận tài khoản. Đồng bộ tạm dừng trong lúc thao tác rồi tự chạy lại.", 36));

        stack.Controls.Add(SectionTitle("THÔNG BÁO"));
        var alertRow = ActionRow(); alertRow.Width = 900;
        emailButton = ActionButton("Email IT: —", (s, e) => TogglePreference("Email", "email IT"), 140);
        alertRow.Controls.Add(emailButton);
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
        machineRow.Controls.Add(ActionButton("Lưu tên máy", (s, e) => SaveMachineName(), 110));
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
        systemRow.Controls.Add(updateButton); systemRow.Controls.Add(recoveryButton); systemRow.Controls.Add(stallRestartButton);
        systemRow.Controls.Add(ActionButton("Mở thư mục cấu hình", (s, e) => OpenPath(installPath), 170));
        stack.Controls.Add(systemRow);
        versionLabel = Note("", 24);
        stack.Controls.Add(versionLabel);

        settingsTab.Controls.Add(stack);
        tabs.TabPages.Add(settingsTab);

        tabs.SelectedIndexChanged += (s, e) => RefreshVisibleTab();
    }

    // ---- JSON and path helpers -------------------------------------------------

    // A runaway writer once produced a 1.28 GB status.json; parsing that on the UI thread every
    // 10 seconds froze the window and ran out of memory. Oversized files are skipped instead.
    private const long JsonSizeLimit = 50L * 1024 * 1024;
    private const long StateJsonSizeLimit = 400L * 1024 * 1024;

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

    private object ReadJsonValue(string path)
    {
        if (!File.Exists(path)) return null;
        if (OversizeJsonWarning(path) != null) return null;
        // PowerShell rewrites these files while the UI polls them: a torn file or sharing
        // violation must read as "no data this tick", not crash the tray on a UI click.
        try { return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.DeserializeObject(File.ReadAllText(path)); }
        catch (OutOfMemoryException) { return null; }
        catch (IOException) { return null; }
        catch (ArgumentException) { return null; }
        catch (InvalidOperationException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
    }

    private IDictionary<string, object> ReadJson(string path)
    {
        return ReadJsonValue(path) as IDictionary<string, object>;
    }

    private static List<string> StringList(object raw)
    {
        var items = raw as IEnumerable;
        if (items == null || raw is string) return new List<string>();
        return items.Cast<object>().Select(x => Convert.ToString(x)).Where(x => !string.IsNullOrWhiteSpace(x)).ToList();
    }

    private IDictionary<string, object> LibraryState(string id)
    {
        var path = Path.Combine(installPath, "libraries", id, "state.json");
        if (!File.Exists(path)) return null;
        var stamp = File.GetLastWriteTimeUtc(path);
        KeyValuePair<DateTime, IDictionary<string, object>> cached;
        bool hasCached = stateCache.TryGetValue(id, out cached);
        if (hasCached && cached.Key == stamp) return cached.Value;
        // The supervisor replaces this file often; retry briefly instead of showing an empty list.
        IDictionary<string, object> state = null;
        for (int attempt = 0; attempt < 4 && state == null; attempt++)
        {
            if (attempt > 0) System.Threading.Thread.Sleep(60);
            state = ReadJson(path);
        }
        if (state == null) return hasCached ? cached.Value : null;
        // state.json can be tens of MB: keep only the library being looked at in memory.
        if (!stateCache.ContainsKey(id)) stateCache.Clear();
        stateCache[id] = new KeyValuePair<DateTime, IDictionary<string, object>>(stamp, state);
        return state;
    }

    // status.json is only rewritten when a library finishes its cycle, which can take minutes.
    // A manual resolve or ignore changes state.json/ignored.json immediately, so count from those.
    // Only called for the selected library: parsing every library's state.json froze the UI.
    private int EffectiveReviewCount(string id, int reported)
    {
        if (reported <= 0) return reported;
        var state = LibraryState(id);
        object reviewRaw;
        if (state == null || !state.TryGetValue("ReviewPaths", out reviewRaw)) return reported;
        var ignored = IgnoredPaths(id);
        return StringList(reviewRaw).Where(p => !ignored.Contains(p)).Distinct(StringComparer.OrdinalIgnoreCase).Count();
    }

    private HashSet<string> IgnoredPaths(string id)
    {
        return new HashSet<string>(StringList(ReadJsonValue(Path.Combine(installPath, "libraries", id, "ignored.json"))), StringComparer.OrdinalIgnoreCase);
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

    private FileInfo LocalFile(string id, string relative)
    {
        string full, ioFull;
        if (id == null || relative == null || !roots.ContainsKey(id) || !TryResolveLibraryLocalPath(roots[id], relative, out full, out ioFull)) return null;
        try { return File.Exists(ioFull) ? new FileInfo(ioFull) : null; } catch { return null; }
    }

    private void OpenLibraryFile(string relative)
    {
        var id = SelectedId();
        if (id == null || relative == null || !roots.ContainsKey(id)) return;
        string full, ioFull;
        if (!TryResolveLibraryLocalPath(roots[id], relative, out full, out ioFull)) return;
        OpenPath(File.Exists(ioFull) ? full : ParentLocalPath(full));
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

    private bool ConfigFlag(string name)
    {
        var config = ReadJson(Path.Combine(installPath, "config.json"));
        object value;
        try { return config != null && config.TryGetValue(name, out value) && value != null && Convert.ToBoolean(value); }
        catch (FormatException) { return false; }
        catch (InvalidCastException) { return false; }
    }

    // ---- Refresh -----------------------------------------------------------------

    private void RefreshOperationsData()
    {
        if (isRefreshingOperations) return;
        isRefreshingOperations = true;
        try { RefreshVisibleTab(); }
        finally { isRefreshingOperations = false; }
    }

    // Only the visible tab is rebuilt on each 10-second tick: parsing a large state file
    // for a hidden queue grid would make the whole window sluggish.
    private void RefreshVisibleTab()
    {
        if (tabs.SelectedTab == queueTab) RefreshQueue();
        else if (tabs.SelectedTab == logTab) RefreshLog();
        else if (tabs.SelectedTab == settingsTab) RefreshSettings();
    }

    private void RefreshSettings()
    {
        try
        {
            var config = ReadJson(Path.Combine(installPath, "config.json"));
            bool mail = ConfigFlag("NotifyItEmailEnabled"), updates = ConfigFlag("AutoUpdateEnabled"), recovery = ConfigFlag("SafeRecoveryEnabled");
            emailButton.Text = "Email IT: " + (mail ? "bật" : "tắt");
            updateButton.Text = "Tự cập nhật: " + (updates ? "bật" : "tắt");
            recoveryButton.Text = "Tự khắc phục: " + (recovery ? "bật" : "tắt");
            stallRestartButton.Text = "Tự khởi động lại OneDrive khi kẹt: " + (ConfigFlag("StallRestartEnabled") ? "bật" : "tắt");
            var configured = !string.IsNullOrWhiteSpace(Value(config, "WebhookUrlProtected")) || !string.IsNullOrWhiteSpace(Value(config, "WebhookUrl"));
            configSummary.Text = "Webhook: " + (configured ? "đã lưu (mã hóa cho tài khoản Windows này)" : "chưa thiết lập") + "  ·  Email IT: " + (mail ? "bật" : "tắt");
            if (!machineLabel.Focused) machineLabel.Text = Value(config, "ComputerName");
            if (!handoffMinutes.Focused) handoffMinutes.Value = NumberSetting(config, "HandoffMinutes", 1, 240, 10);
            if (!transferThreads.Focused) transferThreads.Value = NumberSetting(config, "TransferThreads", 1, 8, 4);
            if (!endOfDayHour.Focused) endOfDayHour.Value = NumberSetting(config, "EndOfDayHour", 0, 23, 18);
            if (!excludedPatterns.Focused) excludedPatterns.Text = ListSetting(config, "ExcludedPatterns", DefaultExcluded);
            if (!endOfDayExtensions.Focused) endOfDayExtensions.Text = ListSetting(config, "EndOfDayExtensions", DefaultEndOfDay);
            if (!priorityExtensions.Focused) priorityExtensions.Text = ListSetting(config, "PriorityExtensions", DefaultPriority);
            versionLabel.Text = "Phiên bản " + Value(ReadJson(Path.Combine(installPath, "version.json")), "version") + "  ·  Dữ liệu: " + installPath;

            var id = SelectedId();
            var previous = ignoredList.SelectedItem as string;
            ignoredList.Items.Clear();
            if (id == null) { ignoredTitle.Text = "Chọn một thư viện ở tab Tổng quan."; return; }
            var ignored = IgnoredPaths(id).OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToList();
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
        bool sameLibrary = id != null && id == reviewLibraryId;
        var keepSelected = new HashSet<string>(sameLibrary ? SelectedRowPaths() : new List<string>(), StringComparer.Ordinal);
        var currentRow = sameLibrary ? reviewGrid.CurrentRow : null;
        var keepCurrent = currentRow == null ? null : currentRow.Tag as string;
        int firstIndex = sameLibrary && reviewGrid.Rows.Count > 0 ? reviewGrid.FirstDisplayedScrollingRowIndex : -1;
        var keepFirst = firstIndex >= 0 && firstIndex < reviewGrid.Rows.Count ? reviewGrid.Rows[firstIndex].Tag as string : null;
        reviewRestoring = true;
        reviewGrid.Rows.Clear();
        reviewLibraryId = id;
        if (id == null) { reviewRestoring = false; reviewTitle.Text = "File cần xử lý"; ShowComparison(); return; }
        try
        {
            var state = LibraryState(id);
            object reviewRaw, reasonsRaw;
            var reviewPaths = state != null && state.TryGetValue("ReviewPaths", out reviewRaw) ? StringList(reviewRaw) : new List<string>();
            var reasons = state != null && state.TryGetValue("ReviewReasons", out reasonsRaw) ? reasonsRaw as IDictionary<string, object> : null;
            var ignored = IgnoredPaths(id);
            foreach (var path in reviewPaths.Where(p => !ignored.Contains(p)).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                object reason = null;
                if (reasons != null) reasons.TryGetValue(path, out reason);
                bool busy = IsInFlight(id, path);
                int index = reviewGrid.Rows.Add(Leaf(path), Folder(path), busy ? "Đang xử lý…" : FriendlyReason(Convert.ToString(reason)));
                reviewGrid.Rows[index].Tag = path;
                reviewGrid.Rows[index].Cells[2].ToolTipText = Convert.ToString(reason);
                if (busy) reviewGrid.Rows[index].DefaultCellStyle.ForeColor = Color.Gray;
            }
            var stateWarning = state == null ? OversizeJsonWarning(Path.Combine(installPath, "libraries", id, "state.json")) : null;
            reviewTitle.Text = stateWarning != null ? stateWarning :
                reviewGrid.Rows.Count == 0 ? "Không có file cần xử lý" : "File cần xử lý (" + reviewGrid.Rows.Count + ")";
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
        catch (Exception ex) { reviewTitle.Text = "Không đọc được danh sách: " + ex.Message; }
        reviewRestoring = false;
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

    private void ShowComparison()
    {
        if (compareText == null) return;
        var id = SelectedId();
        var paths = id == null ? new List<string>() : SelectedReviewPaths();
        bool any = paths.Count > 0 && !reviewBusy;
        foreach (var b in new[] { keepBothButton, keepLocalButton, keepCloudButton, ignoreButton }) b.Enabled = any;
        cloudInfoButton.Enabled = openReviewLocal.Enabled = any && paths.Count == 1;
        if (reviewBusy) return;
        if (paths.Count == 0 && id != null && reviewGrid.SelectedRows.Count > 0) { compareText.Text = "File đã chọn đang được xử lý. Chờ xong rồi bấm Làm mới."; return; }
        if (paths.Count == 0) { compareText.Text = "Chọn một file để so sánh bản máy và bản cloud."; return; }
        if (paths.Count > 1) { compareText.Text = "Đã chọn " + paths.Count + " file. Nút bên dưới áp dụng cho tất cả file đã chọn."; return; }
        var path = paths[0];
        var local = LocalFile(id, path);
        keepLocalButton.Enabled = local != null;
        keepBothButton.Enabled = local != null;
        var localLine = local == null ? "Bản máy: không có trên máy." :
            "Bản máy: " + FormatSize(local.Length) + " · sửa " + local.LastWriteTime.ToString("dd/MM/yyyy HH:mm");
        string cloud;
        var cloudLine = cloudInfo.TryGetValue(id + "|" + path, out cloud) ? cloud : "Bản cloud: bấm \"Xem bản cloud\" để tải thông tin.";
        compareText.Text = localLine + Environment.NewLine + cloudLine;
    }

    private void RefreshQueue()
    {
        if (queueGrid == null) return;
        var id = SelectedId();
        var oldPath = selectedPendingPath;
        queueGrid.Rows.Clear();
        selectedPendingPath = null;
        if (id == null || !roots.ContainsKey(id)) { queueSummary.Text = "Chọn thư viện ở tab Tổng quan để xem file đang chờ."; return; }
        try
        {
            var state = LibraryState(id);
            var stateWarning = state == null ? OversizeJsonWarning(Path.Combine(installPath, "libraries", id, "state.json")) : null;
            if (stateWarning != null) { queueSummary.Text = stateWarning; return; }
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
                var local = LocalFile(id, path);
                int index = queueGrid.Rows.Add(Leaf(path), Folder(path), baseline ? "Đã theo dõi" : "Chưa có",
                    local == null ? "Không có sẵn" : "Có file", local == null ? "—" : local.LastWriteTime.ToString("dd/MM HH:mm"));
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

    private void RefreshLog()
    {
        try
        {
            var path = LogPath();
            if (!File.Exists(path)) { logText.Text = "Chưa có " + Path.GetFileName(path); return; }
            string[] lines;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var reader = new StreamReader(stream))
                lines = reader.ReadToEnd().Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            IEnumerable<string> shown = lines;
            if (errorsOnly.Checked) shown = lines.Where(l => Regex.IsMatch(l, @"(?i)\b(error|warn|warning|fail|failed|blocked|review)\b"));
            var list = shown.ToList();
            logText.Lines = list.Skip(Math.Max(0, list.Count - 300)).ToArray();
            logText.SelectionStart = logText.TextLength;
            logText.ScrollToCaret();
        }
        catch (Exception ex) { logText.Text = "Không đọc được log: " + ex.Message; }
    }

    // ---- Actions -----------------------------------------------------------------

    private void ResolveSelected(string action)
    {
        var id = SelectedId(); var paths = SelectedReviewPaths();
        if (id == null || paths.Count == 0 || reviewBusy) { MessageBox.Show("Chọn một file cần xử lý trước."); return; }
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
        var defaultButton = action == "ResolveBoth" ? MessageBoxDefaultButton.Button1 : MessageBoxDefaultButton.Button2;
        if (MessageBox.Show(message, "Xác nhận xử lý file", MessageBoxButtons.YesNo, icon, defaultButton) != DialogResult.Yes) return;
        if (many) RunReviewBatch(action, id, paths); else RunVisibleAction(action, id, paths[0]);
    }

    private void IgnoreSelected()
    {
        var id = SelectedId(); var paths = SelectedReviewPaths();
        if (id == null || paths.Count == 0 || reviewBusy) return;
        bool many = paths.Count > 1;
        if (MessageBox.Show((many ? "Bỏ qua " + paths.Count + " file đã chọn?\n" + FileListText(paths) : "Bỏ qua file này?\n" + paths[0]) +
            "\n\nApp sẽ không đồng bộ " + (many ? "các file này" : "file này") + " nữa (cả hai bản giữ nguyên). Có thể đồng bộ lại trong Cài đặt → Danh sách bỏ qua.",
            "Bỏ qua file", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        if (many) RunReviewBatch("IgnorePath", id, paths);
        else if (RunAction("IgnorePath", ReviewRequestArgs("IgnorePath", id, paths[0]), null, false)) { stateCache.Remove(id); RefreshData(); }
    }

    private static string ConfirmDirectionFor(string action)
    {
        return action == "ResolveLocal" ? "LocalToCloud" : action == "ResolveCloud" ? "CloudToLocal" : "KeepBoth";
    }

    private static string ReviewRequestArgs(string action, string id, string path)
    {
        return ReviewRequestArgs(action, id, path, false);
    }

    private static string ReviewRequestArgs(string action, string id, string path, bool keepSyncPaused)
    {
        return " -LibraryId " + Quote(id) + " -RelativePath " + Quote(path) + (action == "IgnorePath" ? "" : " -ConfirmDirection " + ConfirmDirectionFor(action)) +
            (keepSyncPaused ? " -KeepSyncPaused" : "");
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
            if (MessageBox.Show("Đang xử lý " + InFlightCount() + " file. Đóng cửa sổ vẫn tiếp tục chạy nền?", "OneDrive Sync Monitor",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes) Hide();
        }
        base.OnFormClosing(e);
    }

    // One helper process per selected file, run hidden one after another so a failure on one file never stops the rest.
    private void RunReviewBatch(string action, string id, List<string> paths)
    {
        var needsLocal = action == "ResolveLocal" || action == "ResolveBoth";
        var todo = needsLocal ? paths.Where(p => LocalFile(id, p) != null).ToList() : paths.ToList();
        int skipped = paths.Count - todo.Count;
        MarkInFlight(id, todo);
        reviewBusy = true;
        ShowComparison();
        compareText.Text = "Đang xử lý " + todo.Count + " file…";
        Action<int> progress = done => PostToUi(() => { if (reviewBusy) compareText.Text = "Đang xử lý " + done + "/" + todo.Count + " file…"; });
        Task.Factory.StartNew(() => RunReviewRequests(action, id, todo, skipped, progress), TaskCreationOptions.LongRunning)
            .ContinueWith(t =>
            {
                reviewBusy = false;
                if (IsDisposed) return;
                stateCache.Remove(id);
                RefreshData();
                MessageBox.Show(t.IsFaulted ? t.Exception.GetBaseException().Message : t.Result, "OneDrive Sync Monitor", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }, TaskScheduler.FromCurrentSynchronizationContext());
    }

    private string RunReviewRequests(string action, string id, List<string> paths, int skipped, Action<int> progress)
    {
        var run = reviewRequest ?? ExecuteReviewRequest;
        bool pausesSync = PausesSync(action);
        // Read before the first helper turns sync off: later helpers find it off and would not turn it back on.
        bool resumeSync = pausesSync && SyncEnabled();
        int ok = 0, failed = skipped;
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
            }
        }
        finally
        {
            foreach (var path in paths) ClearInFlight(id, path);
            // A batch that stopped early, or a helper killed on timeout (its cleanup never ran),
            // leaves sync off: turn it back on once if it was on before the batch.
            if (resumeSync && !SyncEnabled())
            {
                var error = run("StartSync", "");
                if (!string.IsNullOrEmpty(error)) syncNote = " Đồng bộ vẫn đang tạm dừng (" + error + ") — bấm Tiếp tục đồng bộ.";
            }
        }
        return "Đã xử lý " + ok + " file" +
            (failed > 0 ? "; " + failed + " file không áp dụng được: " + string.Join("; ", reasons.Take(3)) : "") + "." + syncNote;
    }

    private string ExecuteReviewRequest(string action, string extra)
    {
        try { RunCapture(action, extra, action == "StartSync" ? 60000 : reviewTimeoutMs); return null; }
        catch (Exception ex)
        {
            var reason = Regex.Replace(ex.Message.Trim().Split('\n')[0].Trim(), @"^.*\.ps1\s*:\s*", "");
            return reason.Length == 0 ? "lỗi không rõ" : reason;
        }
    }

    private void UnignoreSelected()
    {
        var id = SelectedId(); var path = ignoredList.SelectedItem as string;
        if (id == null || path == null) { MessageBox.Show("Chọn một file trong danh sách bỏ qua."); return; }
        if (RunAction("UnignorePath", " -LibraryId " + Quote(id) + " -RelativePath " + Quote(path), null, false)) RefreshSettings();
    }

    private void FetchCloudInfo()
    {
        var id = SelectedId(); var paths = SelectedReviewPaths();
        if (id == null || paths.Count != 1) return;
        var path = paths[0];
        var key = id + "|" + path;
        cloudInfo[key] = "Bản cloud: đang tải thông tin…";
        ShowComparison();
        cloudInfoButton.Enabled = false;
        Task.Factory.StartNew(() => RunCapture("CloudInfo", " -LibraryId " + Quote(id) + " -RelativePath " + Quote(path)))
            .ContinueWith(t =>
            {
                string line;
                if (t.IsFaulted) line = "Bản cloud: không tải được (" + t.Exception.GetBaseException().Message.Trim() + ")";
                else
                {
                    var info = new JavaScriptSerializer().DeserializeObject(t.Result.Trim().Split('\n').Last()) as IDictionary<string, object>;
                    if (info == null || !string.Equals(Value(info, "Exists"), "True", StringComparison.OrdinalIgnoreCase)) line = "Bản cloud: không có trên cloud.";
                    else
                    {
                        long size; long.TryParse(Value(info, "Size"), out size);
                        var modified = ParseUtc(Value(info, "LastModifiedUtc"));
                        var local = LocalFile(id, path);
                        var newer = modified.HasValue && local != null ? (modified.Value > local.LastWriteTimeUtc ? "  (cloud mới hơn)" : "  (máy mới hơn)") : "";
                        var by = Value(info, "ModifiedBy");
                        line = "Bản cloud: " + FormatSize(size) + (modified.HasValue ? " · sửa " + modified.Value.ToLocalTime().ToString("dd/MM/yyyy HH:mm") : "") +
                            (string.IsNullOrEmpty(by) ? "" : " bởi " + by) + newer;
                    }
                }
                cloudInfo[key] = line;
                if (!IsDisposed) { cloudInfoButton.Enabled = true; ShowComparison(); }
            }, TaskScheduler.FromCurrentSynchronizationContext());
    }

    private void VerifyWrite()
    {
        var id = SelectedId();
        if (id == null) { MessageBox.Show("Chọn thư viện ở tab Tổng quan trước."); return; }
        if (MessageBox.Show("Kiểm tra quyền ghi sẽ tạo một file thử riêng trên thư viện đã chọn rồi xóa nó. Tiếp tục?", "Kiểm tra quyền ghi", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        RunVisibleAction("VerifyWrite", id);
    }

    private string HelperPath { get { return Path.Combine(installPath, "Manage-OneDriveSyncMonitorUi.ps1"); } }
    private static string Quote(string text) { return "\"" + text.Replace("\"", "") + "\""; }

    private ProcessStartInfo ActionProcess(string action, string extra = "")
    {
        if (!File.Exists(HelperPath)) throw new FileNotFoundException("Thiếu bộ điều khiển UI; hãy cài lại bản mới.", HelperPath);
        var ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell\\v1.0\\powershell.exe");
        return new ProcessStartInfo(ps, "-NoProfile -ExecutionPolicy Bypass -File " + Quote(HelperPath) + " -Action " + action + extra)
            { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
              StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8 };
    }

    // Runs a helper action (call it off the UI thread). Both pipes are drained asynchronously so a
    // chatty child cannot fill one and deadlock, and so the timeout really applies: a synchronous
    // ReadToEnd would block until the helper exits, however long that takes.
    private string RunCapture(string action, string extra, int timeoutMs = 60000)
    {
        var start = ActionProcess(action, extra);
        using (var process = Process.Start(start))
        {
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

    private bool RunAction(string action, string extra = "", string secret = null, bool showResult = true)
    {
        try
        {
            var start = ActionProcess(action, extra);
            if (secret != null) start.RedirectStandardInput = true;
            using (var process = Process.Start(start))
            {
                if (secret != null) { process.StandardInput.WriteLine(secret); process.StandardInput.Close(); }
                var errorTask = process.StandardError.ReadToEndAsync();
                var outputTask = process.StandardOutput.ReadToEndAsync();
                if (!process.WaitForExit(30000)) { try { process.Kill(); } catch { } throw new TimeoutException("Thao tác chưa kết thúc sau 30 giây. Kiểm tra log trước khi thử lại."); }
                var output = outputTask.Result; var error = errorTask.Result;
                if (process.ExitCode != 0) throw new InvalidOperationException(string.IsNullOrWhiteSpace(error) ? output : error);
                if (showResult) MessageBox.Show(string.IsNullOrWhiteSpace(output) ? "Đã hoàn tất." : output.Trim(), "OneDrive Sync Monitor", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            RefreshData();
            return true;
        }
        catch (Exception ex) { MessageBox.Show(ex.Message, "Thao tác không thành công", MessageBoxButtons.OK, MessageBoxIcon.Error); return false; }
    }

    private void RunVisibleAction(string action, string id = null, string path = null)
    {
        try
        {
            string confirm = ConfirmDirectionFor(action);
            var start = ActionProcess(action,
                (id == null ? "" : " -LibraryId " + Quote(id)) +
                (path == null ? "" : " -RelativePath " + Quote(path) + " -ConfirmDirection " + confirm));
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
                    lock (inFlightReviews) visibleHelpers.Add(process);
                    process.Exited += (s, e) =>
                    {
                        ClearInFlight(id, path);
                        lock (inFlightReviews) visibleHelpers.Remove(process);
                        process.Dispose();
                        PostToUi(() => { stateCache.Remove(id); RefreshData(); });
                    };
                    process.EnableRaisingEvents = true;
                }
                RefreshReview();
            }
            MessageBox.Show("Đã mở cửa sổ PowerShell để thực hiện. Xem kết quả trong cửa sổ đó, rồi bấm Làm mới.", "OneDrive Sync Monitor");
        }
        catch (Exception ex) { MessageBox.Show(ex.Message, "Không mở được thao tác", MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }

    private void ToggleSync()
    {
        bool running = supervisorRunning();
        if (MessageBox.Show(running ? "Tạm dừng đồng bộ cho tài khoản Windows này?" : "Tiếp tục đồng bộ cho tài khoản Windows này?",
            "Đồng bộ", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        RunAction(running ? "StopSync" : "StartSync", "", null, false);
    }

    private void TogglePreference(string name, string title)
    {
        string property = name == "Email" ? "NotifyItEmailEnabled" : name == "AutoUpdate" ? "AutoUpdateEnabled" : name == "StallRestart" ? "StallRestartEnabled" : "SafeRecoveryEnabled";
        bool next = !ConfigFlag(property);
        if (MessageBox.Show((next ? "Bật " : "Tắt ") + title + "?", "Xác nhận thiết lập", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        if (RunAction("SetPreference", " -Name " + name + " -Value " + (next ? "true" : "false"), null, false)) RefreshSettings();
    }

    private void SendTestAlert()
    {
        if (MessageBox.Show("Gửi một cảnh báo thử qua Power Automate? Nếu email IT đang bật, IT cũng sẽ nhận thư thử.",
            "Gửi cảnh báo thử", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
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
        if (RunAction("SetSyncOptions", "", new JavaScriptSerializer().Serialize(options), false)) RefreshSettings();
    }

    private void SaveMachineName()
    {
        var value = machineLabel.Text.Trim();
        if (!Regex.IsMatch(value, @"^[\p{L}\p{N}_.-]{1,64}$")) { MessageBox.Show("Tên máy phải dài 1–64 ký tự: chữ, số, dấu chấm, gạch ngang hoặc gạch dưới."); return; }
        RunAction("SetPreference", " -Name ComputerName -Value " + Quote(value));
    }

    private void SaveWebhook()
    {
        var url = webhookInput.Text.Trim();
        Uri parsed;
        if (!Uri.TryCreate(url, UriKind.Absolute, out parsed) || parsed.Scheme != "https" || !string.IsNullOrEmpty(parsed.UserInfo))
        { MessageBox.Show("Dán URL HTTPS đầy đủ từ Power Automate."); return; }
        if (RunAction("SetWebhook", "", url)) webhookInput.Clear();
    }

    private void ClearWebhook()
    {
        if (MessageBox.Show("Xóa webhook đã lưu? App sẽ không gửi cảnh báo ra ngoài cho đến khi có URL mới.",
            "Xóa webhook", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        RunAction("ClearWebhook");
    }
}
