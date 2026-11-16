using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Microsoft.Win32;

namespace Excel定时保存桌面;

public partial class MainWindow : Window
{
    private const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string RunName = "Excel定时保存";
    private readonly DispatcherTimer _timer = new() { Interval = TimeSpan.FromSeconds(1) };
    private readonly string _settingsPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Excel定时保存", "settings.json");
    private Settings _settings = new();
    private DateTime? _lastIntervalRun;
    private string? _lastDailyRun;
    private bool _running, _loading = true;

    public MainWindow() { InitializeComponent(); _timer.Tick += Timer_Tick; LoadSettings(); }

    private void LoadSettings()
    {
        _loading = true;
        try { if (File.Exists(_settingsPath)) _settings = JsonSerializer.Deserialize<Settings>(File.ReadAllText(_settingsPath)) ?? new(); }
        catch (Exception ex) { AddLog($"读取配置失败：{ex.Message}"); _settings = new(); }
        FilePathBox.Text = _settings.FilePath; IntervalBox.Text = _settings.Interval.ToString(CultureInfo.InvariantCulture);
        IntervalUnitBox.SelectedIndex = _settings.Unit == "小时" ? 1 : 0; IntervalRadio.IsChecked = _settings.Mode != "daily"; DailyRadio.IsChecked = _settings.Mode == "daily";
        TimeBox.Text = _settings.TimeInput; TimesList.Items.Clear(); foreach (var t in _settings.Times.OrderBy(x => x, StringComparer.Ordinal)) TimesList.Items.Add(t);
        RunImmediatelyBox.IsChecked = _settings.RunImmediately; StartupBox.IsChecked = IsStartupEnabled(); _loading = false;
        if (_settings.Enabled) StartSchedule(false);
    }

    private void SaveSettings()
    {
        if (_loading) return;
        _settings.FilePath = FilePathBox.Text; _settings.Interval = int.TryParse(IntervalBox.Text, out var n) ? n : 60;
        _settings.Unit = IntervalUnitBox.SelectedIndex == 1 ? "小时" : "分钟"; _settings.Mode = DailyRadio.IsChecked == true ? "daily" : "interval";
        _settings.TimeInput = TimeBox.Text; _settings.Times = TimesList.Items.Cast<string>().ToList(); _settings.RunImmediately = RunImmediatelyBox.IsChecked == true;
        try { Directory.CreateDirectory(Path.GetDirectoryName(_settingsPath)!); File.WriteAllText(_settingsPath, JsonSerializer.Serialize(_settings, new JsonSerializerOptions { WriteIndented = true })); }
        catch (Exception ex) { AddLog($"保存配置失败：{ex.Message}"); }
    }

    private void Browse_Click(object sender, RoutedEventArgs e)
    {
        var d = new OpenFileDialog { Title = "选择要定时保存的 Excel 文件", Filter = "Excel 工作簿 (*.xlsx;*.xlsm;*.xls;*.xlsb)|*.xlsx;*.xlsm;*.xls;*.xlsb|所有文件 (*.*)|*.*", CheckFileExists = true };
        if (d.ShowDialog(this) == true) { FilePathBox.Text = d.FileName; SaveSettings(); }
    }

    private void AddTime_Click(object sender, RoutedEventArgs e)
    {
        if (!DateTime.TryParseExact(TimeBox.Text.Trim(), "HH:mm", CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
        { MessageBox.Show(this, "请输入 24 小时制时间，例如 09:30。", "时间格式不正确", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
        var time = parsed.ToString("HH:mm", CultureInfo.InvariantCulture); if (TimesList.Items.Contains(time)) return;
        TimesList.Items.Add(time); var sorted = TimesList.Items.Cast<string>().OrderBy(x => x, StringComparer.Ordinal).ToArray(); TimesList.Items.Clear(); foreach (var t in sorted) TimesList.Items.Add(t); SaveSettings();
    }
    private void RemoveTime_Click(object sender, RoutedEventArgs e) { if (TimesList.SelectedItem is string t) { TimesList.Items.Remove(t); SaveSettings(); } }
    private void Mode_Changed(object sender, RoutedEventArgs e) { if (!_loading && IntervalBox is not null) SaveSettings(); }
    private void Setting_Changed(object sender, RoutedEventArgs e) => SaveSettings();

    private void Startup_Changed(object sender, RoutedEventArgs e)
    {
        if (_loading || StartupBox is null) return;
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(RunKey, true) ?? Registry.CurrentUser.CreateSubKey(RunKey, true);
            if (StartupBox.IsChecked == true) { var exe = Environment.ProcessPath ?? throw new InvalidOperationException("无法确定程序路径。"); key.SetValue(RunName, $"\"{exe}\" --startup"); AddLog("已启用 Windows 登录启动。"); }
            else { key.DeleteValue(RunName, false); AddLog("已关闭 Windows 登录启动。"); }
        }
        catch (Exception ex) { _loading = true; StartupBox.IsChecked = !StartupBox.IsChecked; _loading = false; MessageBox.Show(this, $"设置启动项失败：{ex.Message}", "设置失败", MessageBoxButton.OK, MessageBoxImage.Error); }
    }
    private static bool IsStartupEnabled() { using var k = Registry.CurrentUser.OpenSubKey(RunKey); return k?.GetValue(RunName) is string; }

    private void Start_Click(object sender, RoutedEventArgs e) => StartSchedule(true);
    private void StartSchedule(bool showMessage)
    {
        if (string.IsNullOrWhiteSpace(FilePathBox.Text) || !File.Exists(FilePathBox.Text))
        { if (showMessage) MessageBox.Show(this, "请选择有效的 Excel 文件。", "缺少文件", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
        if (IntervalRadio.IsChecked == true && (!int.TryParse(IntervalBox.Text, out var n) || n < 1))
        { if (showMessage) MessageBox.Show(this, "间隔必须是大于 0 的整数。", "间隔无效", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
        if (DailyRadio.IsChecked == true && TimesList.Items.Count == 0)
        { if (showMessage) MessageBox.Show(this, "请至少添加一个每日执行时刻。", "缺少时刻", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
        SaveSettings(); _settings.Enabled = true; _lastIntervalRun = RunImmediatelyBox.IsChecked == true ? null : DateTime.Now; _lastDailyRun = null;
        _running = true; _timer.Start(); StatusText.Text = "计划运行中"; StartButton.IsEnabled = false; StopButton.IsEnabled = true; SaveSettings();
        if (showMessage) AddLog("计划已启动。"); if (RunImmediatelyBox.IsChecked == true) RunWorkbook();
    }

    private void Stop_Click(object sender, RoutedEventArgs e)
    { _timer.Stop(); _running = false; _settings.Enabled = false; StartButton.IsEnabled = true; StopButton.IsEnabled = false; StatusText.Text = "计划已停止"; SaveSettings(); AddLog("计划已停止。"); }

    private void Timer_Tick(object? sender, EventArgs e)
    {
        if (!_running) return; var now = DateTime.Now;
        if (IntervalRadio.IsChecked == true)
        {
            var n = int.TryParse(IntervalBox.Text, out var value) ? value : 0; var span = IntervalUnitBox.SelectedIndex == 1 ? TimeSpan.FromHours(n) : TimeSpan.FromMinutes(n);
            if (_lastIntervalRun is null || now - _lastIntervalRun >= span) { _lastIntervalRun = now; RunWorkbook(); }
        }
        else
        {
            // 按日期和时刻记录执行标记，避免轮询器在同一分钟内重复保存。
            var clock = now.ToString("HH:mm", CultureInfo.InvariantCulture); var key = now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + " " + clock;
            if (TimesList.Items.Contains(clock) && _lastDailyRun != key) { _lastDailyRun = key; RunWorkbook(); }
        }
    }

    private void RunWorkbook()
    {
        object? app = null, books = null, book = null;
        try
        {
            if (!File.Exists(FilePathBox.Text)) throw new FileNotFoundException("所选文件不存在。", FilePathBox.Text);
            var type = Type.GetTypeFromProgID("Excel.Application") ?? throw new InvalidOperationException("未找到 Microsoft Excel，请先安装 Office 桌面版。" );
            // 为每次任务创建独立的 Excel 实例，避免影响用户正在编辑的工作簿。
            app = Activator.CreateInstance(type) ?? throw new InvalidOperationException("无法启动 Excel。"); dynamic excel = app; excel.Visible = false; excel.DisplayAlerts = false; excel.AutomationSecurity = 3;
            books = excel.Workbooks; book = ((dynamic)books).Open(FilePathBox.Text); dynamic wb = book;
            if ((bool)wb.ReadOnly) throw new IOException("工作簿以只读方式打开，无法保存。请关闭占用文件的程序后重试。");
            wb.Save(); wb.Close(true); book = null; StatusText.Text = $"最近执行：{DateTime.Now:yyyy-MM-dd HH:mm:ss}"; AddLog($"已保存并关闭：{Path.GetFileName(FilePathBox.Text)}");
        }
        catch (Exception ex) { StatusText.Text = $"执行失败：{ex.GetBaseException().Message}"; AddLog($"执行失败：{ex.GetBaseException().Message}"); }
        finally
        {
            if (book is not null) { try { ((dynamic)book).Close(false); } catch { } Release(book); }
            if (books is not null) Release(books); if (app is not null) { try { ((dynamic)app).Quit(); } catch { } Release(app); }
            GC.Collect(); GC.WaitForPendingFinalizers();
        }
    }
    private static void Release(object value) { if (Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value); }
    private void AddLog(string text) { if (LogList is null) return; LogList.Items.Insert(0, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  {text}"); while (LogList.Items.Count > 300) LogList.Items.RemoveAt(300); }
    private void Window_Closing(object? sender, System.ComponentModel.CancelEventArgs e) { _timer.Stop(); _settings.Enabled = _running; SaveSettings(); }

    private sealed class Settings
    {
        public string FilePath { get; set; } = ""; public int Interval { get; set; } = 60; public string Unit { get; set; } = "分钟";
        public string Mode { get; set; } = "interval"; public string TimeInput { get; set; } = "09:00"; public List<string> Times { get; set; } = [];
        public bool RunImmediately { get; set; } public bool Enabled { get; set; }
    }
}
