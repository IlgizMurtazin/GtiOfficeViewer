using System.ComponentModel;
using System.Net.Http;
using System.Text.Json;
using Gti.Shared;
using Microsoft.AspNetCore.SignalR.Client;
using DevExpress.XtraCharts;
using DevExpress.XtraEditors;
using System.IO;
using Microsoft.Extensions.Configuration;

namespace GtiOfficeViewer;

/// <summary>
/// Главная форма GTI Office Viewer.
///
/// Исправлено:
///   - URL и ApiKey читаются из appsettings.json (не зашиты в код).
///   - При старте загружается история через /api/wells, /api/mnemonics, /api/recent.
///   - Ошибка StartAsync перехватывается и показывается пользователю.
///   - OnPoints добавляет точки в существующий BindingList — не пересоздаёт DataSource.
///   - Выбор скважины и параметра через выпадающие списки (как в веб-интерфейсе).
///   - Статусная строка показывает состояние подключения и количество точек.
/// </summary>
public sealed class MainForm : XtraForm
{
    // ── Конфигурация ─────────────────────────────────────────────────────────
    private readonly string  _hubUrl;
    private readonly string  _apiKey;
    private readonly string  _baseUrl;   // http://host:port без /hubs/...
    private readonly int     _historyPoints;

    // ── SignalR ───────────────────────────────────────────────────────────────
    private HubConnection? _hub;

    // ── HTTP для REST API ─────────────────────────────────────────────────────
    private readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(15) };

    // ── Данные графика: один BindingList на всё время жизни формы ────────────
    private readonly BindingList<ChartPointRow> _rows = [];
    private string _selectedWell      = string.Empty;
    private string _selectedMnemonic  = string.Empty;
    private string _selectedDisplay   = string.Empty;

    // ── Контролы ─────────────────────────────────────────────────────────────
    private readonly ComboBoxEdit  _wellPicker     = new();
    private readonly ComboBoxEdit  _mnemonicPicker = new();
    //private readonly LookUpEdit    _mnemonicPicker = new();
    private readonly SimpleButton  _loadHistoryBtn = new();
    private readonly ChartControl  _chart          = new();
    private readonly LabelControl  _status         = new() { Dock = DockStyle.Bottom, Height = 22 };

    public MainForm()
    {
        // Читаем конфиг
        var cfg = Program.Configuration;
        _hubUrl        = cfg["Office:HubUrl"]      ?? "http://office-server:5080/hubs/gti";
        _apiKey        = cfg["Office:ApiKey"]      ?? string.Empty;
        _historyPoints = cfg.GetValue("Office:HistoryPoints", 600);

        // Вычисляем базовый URL для REST (убираем /hubs/...)
        var uri = new Uri(_hubUrl);
        _baseUrl = $"{uri.Scheme}://{uri.Host}:{uri.Port}";

        if (!string.IsNullOrWhiteSpace(_apiKey))
            _http.DefaultRequestHeaders.Add("X-Api-Key", _apiKey);

        // ── Форма ────────────────────────────────────────────────────────────
        Text    = "GTI Office Viewer";
        Width   = 1400;
        Height  = 860;

        // ── Панель управления (верх) ─────────────────────────────────────────
        var toolbar = new Panel { Dock = DockStyle.Top, Height = 36 };

        var lblWell = new LabelControl { Text = "Скважина:", Left = 6,  Top = 8, AutoSize = true };
        _wellPicker.Left  = 90; _wellPicker.Top = 6; _wellPicker.Width = 160;
        _wellPicker.Properties.TextEditStyle = DevExpress.XtraEditors.Controls.TextEditStyles.DisableTextEditor;
        _wellPicker.SelectedIndexChanged += async (_, _) => await OnWellChangedAsync();

        var lblParam = new LabelControl { Text = "Параметр:", Left = 262, Top = 8, AutoSize = true };
        _mnemonicPicker.Left  = 346; _mnemonicPicker.Top = 6; _mnemonicPicker.Width = 300;
        _mnemonicPicker.Properties.TextEditStyle = DevExpress.XtraEditors.Controls.TextEditStyles.DisableTextEditor;
        _mnemonicPicker.SelectedIndexChanged += async (_, _) => await OnMnemonicChangedAsync();

        _loadHistoryBtn.Text  = "Обновить историю";
        _loadHistoryBtn.Left  = 658; _loadHistoryBtn.Top = 5; _loadHistoryBtn.Width = 140;
        _loadHistoryBtn.Click += async (_, _) => await LoadHistoryAsync();

        toolbar.Controls.AddRange([lblWell, _wellPicker, lblParam, _mnemonicPicker, _loadHistoryBtn]);

        // ── График ───────────────────────────────────────────────────────────
        _chart.Dock = DockStyle.Fill;

        Controls.Add(_chart);
        Controls.Add(toolbar);
        Controls.Add(_status);

        InitChart();

        // ── События формы ────────────────────────────────────────────────────
        Shown       += async (_, _) => await OnShownAsync();
        FormClosing += async (_, _) =>
        {
            if (_hub is not null)
                await _hub.DisposeAsync();
            _http.Dispose();
        };
    }

    // ── Инициализация при показе формы ───────────────────────────────────────

    private async Task OnShownAsync()
    {
        SetStatus("Подключение...", connecting: true);
        await ConnectSignalRAsync();
        await LoadWellsAsync();
    }

    // ── SignalR ───────────────────────────────────────────────────────────────

    private async Task ConnectSignalRAsync()
    {
        try
        {
            _hub = new HubConnectionBuilder()
                .WithUrl(_hubUrl, options =>
                {
                    if (!string.IsNullOrWhiteSpace(_apiKey))
                    {
                        // X-Api-Key через заголовок не работает для SignalR WebSocket в браузере,
                        // но работает в .NET-клиенте. Также передаём как access_token для совместимости.
                        options.Headers.Add("X-Api-Key", _apiKey);
                        options.AccessTokenProvider = () => Task.FromResult<string?>(_apiKey);
                    }
                })
                .WithAutomaticReconnect()
                .Build();

            _hub.On<IReadOnlyList<GtiPointDto>>(HubNames.ReceivePointsMethod, points =>
                BeginInvoke(() => OnRealtimePoints(points)));

            _hub.Reconnecting  += _ => { BeginInvoke(() => SetStatus("Переподключение...", connecting: true)); return Task.CompletedTask; };
            _hub.Reconnected   += _ => { BeginInvoke(() => SetStatus("Подключено (переподключение)", ok: true));  return Task.CompletedTask; };
            _hub.Closed        += _ => { BeginInvoke(() => SetStatus("Соединение закрыто", ok: false));           return Task.CompletedTask; };

            await _hub.StartAsync();
            SetStatus("SignalR подключён", ok: true);
        }
        catch (Exception ex)
        {
            SetStatus($"Ошибка SignalR: {ex.Message}", ok: false);
            MessageBox.Show(
                $"Не удалось подключиться к офисному серверу:\n{_hubUrl}\n\n{ex.Message}\n\n" +
                $"Проверьте HubUrl и ApiKey в appsettings.json.\n" +
                $"Файл настроек: {Path.Combine(AppContext.BaseDirectory, "appsettings.json")}",
                "GTI Viewer — ошибка подключения",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            // Не падаем — история может грузиться через REST без SignalR
        }
    }

    // ── REST: загрузка скважин ────────────────────────────────────────────────

    private async Task LoadWellsAsync()
    {
        try
        {
            SetStatus("Загрузка списка скважин...", connecting: true);
            var json  = await _http.GetStringAsync($"{_baseUrl}/api/wells");
            var wells = JsonSerializer.Deserialize<List<string>>(json,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true }) ?? [];

            _wellPicker.Properties.Items.Clear();
            foreach (var w in wells)
                _wellPicker.Properties.Items.Add(w);

            if (wells.Count > 0)
            {
                _wellPicker.SelectedIndex = 0;
                // OnWellChangedAsync вызовется через SelectedIndexChanged
            }
            else
            {
                SetStatus("Нет данных на сервере", ok: false);
            }
        }
        catch (Exception ex)
        {
            SetStatus($"Ошибка загрузки скважин: {ex.Message}", ok: false);
        }
    }

    private async Task OnWellChangedAsync()
    {
        _selectedWell = _wellPicker.SelectedItem as string ?? string.Empty;
        if (string.IsNullOrEmpty(_selectedWell)) return;
        await LoadMnemonicsAsync();
    }

    // ── REST: загрузка мнемоник ───────────────────────────────────────────────

    private async Task LoadMnemonicsAsync()
    {
        if (string.IsNullOrEmpty(_selectedWell)) return;
        try
        {
            var json = await _http.GetStringAsync(
                $"{_baseUrl}/api/mnemonics?well={Uri.EscapeDataString(_selectedWell)}");
            var items = JsonSerializer.Deserialize<List<MnemonicInfoDto>>(json,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true }) ?? [];

            _mnemonicPicker.Properties.Items.Clear();
            foreach (var m in items)
                _mnemonicPicker.Properties.Items.Add(m);

            //_mnemonicPicker.DisplayMember = nameof(MnemonicInfoDto.DisplayName);

            if (items.Count > 0)
                _mnemonicPicker.SelectedIndex = 0;
        }
        catch (Exception ex)
        {
            SetStatus($"Ошибка загрузки параметров: {ex.Message}", ok: false);
        }
    }

    private async Task OnMnemonicChangedAsync()
    {
        if (_mnemonicPicker.SelectedItem is not MnemonicInfoDto m) return;
        _selectedMnemonic = m.Mnemonic;
        _selectedDisplay  = m.DisplayName;
        await LoadHistoryAsync();
    }

    // ── REST: загрузка истории ────────────────────────────────────────────────

    private async Task LoadHistoryAsync()
    {
        if (string.IsNullOrEmpty(_selectedWell) || string.IsNullOrEmpty(_selectedMnemonic)) return;
        try
        {
            SetStatus("Загрузка истории...", connecting: true);
            var url  = $"{_baseUrl}/api/recent" +
                       $"?well={Uri.EscapeDataString(_selectedWell)}" +
                       $"&mnemonic={Uri.EscapeDataString(_selectedMnemonic)}" +
                       $"&take={_historyPoints}";
            var json  = await _http.GetStringAsync(url);
            var pts   = JsonSerializer.Deserialize<List<ChartPointDto>>(json,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true }) ?? [];

            // Заполняем BindingList — не пересоздаём DataSource!
            _rows.RaiseListChangedEvents = false;
            _rows.Clear();
            foreach (var p in pts)
            {
                if (p.Depth is null) continue;
                _rows.Add(new ChartPointRow
                {
                    Depth        = p.Depth.Value,
                    Value        = p.Value,
                    TimestampUtc = p.TimestampUtc,
                    Name         = p.DisplayName
                });
            }
            _rows.RaiseListChangedEvents = true;
            _rows.ResetBindings();          // одно уведомление вместо N

            UpdateChartTitle();
            SetStatus($"История загружена: {_rows.Count} точек", ok: true);
        }
        catch (Exception ex)
        {
            SetStatus($"Ошибка загрузки истории: {ex.Message}", ok: false);
        }
    }

    // ── SignalR realtime ──────────────────────────────────────────────────────

    private void OnRealtimePoints(IReadOnlyList<GtiPointDto> points)
    {
        var added = false;
        foreach (var p in points)
        {
            if (p.IsSystem) continue;

            // Обновляем список мнемоник если появился новый параметр
            if (_mnemonicPicker.Properties.Items
                    .OfType<MnemonicInfoDto>()
                    .All(m => m.Mnemonic != p.Mnemonic))
            {
                _mnemonicPicker.Properties.Items.Add(
                    new MnemonicInfoDto(p.Mnemonic, p.DisplayName, 1));
            }

            // Добавляем точку только для выбранного параметра текущей скважины
            if (p.Well      != _selectedWell)     continue;
            if (p.Mnemonic  != _selectedMnemonic) continue;
            if (p.Depth     is null)              continue;

            // Добавляем в конец существующего BindingList — DataSource не меняем!
            _rows.Add(new ChartPointRow
            {
                Depth        = p.Depth.Value,
                Value        = p.Value,
                TimestampUtc = p.TimestampUtc,
                Name         = p.DisplayName
            });
            added = true;
        }

        // Ограничиваем размер буфера
        while (_rows.Count > 5000)
            _rows.RemoveAt(0);

        if (added)
            _status.Text = $"{DateTime.Now:HH:mm:ss}  точек={_rows.Count}  [realtime]";
    }

    // ── График ────────────────────────────────────────────────────────────────

    private void InitChart()
    {
        var diagram = new XYDiagram { Rotated = true };
        _chart.Series.Clear();
        _chart.Diagram = diagram;
        _chart.Legend.Visibility     = DevExpress.Utils.DefaultBoolean.True;
        _chart.CrosshairEnabled      = DevExpress.Utils.DefaultBoolean.True;

        var s = new Series("Параметр", ViewType.Line)
        {
            // DataSource задаётся один раз — потом только добавляем точки в _rows
            DataSource                    = _rows,
            ArgumentScaleType             = ScaleType.Numerical,
            ArgumentDataMember            = nameof(ChartPointRow.Depth),
            ValueScaleType                = ScaleType.Numerical,
            ValueDataMembersSerializable  = nameof(ChartPointRow.Value)
        };
        _chart.Series.Add(s);
    }

    private void UpdateChartTitle()
    {
        if (_chart.Series.Count == 0) return;
        _chart.Series[0].Name = string.IsNullOrEmpty(_selectedDisplay)
            ? _selectedMnemonic
            : _selectedDisplay;
    }

    // ── Статус ────────────────────────────────────────────────────────────────

    private void SetStatus(string text, bool ok = false, bool connecting = false)
    {
        _status.Text      = text;
        _status.ForeColor = connecting ? System.Drawing.Color.DarkOrange
                          : ok        ? System.Drawing.Color.DarkGreen
                          :             System.Drawing.Color.DarkRed;
    }

    // ── Внутренняя модель строки графика ─────────────────────────────────────

    private sealed class ChartPointRow
    {
        public string   Name         { get; set; } = string.Empty;
        public double   Depth        { get; set; }
        public double   Value        { get; set; }
        public DateTime TimestampUtc { get; set; }
    }
}
