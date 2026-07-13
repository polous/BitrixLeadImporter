using System.Data;
using System.Drawing;
using System.Diagnostics;

namespace BitrixLeadImporter;

public sealed class MainForm : Form
{
    private readonly TextBox _excelTextBox;
    private readonly TextBox _categoryTextBox;
    private readonly TextBox _stageTextBox;
    private readonly ComboBox _sourceComboBox;
    private readonly ComboBox _googleUrlComboBox;
    private readonly ComboBox _sheetComboBox;
    private readonly NumericUpDown _startRowInput;
    private readonly NumericUpDown _endRowInput;
    private readonly ComboBox _regionFilterComboBox;
    private readonly ComboBox _managerComboBox;
    private readonly DataGridView _grid;
    private readonly RichTextBox _logTextBox;
    private readonly Button _browseButton;
    private readonly Button _loadSheetsButton;
    private readonly Button _loadDataButton;
    private readonly Button _refreshUsersButton;
    private readonly Button _analyticsButton;
    private readonly Button _cleanupDuplicatesButton;
    private readonly Button _reconcileButton;
    private readonly Button _createButton;
    private readonly Label _summaryLabel;

    private readonly XlsxLeadReader _xlsxReader = new();
    private readonly CsvLeadReader _csvReader = new();
    private readonly GoogleSheetsDownloader _googleSheetsDownloader = new();
    private AppSettings _settings;
    private List<LeadRow> _rows = [];
    private string _sourceFile = "";
    private IReadOnlyList<BitrixUser> _users = [];
    private ResolvedCrmConfig? _resolvedCrmConfig;

    private static readonly string[] PresetGoogleSheets =
    [
        "https://docs.google.com/spreadsheets/d/1kdrrgyOx-yqWdarshRSxY2RGUa-NEFPo7fQGol34QAA/edit?gid=1320105880#gid=1320105880",
        "https://docs.google.com/spreadsheets/d/1iywieWaEFK-6ODFrKF7AFiNERjfx555c/edit?gid=2141629100#gid=2141629100"
    ];

    public MainForm()
    {
        _settings = AppStorage.LoadSettings();

        var version = typeof(MainForm).Assembly.GetName().Version?.ToString(3) ?? "1.0.0";
        Text = $"Bitrix Lead Importer {version}";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(1120, 760);
        Size = new Size(1240, 860);
        Icon = SystemIcons.Information;

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 12,
            Padding = new Padding(12)
        };

        for (var i = 0; i < 9; i++)
        {
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        }
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 62));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 38));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(root);

        _categoryTextBox = new TextBox { Dock = DockStyle.Fill, Text = _settings.DealCategoryName };
        _stageTextBox = new TextBox { Dock = DockStyle.Fill, Text = _settings.DealStageName };
        var pipelineRow = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 2, AutoSize = true, Margin = new Padding(0, 0, 0, 8) };
        pipelineRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        pipelineRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        pipelineRow.Controls.Add(CreateLabeledRow("Воронка", _categoryTextBox), 0, 0);
        pipelineRow.Controls.Add(CreateLabeledRow("Этап", _stageTextBox), 1, 0);
        root.Controls.Add(pipelineRow, 0, 0);

        _sourceComboBox = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
        _sourceComboBox.Items.AddRange(["Google Sheets", "Локальный .xlsx"]);
        _sourceComboBox.SelectedIndex = string.Equals(_settings.SourceKind, "LocalXlsx", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        _sourceComboBox.SelectedIndexChanged += (_, _) =>
        {
            UpdateSourceControls();
            SaveSettingsFromUi();
            _ = TryLoadSheetsFromCacheAsync();
        };
        root.Controls.Add(CreateLabeledRow("Источник", _sourceComboBox), 0, 1);

        _googleUrlComboBox = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDown };
        _googleUrlComboBox.Items.AddRange(PresetGoogleSheets.Cast<object>().ToArray());
        _googleUrlComboBox.Text = string.IsNullOrWhiteSpace(_settings.GoogleSheetsUrl) ? PresetGoogleSheets[0] : _settings.GoogleSheetsUrl;
        _googleUrlComboBox.Leave += (_, _) =>
        {
            SaveSettingsFromUi();
            _ = TryLoadSheetsFromCacheAsync();
        };
        root.Controls.Add(CreateLabeledRow("Ссылка Google Sheets", _googleUrlComboBox), 0, 2);

        _excelTextBox = new TextBox { Dock = DockStyle.Fill, ReadOnly = true, BackColor = Color.White, Text = _settings.LocalXlsxPath };
        _browseButton = new Button { Text = "Выбрать Excel...", AutoSize = true, Padding = new Padding(10, 5, 10, 5) };
        _browseButton.Click += BrowseButtonOnClick;
        root.Controls.Add(CreateButtonRow("Файл холодной базы", _excelTextBox, _browseButton), 0, 3);

        _sheetComboBox = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
        if (!string.IsNullOrWhiteSpace(_settings.SelectedSheetName))
        {
            _sheetComboBox.Items.Add(new SheetInfo(_settings.SelectedSheetName, _settings.SelectedSheetName));
            _sheetComboBox.SelectedIndex = 0;
        }

        _sheetComboBox.SelectedIndexChanged += (_, _) => SaveSettingsFromUi();
        _loadSheetsButton = new Button { Text = "Загрузить листы", AutoSize = true, Padding = new Padding(10, 5, 10, 5) };
        _loadSheetsButton.Click += LoadSheetsButtonOnClick;
        root.Controls.Add(CreateButtonRow("Лист документа", _sheetComboBox, _loadSheetsButton), 0, 4);

        _startRowInput = new NumericUpDown { Dock = DockStyle.Fill, Minimum = 0, Maximum = 1000000, Value = Math.Clamp(_settings.StartRow, 0, 1000000) };
        _endRowInput = new NumericUpDown { Dock = DockStyle.Fill, Minimum = 0, Maximum = 1000000, Value = Math.Clamp(_settings.EndRow, 0, 1000000) };
        var rangeRow = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 2, AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
        rangeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        rangeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        rangeRow.Controls.Add(CreateLabeledRow("Начальная строка (0 = авто)", _startRowInput), 0, 0);
        rangeRow.Controls.Add(CreateLabeledRow("Конечная строка (0 = до конца)", _endRowInput), 1, 0);
        root.Controls.Add(rangeRow, 0, 5);

        _regionFilterComboBox = new ComboBox
        {
            Dock = DockStyle.Fill,
            DropDownStyle = ComboBoxStyle.DropDown,
            AutoCompleteMode = AutoCompleteMode.SuggestAppend,
            AutoCompleteSource = AutoCompleteSource.ListItems
        };
        _regionFilterComboBox.Items.Add("");
        _regionFilterComboBox.Items.AddRange(RussianGeoNormalizer.GetRegionNames().Cast<object>().ToArray());
        _regionFilterComboBox.Text = _settings.RegionFilter;
        _regionFilterComboBox.SelectedIndexChanged += (_, _) => SaveSettingsFromUi();
        _regionFilterComboBox.Leave += (_, _) => SaveSettingsFromUi();
        root.Controls.Add(CreateLabeledRow("Фильтрация по региону (пусто = все регионы)", _regionFilterComboBox), 0, 6);

        _loadDataButton = new Button { Text = "Загрузить данные из Excel", AutoSize = true, Padding = new Padding(18, 7, 18, 7) };
        _loadDataButton.Click += LoadDataButtonOnClick;
        root.Controls.Add(CreateCenteredButtonRow(_loadDataButton), 0, 7);

        _managerComboBox = new ComboBox
        {
            Dock = DockStyle.Fill,
            DropDownStyle = ComboBoxStyle.DropDown,
            AutoCompleteMode = AutoCompleteMode.SuggestAppend,
            AutoCompleteSource = AutoCompleteSource.ListItems
        };
        _managerComboBox.SelectedIndexChanged += (_, _) => SaveSettingsFromUi();
        _managerComboBox.Leave += (_, _) => SelectTypedManager();
        _refreshUsersButton = new Button { Text = "Обновить менеджеров", AutoSize = true, Padding = new Padding(10, 5, 10, 5) };
        _refreshUsersButton.Click += RefreshUsersButtonOnClick;
        root.Controls.Add(CreateButtonRow("Ответственный менеджер", _managerComboBox, _refreshUsersButton), 0, 8);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            BackgroundColor = Color.White
        };
        _grid.CellFormatting += GridOnCellFormatting;
        root.Controls.Add(_grid, 0, 9);

        _logTextBox = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            Font = new Font("Consolas", 10),
            BackColor = Color.White
        };
        root.Controls.Add(_logTextBox, 0, 10);

        var bottomPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoSize = true, Margin = new Padding(0, 10, 0, 0) };
        bottomPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottomPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _summaryLabel = new Label { AutoSize = true, ForeColor = Color.DimGray, Dock = DockStyle.Left };
        bottomPanel.Controls.Add(_summaryLabel, 0, 0);

        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, WrapContents = false, AutoSize = true };
        _createButton = new Button { Text = "Создать сделки", AutoSize = true, Padding = new Padding(14, 6, 14, 6) };
        _createButton.Click += CreateButtonOnClick;
        buttons.Controls.Add(_createButton);

        _reconcileButton = new Button { Text = "Сверить с Bitrix", AutoSize = true, Padding = new Padding(14, 6, 14, 6) };
        _reconcileButton.Click += ReconcileButtonOnClick;
        buttons.Controls.Add(_reconcileButton);

        _cleanupDuplicatesButton = new Button { Text = "Чистка дублей", AutoSize = true, Padding = new Padding(14, 6, 14, 6) };
        _cleanupDuplicatesButton.Click += CleanupDuplicatesButtonOnClick;
        buttons.Controls.Add(_cleanupDuplicatesButton);

        _analyticsButton = new Button { Text = "Аналитика", AutoSize = true, Padding = new Padding(14, 6, 14, 6) };
        _analyticsButton.Click += AnalyticsButtonOnClick;
        buttons.Controls.Add(_analyticsButton);
        bottomPanel.Controls.Add(buttons, 1, 0);
        root.Controls.Add(bottomPanel, 0, 11);

        FormClosing += (_, _) => SaveSettingsFromUi();
        UpdateSourceControls();
        UpdateButtons();

        Shown += async (_, _) =>
        {
            await TryLoadSheetsFromCacheAsync();
            await RefreshUsersAsync(silent: true);
        };
    }

    private static Control CreateLabeledRow(string labelText, Control control)
    {
        var panel = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 1, AutoSize = true, Margin = new Padding(0, 0, 8, 8) };
        panel.Controls.Add(new Label { Text = labelText, AutoSize = true, Margin = new Padding(0, 0, 0, 4) }, 0, 0);
        panel.Controls.Add(control, 0, 1);
        return panel;
    }

    private static Control CreateButtonRow(string labelText, Control input, Button button)
    {
        var outer = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 1, AutoSize = true, Margin = new Padding(0, 0, 0, 8) };
        outer.Controls.Add(new Label { Text = labelText, AutoSize = true, Margin = new Padding(0, 0, 0, 4) }, 0, 0);

        var row = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 2, AutoSize = true };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.Controls.Add(input, 0, 0);
        row.Controls.Add(button, 1, 0);
        outer.Controls.Add(row, 0, 1);
        return outer;
    }

    private static Control CreateCenteredButtonRow(Button button)
    {
        return new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            FlowDirection = FlowDirection.LeftToRight,
            AutoSize = true,
            WrapContents = false,
            Padding = new Padding(0, 2, 0, 10)
        }.Also(panel =>
        {
            panel.Controls.Add(new Panel { Width = 1, Height = 1, Margin = new Padding(0), Anchor = AnchorStyles.None });
            panel.Controls.Add(button);
            panel.Resize += (_, _) => panel.Padding = new Padding(Math.Max(0, (panel.Width - button.Width) / 2), 2, 0, 10);
        });
    }

    private void BrowseButtonOnClick(object? sender, EventArgs e)
    {
        using var dialog = new OpenFileDialog { Filter = "Excel files (*.xlsx)|*.xlsx", CheckFileExists = true };
        if (!string.IsNullOrWhiteSpace(_settings.LocalXlsxPath) && File.Exists(_settings.LocalXlsxPath))
        {
            dialog.InitialDirectory = Path.GetDirectoryName(_settings.LocalXlsxPath);
            dialog.FileName = Path.GetFileName(_settings.LocalXlsxPath);
        }

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        _excelTextBox.Text = dialog.FileName;
        SaveSettingsFromUi();
        _ = TryLoadSheetsFromCacheAsync();
    }

    private async void LoadSheetsButtonOnClick(object? sender, EventArgs e)
    {
        await LoadSheetsAsync();
    }

    private async Task LoadSheetsAsync()
    {
        try
        {
            SetBusy(true);
            SaveSettingsFromUi();
            LogInfo("Загружаю список листов...");
            var xlsxPath = await GetSelectedSourceXlsxPathAsync(CancellationToken.None);
            var sheets = await Task.Run(() => _xlsxReader.ListSheets(xlsxPath));
            PopulateSheetCombo(sheets);
            LogInfo($"Найдено листов: {sheets.Count}.");
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Sheet list load error: {ex}");
            LogError(ex.Message);
            MessageBox.Show(this, ex.Message, "Ошибка загрузки листов", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async Task TryLoadSheetsFromCacheAsync()
    {
        try
        {
            string xlsxPath;
            if (IsGoogleSource())
            {
                var url = _googleUrlComboBox.Text.Trim();
                if (string.IsNullOrWhiteSpace(url) || !_googleSheetsDownloader.TryGetCachedXlsxPath(url, out xlsxPath))
                {
                    return;
                }
            }
            else
            {
                xlsxPath = _excelTextBox.Text.Trim();
                if (string.IsNullOrWhiteSpace(xlsxPath) || !File.Exists(xlsxPath))
                {
                    return;
                }
            }

            var sheets = await Task.Run(() => _xlsxReader.ListSheets(xlsxPath));
            if (sheets.Count == 0)
            {
                return;
            }

            PopulateSheetCombo(sheets);
            LogInfo($"Листы загружены из кэша: {sheets.Count}.");
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Cached sheet list load error: {ex}");
        }
    }

    private async void LoadDataButtonOnClick(object? sender, EventArgs e)
    {
        await LoadSelectedDataAsync();
    }

    private async Task LoadSelectedDataAsync()
    {
        if (IsGoogleSource())
        {
            await LoadGoogleAsync();
            return;
        }

        var filePath = _excelTextBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(filePath))
        {
            BrowseButtonOnClick(this, EventArgs.Empty);
            filePath = _excelTextBox.Text.Trim();
            if (string.IsNullOrWhiteSpace(filePath))
            {
                return;
            }
        }

        await LoadLocalExcelAsync(filePath);
    }

    private async Task<string> GetSelectedSourceXlsxPathAsync(CancellationToken cancellationToken, bool forceRefresh = false)
    {
        if (IsGoogleSource())
        {
            var url = _googleUrlComboBox.Text.Trim();
            if (string.IsNullOrWhiteSpace(url))
            {
                throw new InvalidOperationException("Укажи ссылку Google Sheets.");
            }

            return await _googleSheetsDownloader.DownloadXlsxAsync(url, cancellationToken, forceRefresh);
        }

        var filePath = _excelTextBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(filePath))
        {
            BrowseButtonOnClick(this, EventArgs.Empty);
            filePath = _excelTextBox.Text.Trim();
        }

        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new InvalidOperationException("Выбери локальный .xlsx файл.");
        }

        return filePath;
    }

    private void PopulateSheetCombo(IReadOnlyList<SheetInfo> sheets)
    {
        var selectedName = _settings.SelectedSheetName;
        _sheetComboBox.BeginUpdate();
        _sheetComboBox.Items.Clear();

        foreach (var sheet in sheets)
        {
            _sheetComboBox.Items.Add(sheet);
        }

        var selectedSheet = sheets.FirstOrDefault(x => string.Equals(x.Name, selectedName, StringComparison.OrdinalIgnoreCase));
        if (selectedSheet is not null)
        {
            _sheetComboBox.SelectedItem = selectedSheet;
        }
        else if (_sheetComboBox.Items.Count > 0)
        {
            _sheetComboBox.SelectedIndex = 0;
        }

        _sheetComboBox.EndUpdate();
        SaveSettingsFromUi();
        UpdateButtons();
    }

    private async Task LoadGoogleAsync()
    {
        try
        {
            SetBusy(true);
            SaveSettingsFromUi();
            _logTextBox.Clear();
            var totalWatch = Stopwatch.StartNew();
            LogInfo("Загружаю Google Sheets...");
            if (string.IsNullOrWhiteSpace(GetSelectedSheetName()))
            {
                var downloadWatch = Stopwatch.StartNew();
                var csvPath = await _googleSheetsDownloader.DownloadCsvAsync(_googleUrlComboBox.Text.Trim(), CancellationToken.None);
                LogInfo($"CSV готов: {downloadWatch.Elapsed.TotalSeconds:0.0} сек.");
                _sourceFile = csvPath;
                var parseWatch = Stopwatch.StartNew();
                _rows = _csvReader.Read(csvPath, _settings, GetReadOptions()).ToList();
                LogInfo($"CSV разобран: {parseWatch.Elapsed.TotalSeconds:0.0} сек.");
                ApplyRegionFilter();
            }
            else
            {
                var downloadWatch = Stopwatch.StartNew();
                var xlsxPath = await _googleSheetsDownloader.DownloadXlsxAsync(_googleUrlComboBox.Text.Trim(), CancellationToken.None);
                LogInfo($"Excel готов: {downloadWatch.Elapsed.TotalSeconds:0.0} сек.");
                _sourceFile = xlsxPath;
                var parseWatch = Stopwatch.StartNew();
                _rows = await Task.Run(() => _xlsxReader.Read(xlsxPath, _settings, GetReadOptions()).ToList());
                LogInfo($"Excel разобран: {parseWatch.Elapsed.TotalSeconds:0.0} сек.");
                ApplyRegionFilter();
            }

            _resolvedCrmConfig = null;
            var bindWatch = Stopwatch.StartNew();
            BindRows();
            LogInfo($"Таблица отрисована: {bindWatch.Elapsed.TotalSeconds:0.0} сек.");
            LogInfo($"Прочитано строк: {_rows.Count}");
            LogInfo($"Итого загрузка данных: {totalWatch.Elapsed.TotalSeconds:0.0} сек.");
            LogSummary();
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Google load error: {ex}");
            LogError(ex.Message);
            MessageBox.Show(this, ex.Message, "Ошибка загрузки Google Sheets", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async Task LoadLocalExcelAsync(string filePath)
    {
        try
        {
            SetBusy(true);
            SaveSettingsFromUi();
            _sourceFile = filePath;
            _logTextBox.Clear();
            LogInfo($"Читаю Excel: {Path.GetFileName(_sourceFile)}");
            await Task.Yield();
            var totalWatch = Stopwatch.StartNew();
            var parseWatch = Stopwatch.StartNew();
            _rows = await Task.Run(() => _xlsxReader.Read(_sourceFile, _settings, GetReadOptions()).ToList());
            LogInfo($"Excel разобран: {parseWatch.Elapsed.TotalSeconds:0.0} сек.");
            ApplyRegionFilter();
            _resolvedCrmConfig = null;
            var bindWatch = Stopwatch.StartNew();
            BindRows();
            LogInfo($"Таблица отрисована: {bindWatch.Elapsed.TotalSeconds:0.0} сек.");
            LogInfo($"Прочитано строк: {_rows.Count}");
            LogInfo($"Итого загрузка данных: {totalWatch.Elapsed.TotalSeconds:0.0} сек.");
            LogSummary();
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Excel load error: {ex}");
            MessageBox.Show(this, ex.Message, "Ошибка чтения Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private LeadReadOptions GetReadOptions()
    {
        var start = _startRowInput.Value > 0 ? (int?)_startRowInput.Value : null;
        var end = _endRowInput.Value > 0 ? (int?)_endRowInput.Value : null;
        if (start is not null && end is not null && start > end)
        {
            throw new InvalidOperationException("Начальная строка не может быть больше конечной.");
        }

        return new LeadReadOptions(start, end, GetSelectedSheetName());
    }

    private string GetSelectedSheetName()
    {
        return _sheetComboBox.SelectedItem is SheetInfo sheet
            ? sheet.Name
            : _settings.SelectedSheetName;
    }

    private void ApplyRegionFilter()
    {
        var filter = _regionFilterComboBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(filter))
        {
            return;
        }

        var before = _rows.Count;
        _rows = _rows
            .Where(row => RussianGeoNormalizer.MatchesRegionFilter(row, filter))
            .ToList();
        RecalculateFileDuplicates();

        var normalized = RussianGeoNormalizer.NormalizeRegionName(filter);
        var displayFilter = string.IsNullOrWhiteSpace(normalized) ? filter : normalized;
        LogInfo($"Фильтр по региону: {displayFilter}. Осталось строк: {_rows.Count} из {before}.");
    }

    private void RecalculateFileDuplicates()
    {
        foreach (var row in _rows.Where(row => row.Status == ImportStatus.DuplicateInFile))
        {
            row.Status = ImportStatus.Ready;
            row.StatusDetails = "";
        }

        var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in _rows.Where(row => row.Status == ImportStatus.Ready))
        {
            var key = row.DuplicateKey;
            if (string.IsNullOrWhiteSpace(key))
            {
                continue;
            }

            if (seen.TryGetValue(key, out var firstRow))
            {
                row.Status = ImportStatus.DuplicateInFile;
                row.StatusDetails = $"Дубль Excel, первая строка: {firstRow}.";
            }
            else
            {
                seen[key] = row.RowNumber;
            }
        }
    }

    private async void RefreshUsersButtonOnClick(object? sender, EventArgs e)
    {
        await RefreshUsersAsync(silent: false);
    }

    private async void CreateButtonOnClick(object? sender, EventArgs e)
    {
        try
        {
            SelectTypedManager();
            if (!ValidateReadyForBitrix())
            {
                return;
            }

            if (!await CheckDuplicatesAsync())
            {
                return;
            }

            var duplicateCount = _rows.Count(x => x.Status is ImportStatus.DuplicateInFile or ImportStatus.DuplicateInBitrix);
            var readyCount = _rows.Count(x => x.Status == ImportStatus.Ready);
            if (readyCount == 0)
            {
                MessageBox.Show(this, $"Найдено дублей: {duplicateCount}.\nНет строк, готовых к созданию.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                this,
                $"Найдено дублей: {duplicateCount}.\nБудет создано сделок: {readyCount}.\n\nСоздать сделки? Дубликаты не будут созданы.",
                "Создать сделки в Bitrix?",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2);

            if (confirm != DialogResult.Yes)
            {
                return;
            }

            var manager = (BitrixUser)_managerComboBox.SelectedItem!;
            SetBusy(true);
            var client = new BitrixClient(_settings.BitrixWebhook);
            var service = new LeadImportService(client, _settings, _resolvedCrmConfig!);
            var progress = new Progress<string>(LogInfo);
            var createdIds = await service.CreateDealsAsync(_rows, manager, _sourceFile, progress, CancellationToken.None);
            BindRows();
            LogSummary();
            SetBusy(false);
            MessageBox.Show(this, $"Создано сделок: {createdIds.Count}.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Create deals error: {ex}");
            LogError(ex.Message);
            SetBusy(false);
            MessageBox.Show(this, ex.Message, "Ошибка создания сделок", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async void ReconcileButtonOnClick(object? sender, EventArgs e)
    {
        try
        {
            SaveSettingsFromUi();
            if (string.IsNullOrWhiteSpace(_settings.BitrixWebhook))
            {
                MessageBox.Show(this, "В BitrixLeadImporter\\.env не задан BITRIX_WEBHOOK.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_rows.Count == 0)
            {
                MessageBox.Show(this, "Сначала загрузи данные из выбранного источника.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            _logTextBox.Clear();
            LogInfo("Сверяю строки Excel с Bitrix без создания сделок...");
            _resolvedCrmConfig = await ResolveCrmConfigAsync();
            var client = new BitrixClient(_settings.BitrixWebhook);
            var service = new LeadImportService(client, _settings, _resolvedCrmConfig);
            var progress = new Progress<string>(LogInfo);
            await service.CheckBitrixDuplicatesAsync(_rows, progress, CancellationToken.None);
            BindRows();
            LogSummary();
            SetBusy(false);

            var found = _rows.Count(x => x.Status is ImportStatus.DuplicateInBitrix or ImportStatus.Created);
            var notFound = _rows.Count(x => x.Status == ImportStatus.Ready);
            var inFileDuplicates = _rows.Count(x => x.Status == ImportStatus.DuplicateInFile);
            var errors = _rows.Count(x => x.Status is ImportStatus.Invalid or ImportStatus.Error);
            LogInfo($"Сверка завершена. В CRM найдено: {found}; не найдено: {notFound}; дубли внутри Excel: {inFileDuplicates}; ошибки: {errors}.");

            ShowReconciliationResultsDialog(found, notFound, inFileDuplicates, errors);
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Reconcile error: {ex}");
            LogError(ex.Message);
            SetBusy(false);
            MessageBox.Show(this, ex.Message, "Ошибка сверки с Bitrix", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async void CleanupDuplicatesButtonOnClick(object? sender, EventArgs e)
    {
        try
        {
            SaveSettingsFromUi();
            if (string.IsNullOrWhiteSpace(_settings.BitrixWebhook))
            {
                MessageBox.Show(this, "В BitrixLeadImporter\\.env не задан BITRIX_WEBHOOK.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            _logTextBox.Clear();
            LogInfo("Ищу дубли для чистки...");
            _resolvedCrmConfig = await ResolveCrmConfigAsync();
            var client = new BitrixClient(_settings.BitrixWebhook);
            var service = new LeadImportService(client, _settings, _resolvedCrmConfig);
            var progress = new Progress<string>(LogInfo);
            var plan = await service.BuildDuplicateCleanupPlanAsync(progress, CancellationToken.None);
            SetBusy(false);

            if (plan.Items.Count == 0)
            {
                MessageBox.Show(this, "Дубли для удаления не найдены.", "Чистка дублей", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!ConfirmDuplicateCleanupPlan(plan))
            {
                LogInfo("Чистка дублей отменена пользователем.");
                return;
            }

            SetBusy(true);
            LogInfo("Пользователь подтвердил чистку дублей. Удаляю выбранные карточки...");
            var result = await service.ExecuteDuplicateCleanupPlanAsync(plan, progress, CancellationToken.None);
            LogInfo($"Чистка дублей завершена. Групп дублей: {result.GroupsFound}; найдено лишних карточек: {result.DuplicatesFound}; удалено: {result.DeletedCount}; ошибок: {result.ErrorCount}.");
            MessageBox.Show(this, $"Удалено дублей: {result.DeletedCount}.\nОшибок: {result.ErrorCount}.", "Чистка дублей", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Cleanup duplicates error: {ex}");
            LogError(ex.Message);
            MessageBox.Show(this, ex.Message, "Ошибка чистки дублей", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private bool ConfirmDuplicateCleanupPlan(CleanupDuplicatePlan plan)
    {
        using var dialog = new Form
        {
            Text = "Подтверждение чистки дублей",
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = true,
            ShowInTaskbar = false,
            Size = new Size(1180, 640)
        };

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(12)
        };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 56));

        var title = new Label
        {
            Text = $"Найдено групп дублей: {plan.GroupsFound}; к удалению: {plan.Items.Count}.",
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font(Font, FontStyle.Bold)
        };

        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoGenerateColumns = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            RowHeadersVisible = false
        };

        AddPreviewColumn(grid, "Удаляемая сделка", nameof(DuplicateCleanupPreviewRow.RemovedDeal), 1.45f);
        AddPreviewColumn(grid, "Дата создания удаляемой", nameof(DuplicateCleanupPreviewRow.RemovedCreatedAt), 0.8f);
        AddPreviewColumn(grid, "Этап удаляемой", nameof(DuplicateCleanupPreviewRow.RemovedStageName), 0.75f);
        AddPreviewColumn(grid, "Сохраняемая сделка", nameof(DuplicateCleanupPreviewRow.KeptDeal), 1.45f);
        AddPreviewColumn(grid, "Дата создания сохраняемой", nameof(DuplicateCleanupPreviewRow.KeptCreatedAt), 0.8f);
        AddPreviewColumn(grid, "Этап сохраняемой", nameof(DuplicateCleanupPreviewRow.KeptStageName), 0.75f);

        grid.DataSource = plan.Items
            .OrderBy(item => item.KeptDealTitle, StringComparer.CurrentCultureIgnoreCase)
            .ThenBy(item => item.RemovedDealTitle, StringComparer.CurrentCultureIgnoreCase)
            .Select(item => new DuplicateCleanupPreviewRow(
                FormatDealReference(item.RemovedDealId, item.RemovedDealTitle),
                FormatPreviewDate(item.RemovedCreatedAt),
                item.RemovedStageName,
                FormatDealReference(item.KeptDealId, item.KeptDealTitle),
                FormatPreviewDate(item.KeptCreatedAt),
                item.KeptStageName))
            .ToList();

        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 1
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96));

        var question = new Label
        {
            Text = "Произвести чистку дубликатов?",
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font(Font, FontStyle.Bold)
        };
        var yesButton = new Button { Text = "Да", DialogResult = DialogResult.Yes, Dock = DockStyle.Fill };
        var noButton = new Button { Text = "Нет", DialogResult = DialogResult.No, Dock = DockStyle.Fill };

        bottom.Controls.Add(question, 0, 0);
        bottom.Controls.Add(yesButton, 1, 0);
        bottom.Controls.Add(noButton, 2, 0);

        layout.Controls.Add(title, 0, 0);
        layout.Controls.Add(grid, 0, 1);
        layout.Controls.Add(bottom, 0, 2);
        dialog.Controls.Add(layout);
        dialog.AcceptButton = yesButton;
        dialog.CancelButton = noButton;

        return dialog.ShowDialog(this) == DialogResult.Yes;
    }

    private static void AddPreviewColumn(DataGridView grid, string header, string propertyName, float fillWeight)
    {
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = header,
            DataPropertyName = propertyName,
            FillWeight = fillWeight * 100,
            SortMode = DataGridViewColumnSortMode.NotSortable
        });
    }

    private static string FormatDealReference(string id, string title)
    {
        return $"#{id} {title}";
    }

    private static string FormatPreviewDate(DateTime value)
    {
        return value == DateTime.MinValue ? "" : value.ToString("dd.MM.yyyy HH:mm");
    }

    private async void AnalyticsButtonOnClick(object? sender, EventArgs e)
    {
        await BuildAnalyticsAsync();
    }

    private async Task BuildAnalyticsAsync()
    {
        try
        {
            SaveSettingsFromUi();
            if (string.IsNullOrWhiteSpace(_settings.BitrixWebhook))
            {
                MessageBox.Show(this, "В BitrixLeadImporter\\.env не задан BITRIX_WEBHOOK.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            _logTextBox.Clear();
            LogInfo("Готовлю аналитику воронки...");
            _resolvedCrmConfig = await ResolveCrmConfigAsync();

            var client = new BitrixClient(_settings.BitrixWebhook);
            if (_users.Count == 0)
            {
                LogInfo("Загружаю справочник пользователей...");
                var metadata = new BitrixMetadataService(client, _settings);
                _users = await metadata.LoadUsersAsync(CancellationToken.None);
                LogInfo($"Пользователей: {_users.Count}.");
            }

            var service = new AnalyticsReportService(client, _settings, _resolvedCrmConfig, _users);
            var reportPath = await service.BuildReportAsync(new Progress<string>(LogInfo), CancellationToken.None);
            LogInfo($"Отчет создан: {reportPath}");
            SetBusy(false);

            var open = MessageBox.Show(
                this,
                $"Отчет создан:\n{reportPath}\n\nОткрыть файл?",
                "Аналитика",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information);
            if (open == DialogResult.Yes)
            {
                Process.Start(new ProcessStartInfo(reportPath) { UseShellExecute = true });
            }
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Analytics report error: {ex}");
            LogError(ex.Message);
            MessageBox.Show(this, ex.Message, "Ошибка аналитики", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async Task RefreshUsersAsync(bool silent)
    {
        try
        {
            SaveSettingsFromUi();
            if (string.IsNullOrWhiteSpace(_settings.BitrixWebhook))
            {
                if (!silent)
                {
                    MessageBox.Show(this, "В BitrixLeadImporter\\.env не задан BITRIX_WEBHOOK.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }

            SetBusy(true);
            if (!silent)
            {
                LogInfo("Загружаю пользователей Bitrix...");
            }

            var client = new BitrixClient(_settings.BitrixWebhook);
            var metadata = new BitrixMetadataService(client, _settings);
            _users = await metadata.LoadUsersAsync(CancellationToken.None);
            ReloadManagerCombo();
            if (!silent)
            {
                LogInfo($"Менеджеры загружены: {_users.Count}");
            }
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Users refresh error: {ex}");
            if (!silent)
            {
                LogError(ex.Message);
                MessageBox.Show(this, ex.Message, "Ошибка загрузки менеджеров", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async Task<bool> CheckDuplicatesAsync()
    {
        try
        {
            SelectTypedManager();
            if (!ValidateReadyForBitrix())
            {
                return false;
            }

            SetBusy(true);
            LogInfo("Проверяю настройки CRM...");
            _resolvedCrmConfig = await ResolveCrmConfigAsync();
            var client = new BitrixClient(_settings.BitrixWebhook);
            var service = new LeadImportService(client, _settings, _resolvedCrmConfig);
            var progress = new Progress<string>(LogInfo);
            await service.CheckBitrixDuplicatesAsync(_rows, progress, CancellationToken.None);
            BindRows();
            LogSummary();

            return true;
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Duplicate check error: {ex}");
            LogError(ex.Message);
            MessageBox.Show(this, ex.Message, "Ошибка проверки дублей", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        finally
        {
            SetBusy(false);
        }
    }

    private static string FormatReconciliationStatus(ImportStatus status)
    {
        return status switch
        {
            ImportStatus.DuplicateInBitrix or ImportStatus.Created => "Найдено в CRM",
            ImportStatus.Ready => "Не найдено в CRM",
            ImportStatus.DuplicateInFile => "Дубль внутри Excel",
            ImportStatus.Invalid => "Ошибка данных",
            ImportStatus.Error => "Ошибка проверки",
            ImportStatus.Pending => "Не проверено",
            _ => status.ToString()
        };
    }

    private void ShowReconciliationResultsDialog(int found, int notFound, int inFileDuplicates, int errors)
    {
        using var dialog = new Form
        {
            Text = "Сверка с Bitrix",
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = true,
            ShowInTaskbar = false,
            Size = new Size(1320, 760),
            MinimumSize = new Size(1100, 620)
        };

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(12)
        };
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        dialog.Controls.Add(layout);

        var summary = new Label
        {
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 10),
            Text = $"В CRM найдено: {found}; не найдено: {notFound}; дубли внутри Excel: {inFileDuplicates}; ошибки: {errors}."
        };
        layout.Controls.Add(summary, 0, 0);

        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoGenerateColumns = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            BackgroundColor = Color.White,
            RowHeadersVisible = false
        };
        grid.DataBindingComplete += (_, _) => ColorReconciliationRows(grid);
        AddReconciliationColumn(grid, "Результат", nameof(ReconciliationPreviewRow.Result), 0.9f);
        AddReconciliationColumn(grid, "Строка", nameof(ReconciliationPreviewRow.RowNumber), 0.45f);
        AddReconciliationColumn(grid, "Компания", nameof(ReconciliationPreviewRow.CompanyName), 1.35f);
        AddReconciliationColumn(grid, "ИНН", nameof(ReconciliationPreviewRow.Inn), 0.7f);
        AddReconciliationColumn(grid, "ОГРН", nameof(ReconciliationPreviewRow.Ogrn), 0.8f);
        AddReconciliationColumn(grid, "ОКВЭД", nameof(ReconciliationPreviewRow.Okved), 0.55f);
        AddReconciliationColumn(grid, "Контакт", nameof(ReconciliationPreviewRow.ContactName), 0.9f);
        AddReconciliationColumn(grid, "Телефон", nameof(ReconciliationPreviewRow.Phone), 0.85f);
        AddReconciliationColumn(grid, "Email", nameof(ReconciliationPreviewRow.Email), 0.9f);
        AddReconciliationColumn(grid, "Регион", nameof(ReconciliationPreviewRow.Region), 0.85f);
        AddReconciliationColumn(grid, "Город", nameof(ReconciliationPreviewRow.City), 0.7f);
        AddReconciliationColumn(grid, "Название карточки", nameof(ReconciliationPreviewRow.DealTitle), 1.35f);
        AddReconciliationColumn(grid, "Стадия", nameof(ReconciliationPreviewRow.StageName), 0.9f);
        AddReconciliationColumn(grid, "Заметка", nameof(ReconciliationPreviewRow.Note), 1.1f);
        grid.DataSource = _rows
            .OrderBy(row => row.Status is ImportStatus.DuplicateInBitrix or ImportStatus.Created ? 0 : 1)
            .ThenBy(row => row.RowNumber)
            .Select(BuildReconciliationPreviewRow)
            .ToArray();
        layout.Controls.Add(grid, 0, 1);

        var closeButton = new Button { Text = "Закрыть", AutoSize = true, Padding = new Padding(18, 7, 18, 7), DialogResult = DialogResult.OK };
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, AutoSize = true };
        bottom.Controls.Add(closeButton);
        layout.Controls.Add(bottom, 0, 2);
        dialog.AcceptButton = closeButton;
        dialog.CancelButton = closeButton;
        dialog.ShowDialog(this);
    }

    private static void AddReconciliationColumn(DataGridView grid, string header, string propertyName, float fillWeight)
    {
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = header,
            DataPropertyName = propertyName,
            FillWeight = fillWeight,
            SortMode = DataGridViewColumnSortMode.Automatic
        });
    }

    private static void ColorReconciliationRows(DataGridView grid)
    {
        foreach (DataGridViewRow row in grid.Rows)
        {
            if (row.DataBoundItem is not ReconciliationPreviewRow item)
            {
                continue;
            }

            row.DefaultCellStyle.BackColor = item.Status switch
            {
                ImportStatus.DuplicateInBitrix or ImportStatus.Created => Color.FromArgb(228, 245, 233),
                ImportStatus.Ready => Color.FromArgb(232, 244, 255),
                ImportStatus.DuplicateInFile => Color.FromArgb(255, 248, 225),
                ImportStatus.Invalid or ImportStatus.Error => Color.FromArgb(255, 235, 238),
                _ => Color.White
            };
        }
    }

    private static ReconciliationPreviewRow BuildReconciliationPreviewRow(LeadRow row)
    {
        var (dealTitle, stageName) = ExtractDealInfo(row.StatusDetails);
        return new ReconciliationPreviewRow(
            row.Status,
            FormatReconciliationStatus(row.Status),
            row.RowNumber,
            row.CompanyName,
            row.Inn,
            row.Ogrn,
            row.Okved,
            row.ContactName,
            row.Phone,
            row.Email,
            row.Region,
            row.City,
            dealTitle,
            stageName,
            BuildReconciliationNote(row, dealTitle, stageName));
    }

    private static string BuildReconciliationNote(LeadRow row, string dealTitle, string stageName)
    {
        return row.Status switch
        {
            ImportStatus.DuplicateInBitrix or ImportStatus.Created when !string.IsNullOrWhiteSpace(dealTitle) => "Есть в выбранной воронке",
            ImportStatus.DuplicateInBitrix or ImportStatus.Created => "Есть в CRM",
            ImportStatus.Ready => "В выбранной воронке не найдено",
            ImportStatus.DuplicateInFile => "Повтор в загруженном Excel",
            ImportStatus.Invalid => row.StatusDetails,
            ImportStatus.Error => row.StatusDetails,
            _ => ""
        };
    }

    private static (string DealTitle, string StageName) ExtractDealInfo(string details)
    {
        var title = "";
        var firstQuote = details.IndexOf('"');
        if (firstQuote >= 0)
        {
            var secondQuote = details.IndexOf('"', firstQuote + 1);
            if (secondQuote > firstQuote)
            {
                title = details[(firstQuote + 1)..secondQuote];
            }
        }

        var stage = "";
        var markerIndex = details.IndexOf("этап:", StringComparison.OrdinalIgnoreCase);
        if (markerIndex >= 0)
        {
            var start = markerIndex + "этап:".Length;
            var end = details.IndexOfAny([';', ','], start);
            stage = (end > start ? details[start..end] : details[start..]).Trim();
        }

        return (title, stage);
    }

    private async Task<ResolvedCrmConfig> ResolveCrmConfigAsync()
    {
        SaveSettingsFromUi();
        if (_resolvedCrmConfig is not null)
        {
            return _resolvedCrmConfig;
        }

        var client = new BitrixClient(_settings.BitrixWebhook);
        var metadata = new BitrixMetadataService(client, _settings);
        var config = await metadata.ResolveAsync(CancellationToken.None);
        _resolvedCrmConfig = config;
        RefreshRegionFilterItems(config);
        LogInfo($"Воронка: {_settings.DealCategoryName} -> CATEGORY_ID={config.CategoryId}");
        LogInfo($"Этап: {_settings.DealStageName} -> STAGE_ID={config.StageId}");
        foreach (var warning in config.Warnings)
        {
            LogWarn(warning);
        }

        return config;
    }

    private void RefreshRegionFilterItems(ResolvedCrmConfig config)
    {
        if (config.RegionNames.Count == 0)
        {
            return;
        }

        var current = _regionFilterComboBox.Text;
        _regionFilterComboBox.BeginUpdate();
        try
        {
            _regionFilterComboBox.Items.Clear();
            _regionFilterComboBox.Items.Add("");
            _regionFilterComboBox.Items.AddRange(config.RegionNames.Cast<object>().ToArray());
            _regionFilterComboBox.Text = current;
        }
        finally
        {
            _regionFilterComboBox.EndUpdate();
        }
    }

    private bool ValidateReadyForBitrix()
    {
        SaveSettingsFromUi();
        if (string.IsNullOrWhiteSpace(_settings.BitrixWebhook))
        {
            MessageBox.Show(this, "В BitrixLeadImporter\\.env не задан BITRIX_WEBHOOK.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        if (_managerComboBox.SelectedItem is not BitrixUser)
        {
            MessageBox.Show(this, "Выбери ответственного менеджера.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        if (_rows.Count == 0)
        {
            MessageBox.Show(this, "Сначала загрузи данные из выбранного источника.", "Bitrix Lead Importer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        return true;
    }

    private void SaveSettingsFromUi()
    {
        _settings.SourceKind = IsGoogleSource() ? "GoogleSheets" : "LocalXlsx";
        _settings.GoogleSheetsUrl = _googleUrlComboBox.Text.Trim();
        _settings.LocalXlsxPath = _excelTextBox.Text.Trim();
        if (_sheetComboBox.SelectedItem is SheetInfo sheet)
        {
            _settings.SelectedSheetName = sheet.Name;
        }

        _settings.StartRow = (int)_startRowInput.Value;
        _settings.EndRow = (int)_endRowInput.Value;
        _settings.RegionFilter = _regionFilterComboBox.Text.Trim();
        _settings.DealCategoryName = _categoryTextBox.Text.Trim();
        _settings.DealStageName = _stageTextBox.Text.Trim();
        if (_managerComboBox.SelectedItem is BitrixUser manager)
        {
            _settings.SelectedManagerId = manager.Id;
            _settings.SelectedManagerName = manager.Name;
        }
        else
        {
            _settings.SelectedManagerName = _managerComboBox.Text.Trim();
        }

        AppStorage.SaveSettings(_settings);
    }

    private void ReloadManagerCombo()
    {
        var selectedId = _settings.SelectedManagerId;
        var selectedName = _settings.SelectedManagerName;
        _managerComboBox.BeginUpdate();
        _managerComboBox.Items.Clear();
        foreach (var user in _users)
        {
            _managerComboBox.Items.Add(user);
        }

        var selectedUser = _users.FirstOrDefault(x => x.Id == selectedId)
            ?? _users.FirstOrDefault(x => string.Equals(x.Name, selectedName, StringComparison.OrdinalIgnoreCase));
        if (selectedUser is not null)
        {
            _managerComboBox.SelectedItem = selectedUser;
        }
        else if (!string.IsNullOrWhiteSpace(selectedName))
        {
            _managerComboBox.Text = selectedName;
        }
        else if (_managerComboBox.Items.Count > 0)
        {
            _managerComboBox.SelectedIndex = 0;
        }

        _managerComboBox.EndUpdate();
        UpdateButtons();
    }

    private void SelectTypedManager()
    {
        var text = _managerComboBox.Text.Trim();
        if (string.IsNullOrWhiteSpace(text))
        {
            return;
        }

        var exact = _users.FirstOrDefault(x => string.Equals(x.Name, text, StringComparison.OrdinalIgnoreCase));
        var prefix = exact ?? _users.FirstOrDefault(x => x.Name.StartsWith(text, StringComparison.OrdinalIgnoreCase));
        if (prefix is not null)
        {
            _managerComboBox.SelectedItem = prefix;
        }
    }

    private void BindRows()
    {
        var table = new DataTable();
        table.Columns.Add("Строка");
        table.Columns.Add("Статус");
        table.Columns.Add("Компания");
        table.Columns.Add("ИНН");
        table.Columns.Add("ОГРН");
        table.Columns.Add("ОКВЭД");
        table.Columns.Add("Контакт");
        table.Columns.Add("Телефон");
        table.Columns.Add("Email");
        table.Columns.Add("Регион");
        table.Columns.Add("Город");
        table.Columns.Add("Bitrix ID");
        table.Columns.Add("Детали");

        foreach (var row in _rows)
        {
            table.Rows.Add(
                row.RowNumber,
                FormatStatus(row.Status),
                row.CompanyName,
                row.Inn,
                row.Ogrn,
                row.Okved,
                row.ContactName,
                row.Phone,
                row.Email,
                row.Region,
                row.City,
                row.BitrixDealId,
                row.StatusDetails);
        }

        _grid.DataSource = table;
        UpdateButtons();
    }

    private void GridOnCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || e.RowIndex >= _rows.Count)
        {
            return;
        }

        var row = _rows[e.RowIndex];
        var color = row.Status switch
        {
            ImportStatus.Created => Color.FromArgb(228, 245, 233),
            ImportStatus.Ready => Color.FromArgb(232, 244, 255),
            ImportStatus.Invalid or ImportStatus.Error => Color.FromArgb(255, 235, 238),
            ImportStatus.DuplicateInFile or ImportStatus.DuplicateInBitrix => Color.FromArgb(255, 248, 225),
            _ => Color.White
        };
        _grid.Rows[e.RowIndex].DefaultCellStyle.BackColor = color;
    }

    private void UpdateSourceControls()
    {
        var isGoogle = IsGoogleSource();
        _googleUrlComboBox.Enabled = isGoogle;
        _excelTextBox.Enabled = !isGoogle;
        _browseButton.Enabled = !isGoogle;
        _sheetComboBox.Enabled = _sheetComboBox.Items.Count > 0;
        _loadSheetsButton.Enabled = true;
    }

    private bool IsGoogleSource()
    {
        return _sourceComboBox.SelectedIndex == 0;
    }

    private void SetBusy(bool busy)
    {
        UseWaitCursor = busy;
        _sourceComboBox.Enabled = !busy;
        _googleUrlComboBox.Enabled = !busy && IsGoogleSource();
        _excelTextBox.Enabled = !busy && !IsGoogleSource();
        _browseButton.Enabled = !busy && !IsGoogleSource();
        _sheetComboBox.Enabled = !busy && _sheetComboBox.Items.Count > 0;
        _regionFilterComboBox.Enabled = !busy;
        _loadSheetsButton.Enabled = !busy;
        _loadDataButton.Enabled = !busy;
        _refreshUsersButton.Enabled = !busy;
        _analyticsButton.Enabled = !busy;
        _cleanupDuplicatesButton.Enabled = !busy;
        _reconcileButton.Enabled = !busy && _rows.Count > 0;
        _createButton.Enabled = !busy && _rows.Any(x => x.Status == ImportStatus.Ready) && _managerComboBox.SelectedItem is BitrixUser;
    }

    private void UpdateButtons()
    {
        _cleanupDuplicatesButton.Enabled = true;
        _sheetComboBox.Enabled = _sheetComboBox.Items.Count > 0;
        _loadSheetsButton.Enabled = true;
        _analyticsButton.Enabled = true;
        _reconcileButton.Enabled = _rows.Count > 0;
        _createButton.Enabled = _rows.Any(x => x.Status == ImportStatus.Ready) && _managerComboBox.SelectedItem is BitrixUser;
        _summaryLabel.Text = BuildSummary();
    }

    private void LogSummary()
    {
        LogInfo(BuildSummary());
    }

    private string BuildSummary()
    {
        if (_rows.Count == 0)
        {
            return "Источник не загружен.";
        }

        return $"Всего: {_rows.Count}; готово: {_rows.Count(x => x.Status == ImportStatus.Ready)}; " +
               $"создано: {_rows.Count(x => x.Status == ImportStatus.Created)}; " +
               $"дубли: {_rows.Count(x => x.Status is ImportStatus.DuplicateInFile or ImportStatus.DuplicateInBitrix)}; " +
               $"ошибки: {_rows.Count(x => x.Status is ImportStatus.Invalid or ImportStatus.Error)}.";
    }

    private static string FormatStatus(ImportStatus status)
    {
        return status switch
        {
            ImportStatus.Pending => "Ожидает",
            ImportStatus.Invalid => "Ошибка данных",
            ImportStatus.DuplicateInFile => "Дубль Excel",
            ImportStatus.DuplicateInBitrix => "Дубль Bitrix",
            ImportStatus.Ready => "Готово",
            ImportStatus.Created => "Создано",
            ImportStatus.Error => "Ошибка",
            _ => status.ToString()
        };
    }

    private void LogInfo(string message)
    {
        _logTextBox.SelectionColor = Color.Black;
        _logTextBox.AppendText(message + Environment.NewLine);
        _logTextBox.ScrollToCaret();
    }

    private void LogWarn(string message)
    {
        _logTextBox.SelectionColor = Color.DarkOrange;
        _logTextBox.AppendText("[WARN] " + message + Environment.NewLine);
        _logTextBox.SelectionColor = Color.Black;
        _logTextBox.ScrollToCaret();
    }

    private void LogError(string message)
    {
        _logTextBox.SelectionColor = Color.DarkRed;
        _logTextBox.AppendText("[ERR] " + message + Environment.NewLine);
        _logTextBox.SelectionColor = Color.Black;
        _logTextBox.ScrollToCaret();
    }

    private sealed record DuplicateCleanupPreviewRow(
        string RemovedDeal,
        string RemovedCreatedAt,
        string RemovedStageName,
        string KeptDeal,
        string KeptCreatedAt,
        string KeptStageName);

    private sealed record ReconciliationPreviewRow(
        ImportStatus Status,
        string Result,
        int RowNumber,
        string CompanyName,
        string Inn,
        string Ogrn,
        string Okved,
        string ContactName,
        string Phone,
        string Email,
        string Region,
        string City,
        string DealTitle,
        string StageName,
        string Note);
}

internal static class ControlExtensions
{
    public static T Also<T>(this T value, Action<T> action)
    {
        action(value);
        return value;
    }
}
