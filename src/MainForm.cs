using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace ItAssetRegistry;

public sealed class MainForm : Form
{
    private ExcelAssetRepository _repository = null!;
    private string _databasePath = null!;
    private DataGridView _assetsGrid = null!;
    private TextBox _searchBox = null!;
    private TextBox _inventoryBox = null!;
    private TextBox _categoryBox = null!;
    private TextBox _departmentBox = null!;
    private ComboBox _statusCombo = null!;
    private ToolStripStatusLabel _countStatus = null!;
    private ToolStripStatusLabel _operationStatus = null!;

    public MainForm()
    {
        _databasePath = ResolveDefaultDatabasePath();
        _repository = new ExcelAssetRepository(_databasePath);
        _repository.EnsureExists();
        BuildInterface();
        RefreshAssets();
        WarnAboutDataIssues();
    }

    /// <summary>
    /// Выбирает рабочую книгу: приоритет у <c>data\IT_Assets.xlsx</c> текущего каталога
    /// (запуск из исходников), затем рядом с исполняемым файлом (опубликованная сборка).
    /// Если ни одна книга не найдена, создаётся пустая по пути текущего каталога.
    /// </summary>
    public static string ResolveDefaultDatabasePath(string? baseDirectory, string? currentDirectory)
    {
        var basePath = Path.Combine(baseDirectory ?? AppContext.BaseDirectory, "data", "IT_Assets.xlsx");
        var currentPath = Path.Combine(currentDirectory ?? Environment.CurrentDirectory, "data", "IT_Assets.xlsx");

        if (File.Exists(currentPath))
        {
            return currentPath;
        }

        if (File.Exists(basePath))
        {
            return basePath;
        }

        return currentPath;
    }

    private static string ResolveDefaultDatabasePath() =>
        ResolveDefaultDatabasePath(AppContext.BaseDirectory, Environment.CurrentDirectory);

    private void BuildInterface()
    {
        Text = "Учёт ИТ-активов — IT Asset Registry";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(1080, 650);
        Size = new Size(1380, 820);
        BackColor = Color.FromArgb(245, 247, 250);

        var menu = BuildMenu();
        MainMenuStrip = menu;

        var toolStrip = BuildToolStrip();
        var filterPanel = BuildFilterPanel();
        var gridHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 0, 12, 0) };
        gridHost.Controls.Add(CreateAssetsGrid());

        var statusStrip = new StatusStrip { SizingGrip = false };
        _countStatus = new ToolStripStatusLabel("Записей: 0");
        _operationStatus = new ToolStripStatusLabel("Готово") { Spring = true, TextAlign = ContentAlignment.MiddleLeft };
        statusStrip.Items.Add(_countStatus);
        statusStrip.Items.Add(new ToolStripStatusLabel { Spring = true });
        statusStrip.Items.Add(_operationStatus);

        Controls.Add(gridHost);
        Controls.Add(filterPanel);
        Controls.Add(toolStrip);
        Controls.Add(statusStrip);
        Controls.Add(menu);
    }

    private MenuStrip BuildMenu()
    {
        var menu = new MenuStrip { Dock = DockStyle.Top };

        var file = new ToolStripMenuItem("Файл");
        file.DropDownItems.Add(new ToolStripMenuItem("Открыть базу...", null, (_, _) => OpenDatabase()));
        file.DropDownItems.Add(new ToolStripMenuItem("Создать демонстрационную базу...", null, (_, _) => CreateDemoDatabase()));
        file.DropDownItems.Add(new ToolStripSeparator());
        file.DropDownItems.Add(new ToolStripMenuItem("Экспорт в CSV...", null, (_, _) => ExportCsv()));
        file.DropDownItems.Add(new ToolStripMenuItem("Закрыть", null, (_, _) => Close()));

        var operations = new ToolStripMenuItem("Операции");
        operations.DropDownItems.Add(new ToolStripMenuItem("Добавить актив", null, (_, _) => AddAsset()) { ShortcutKeys = Keys.Control | Keys.N });
        operations.DropDownItems.Add(new ToolStripMenuItem("Удалить выбранный", null, (_, _) => DeleteSelected()) { ShortcutKeys = Keys.Delete });
        operations.DropDownItems.Add(new ToolStripMenuItem("Обновить", null, (_, _) => RefreshAssets()) { ShortcutKeys = Keys.F5 });
        operations.DropDownItems.Add(new ToolStripSeparator());
        operations.DropDownItems.Add(new ToolStripMenuItem("Проверить базу", null, (_, _) => ValidateDatabase()));
        operations.DropDownItems.Add(new ToolStripMenuItem("Показать сводку", null, (_, _) => ShowStatistics()));
        operations.DropDownItems.Add(new ToolStripMenuItem("История операций", null, (_, _) => ShowHistory()));

        var help = new ToolStripMenuItem("Справка");
        help.DropDownItems.Add(new ToolStripMenuItem("О программе", null, (_, _) => ShowAbout()));

        menu.Items.Add(file);
        menu.Items.Add(operations);
        menu.Items.Add(help);
        return menu;
    }

    private ToolStrip BuildToolStrip()
    {
        var strip = new ToolStrip
        {
            Dock = DockStyle.Top,
            GripStyle = ToolStripGripStyle.Hidden,
            Padding = new Padding(8, 4, 8, 4),
            BackColor = Color.White
        };

        strip.Items.Add(CreateToolButton("Добавить", Color.FromArgb(46, 125, 50), AddAsset));
        strip.Items.Add(CreateToolButton("Удалить", Color.FromArgb(183, 28, 28), DeleteSelected));
        strip.Items.Add(CreateToolButton("Обновить", Color.FromArgb(55, 96, 145), RefreshAssets));
        strip.Items.Add(new ToolStripSeparator());
        strip.Items.Add(CreateToolButton("Проверить", Color.FromArgb(117, 87, 2), ValidateDatabase));
        strip.Items.Add(CreateToolButton("Экспорт CSV", Color.FromArgb(84, 110, 122), ExportCsv));
        return strip;
    }

    private static ToolStripButton CreateToolButton(string text, Color color, Action action)
    {
        var button = new ToolStripButton(text)
        {
            DisplayStyle = ToolStripItemDisplayStyle.Text,
            ForeColor = Color.White,
            BackColor = color,
            Padding = new Padding(10, 4, 10, 4),
            Margin = new Padding(2, 0, 2, 0),
            AutoSize = true
        };
        button.Click += (_, _) => action();
        return button;
    }

    private Control BuildFilterPanel()
    {
        var panel = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = true,
            BackColor = Color.White,
            Padding = new Padding(12, 8, 12, 8),
            Margin = Padding.Empty
        };

        _searchBox = CreateFilterTextBox("Поиск по названию, серийному номеру...", 260);
        _inventoryBox = CreateFilterTextBox("Инвентарный номер", 145);
        _categoryBox = CreateFilterTextBox("Категория", 190);
        _departmentBox = CreateFilterTextBox("Подразделение", 190);

        _statusCombo = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 170,
            Margin = new Padding(4, 5, 10, 5)
        };
        _statusCombo.Items.Add("Все состояния");
        _statusCombo.Items.AddRange(WorkbookSchema.AllowedStatuses.Cast<object>().ToArray());
        _statusCombo.SelectedIndex = 0;

        AddFilterControl(panel, "Поиск", _searchBox);
        AddFilterControl(panel, "№", _inventoryBox);
        AddFilterControl(panel, "Категория", _categoryBox);
        AddFilterControl(panel, "Состояние", _statusCombo);
        AddFilterControl(panel, "Подразделение", _departmentBox);

        var searchButton = CreateFilterButton("Найти", Color.FromArgb(55, 96, 145), RefreshAssets);
        var resetButton = CreateFilterButton("Сбросить", Color.FromArgb(117, 117, 117), ResetFilters);
        panel.Controls.Add(searchButton);
        panel.Controls.Add(resetButton);
        return panel;
    }

    private static TextBox CreateFilterTextBox(string placeholder, int width) => new()
    {
        Width = width,
        Margin = new Padding(4, 5, 12, 5),
        PlaceholderText = placeholder
    };

    private static void AddFilterControl(FlowLayoutPanel panel, string labelText, Control control)
    {
        panel.Controls.Add(new Label
        {
            Text = labelText,
            AutoSize = true,
            Margin = new Padding(8, 9, 4, 0),
            ForeColor = Color.FromArgb(70, 70, 70)
        });
        panel.Controls.Add(control);
    }

    private static Button CreateFilterButton(string text, Color color, Action action)
    {
        var button = new Button
        {
            Text = text,
            Width = 92,
            Height = 30,
            FlatStyle = FlatStyle.Flat,
            BackColor = color,
            ForeColor = Color.White,
            Margin = new Padding(5, 3, 2, 3),
            Cursor = Cursors.Hand
        };
        button.Click += (_, _) => action();
        return button;
    }

    private DataGridView CreateAssetsGrid()
    {
        _assetsGrid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            ReadOnly = true,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            GridColor = Color.FromArgb(225, 229, 234),
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeight = 36,
            RowTemplate = { Height = 30 }
        };

        _assetsGrid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(31, 78, 121);
        _assetsGrid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        _assetsGrid.ColumnHeadersDefaultCellStyle.Font = new Font(_assetsGrid.Font, FontStyle.Bold);
        _assetsGrid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        _assetsGrid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(207, 226, 243);
        _assetsGrid.DefaultCellStyle.SelectionForeColor = Color.Black;
        _assetsGrid.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
        _assetsGrid.CellFormatting += AssetsGridCellFormatting;

        AddGridColumn("InventoryNumber", "Инвентарный №", 105);
        AddGridColumn("Name", "Наименование", 220);
        AddGridColumn("Category", "Категория", 145);
        AddGridColumn("AssetType", "Тип", 115);
        AddGridColumn("Assignee", "Ответственный", 145);
        AddGridColumn("Department", "Подразделение", 145);
        AddGridColumn("Location", "Местоположение", 180);
        AddGridColumn("Status", "Состояние", 125, "StatusColumn");
        var cost = AddGridColumn("Cost", "Стоимость, руб.", 100);
        cost.DefaultCellStyle.Format = "N2";
        cost.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        var acquisition = AddGridColumn("AcquisitionDate", "Дата постановки", 110);
        acquisition.DefaultCellStyle.Format = "dd.MM.yyyy";
        var inventory = AddGridColumn("LastInventoryDate", "Инвентаризация", 110);
        inventory.DefaultCellStyle.Format = "dd.MM.yyyy";
        AddGridColumn("Note", "Примечание", 180);
        return _assetsGrid;
    }

    private DataGridViewTextBoxColumn AddGridColumn(string property, string header, int fillWeight, string? name = null)
    {
        var column = new DataGridViewTextBoxColumn
        {
            DataPropertyName = property,
            HeaderText = header,
            FillWeight = fillWeight,
            SortMode = DataGridViewColumnSortMode.NotSortable,
            Name = name ?? property + "Column"
        };
        _assetsGrid.Columns.Add(column);
        return column;
    }

    private void RefreshAssets()
    {
        try
        {
            var status = _statusCombo.SelectedIndex > 0 ? _statusCombo.SelectedItem?.ToString() : null;
            var assets = _repository.Search(new AssetFilter(
                InventoryNumber: NullIfBlank(_inventoryBox.Text),
                Query: NullIfBlank(_searchBox.Text),
                Category: NullIfBlank(_categoryBox.Text),
                Status: status,
                Department: NullIfBlank(_departmentBox.Text)));
            _assetsGrid.DataSource = assets;
            _countStatus.Text = $"Записей: {assets.Count}";
            _operationStatus.Text = $"База: {_databasePath}";
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось загрузить данные", ex);
        }
    }

    private static string? NullIfBlank(string value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();

    private void ResetFilters()
    {
        _searchBox.Clear();
        _inventoryBox.Clear();
        _categoryBox.Clear();
        _departmentBox.Clear();
        _statusCombo.SelectedIndex = 0;
        RefreshAssets();
    }

    private void AddAsset()
    {
        try
        {
            using var dialog = new AssetEditorForm();
            if (dialog.ShowDialog(this) != DialogResult.OK)
            {
                return;
            }

            var asset = _repository.Add(
                dialog.Value,
                Environment.UserName,
                "Добавление через Windows Forms");
            RefreshAssets();
            SelectAsset(asset.InventoryNumber);
            SetOperationStatus($"Добавлен актив {asset.InventoryNumber}.");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось добавить актив", ex);
        }
    }

    private void DeleteSelected()
    {
        var asset = GetSelectedAsset();
        if (asset is null)
        {
            MessageBox.Show(this, "Выберите актив для удаления.", "Удаление", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var dialog = new ReasonDialog(asset);
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            _repository.Delete(asset.InventoryNumber, dialog.Reason, Environment.UserName);
            RefreshAssets();
            SetOperationStatus($"Удалён актив {asset.InventoryNumber}.");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось удалить актив", ex);
        }
    }

    private Asset? GetSelectedAsset() => _assetsGrid.CurrentRow?.DataBoundItem as Asset;

    private void SelectAsset(string inventoryNumber)
    {
        foreach (DataGridViewRow row in _assetsGrid.Rows)
        {
            if (row.DataBoundItem is Asset asset &&
                string.Equals(asset.InventoryNumber, inventoryNumber, StringComparison.OrdinalIgnoreCase))
            {
                _assetsGrid.CurrentCell = row.Cells[0];
                row.Selected = true;
                _assetsGrid.FirstDisplayedScrollingRowIndex = row.Index;
                break;
            }
        }
    }

    private void OpenDatabase()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Открыть базу ИТ-активов",
            Filter = "Книга Excel (*.xlsx)|*.xlsx",
            CheckFileExists = true,
            InitialDirectory = Path.GetDirectoryName(_databasePath) ?? Environment.CurrentDirectory
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            var repository = new ExcelAssetRepository(dialog.FileName);
            repository.EnsureExists();
            _repository = repository;
            _databasePath = repository.DatabasePath;
            ResetFilters();
            SetOperationStatus($"Открыта база: {_databasePath}");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось открыть базу", ex);
        }
    }

    private void CreateDemoDatabase()
    {
        var hasExisting = File.Exists(_databasePath);
        var question = hasExisting
            ? "Текущая база будет заменена демонстрационной. Создать резервную копию и продолжить?"
            : "Создать новую демонстрационную базу?";
        if (MessageBox.Show(this, question, "Демонстрационная база", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
        {
            return;
        }

        try
        {
            _repository.Initialize(includeDemoData: true, force: hasExisting);
            ResetFilters();
            SetOperationStatus("Создана демонстрационная база.");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось создать демонстрационную базу", ex);
        }
    }

    private void ExportCsv()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Экспорт активов в CSV",
            Filter = "CSV (*.csv)|*.csv",
            FileName = "IT_Assets_export.csv",
            InitialDirectory = Path.GetDirectoryName(_databasePath) ?? Environment.CurrentDirectory,
            OverwritePrompt = true
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            var path = _repository.ExportCsv(dialog.FileName);
            SetOperationStatus($"Экспорт создан: {path}");
            MessageBox.Show(this, $"Экспорт создан:\n{path}", "Экспорт", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось выполнить экспорт", ex);
        }
    }

    private void ValidateDatabase()
    {
        try
        {
            var errors = _repository.Validate();
            if (errors.Count == 0)
            {
                MessageBox.Show(this, "Проверка пройдена: структура и данные корректны.", "Проверка базы", MessageBoxButtons.OK, MessageBoxIcon.Information);
                SetOperationStatus("Проверка базы пройдена.");
            }
            else
            {
                var text = string.Join(Environment.NewLine, errors.Select(x => "• " + x));
                MessageBox.Show(this, "Обнаружены проблемы:" + Environment.NewLine + Environment.NewLine + text, "Проверка базы", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                SetOperationStatus($"Проверка: проблем — {errors.Count}.");
            }
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось проверить базу", ex);
        }
    }

    private void ShowStatistics()
    {
        try
        {
            var stats = _repository.GetStatistics();
            var text = new StringBuilder();
            text.AppendLine($"Всего активов: {stats.Total}");
            text.AppendLine($"Общая стоимость: {stats.TotalCost.ToString("N2", CultureInfo.CurrentCulture)} руб.");
            text.AppendLine();
            text.AppendLine("По состояниям:");
            foreach (var item in stats.ByStatus.OrderByDescending(x => x.Value))
            {
                text.AppendLine($"  {item.Key}: {item.Value}");
            }

            MessageBox.Show(this, text.ToString(), "Сводка по активам", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось получить сводку", ex);
        }
    }

    private void ShowHistory()
    {
        try
        {
            using var dialog = new HistoryForm(_repository.GetAudit());
            dialog.ShowDialog(this);
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось открыть историю", ex);
        }
    }

    private void AssetsGridCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || _assetsGrid.Rows[e.RowIndex].DataBoundItem is not Asset asset)
        {
            return;
        }

        var cellStyle = e.CellStyle;
        if (cellStyle is null)
        {
            cellStyle = new DataGridViewCellStyle();
            e.CellStyle = cellStyle;
        }

        if (_assetsGrid.Columns[e.ColumnIndex].Name == "StatusColumn")
        {
            cellStyle.BackColor = asset.Status switch
            {
                "В эксплуатации" => Color.FromArgb(226, 240, 217),
                "На складе" => Color.FromArgb(221, 235, 247),
                "В ремонте" => Color.FromArgb(255, 242, 204),
                "Выдано" => Color.FromArgb(228, 223, 236),
                "Списано" => Color.FromArgb(244, 204, 204),
                _ => Color.White
            };
            cellStyle.SelectionBackColor = cellStyle.BackColor;
            cellStyle.ForeColor = Color.Black;
        }
        else if (e.RowIndex % 2 == 1)
        {
            cellStyle.BackColor = Color.FromArgb(248, 250, 252);
        }
    }

    private void SetOperationStatus(string text) => _operationStatus.Text = text;

    /// <summary>
    /// Сообщает о строках, которые не удалось прочитать: они не показываются в таблице,
    /// но проверка базы позволяет найти их номера строк для исправления в Excel.
    /// </summary>
    private void WarnAboutDataIssues()
    {
        try
        {
            var issues = _repository.GetDataIssues();
            if (issues.Count == 0)
            {
                return;
            }

            var shown = issues.Take(10).Select(x => "• " + x);
            var text = string.Join(Environment.NewLine, shown);
            if (issues.Count > 10)
            {
                text += $"{Environment.NewLine}…и ещё {issues.Count - 10}.";
            }

            _countStatus.Text = $"Записей: {_assetsGrid.Rows.Count}; ошибок: {issues.Count}";
            MessageBox.Show(
                this,
                "Некоторые строки реестра не удалось прочитать и они не показаны в таблице. " +
                "Исправьте их в книге Excel, затем выполните «Проверить»." + Environment.NewLine + Environment.NewLine + text,
                "Проблемы в данных",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            SetOperationStatus($"Не удалось проверить строки базы: {ex.Message}");
        }
    }

    private void ShowError(string title, Exception exception)
    {
        MessageBox.Show(this, exception.Message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        SetOperationStatus("Операция не выполнена.");
    }

    private void ShowAbout()
    {
        MessageBox.Show(
            this,
            "IT Asset Registry 1.0.0\n\nУчёт ИТ-активов в Microsoft Excel.\nДобавление, поиск, удаление и аудит операций.",
            "О программе",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    private static bool IsExpectedException(Exception exception) =>
        exception is AssetValidationException
            or AssetNotFoundException
            or IOException
            or UnauthorizedAccessException
            or InvalidDataException
            or FormatException;
}
