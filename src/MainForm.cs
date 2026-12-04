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
    private TabControl _sections = null!;
    private DataGridView _assetsGrid = null!;
    private DataGridView _consumablesGrid = null!;
    private Panel _assetsFilterPanel = null!;
    private Panel _consumablesFilterPanel = null!;
    private TextBox _searchBox = null!;
    private TextBox _inventoryBox = null!;
    private TextBox _categoryBox = null!;
    private TextBox _departmentBox = null!;
    private ComboBox _statusCombo = null!;
    private TextBox _consumableSearchBox = null!;
    private TextBox _consumableCodeBox = null!;
    private TextBox _consumableCategoryBox = null!;
    private TextBox _consumableAssigneeBox = null!;
    private ComboBox _purchaseCombo = null!;
    private ToolStripStatusLabel _countStatus = null!;
    private ToolStripStatusLabel _operationStatus = null!;
    private bool _consumablesPromptShown;

    public MainForm()
    {
        _databasePath = ResolveDefaultDatabasePath();
        _repository = new ExcelAssetRepository(_databasePath);
        _repository.EnsureExists();
        BuildInterface();
        RefreshAssets();
        RefreshConsumables(showMigrationPrompt: false);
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
        _assetsFilterPanel = BuildAssetsFilterPanel();
        _consumablesFilterPanel = BuildConsumablesFilterPanel();
        var gridHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 0, 12, 0) };

        _sections = new TabControl { Dock = DockStyle.Fill };
        var equipmentPage = new TabPage("Оборудование") { Padding = new Padding(6) };
        equipmentPage.Controls.Add(CreateAssetsGrid());
        var consumablesPage = new TabPage("Расходные материалы") { Padding = new Padding(6) };
        consumablesPage.Controls.Add(CreateConsumablesGrid());
        _sections.TabPages.Add(equipmentPage);
        _sections.TabPages.Add(consumablesPage);
        _sections.SelectedIndexChanged += (_, _) => OnSectionChanged();
        gridHost.Controls.Add(_sections);

        var statusStrip = new StatusStrip { SizingGrip = false };
        _countStatus = new ToolStripStatusLabel("Записей: 0");
        _operationStatus = new ToolStripStatusLabel("Готово") { Spring = true, TextAlign = ContentAlignment.MiddleLeft };
        statusStrip.Items.Add(_countStatus);
        statusStrip.Items.Add(new ToolStripStatusLabel { Spring = true });
        statusStrip.Items.Add(_operationStatus);

        Controls.Add(gridHost);
        Controls.Add(_assetsFilterPanel);
        Controls.Add(_consumablesFilterPanel);
        Controls.Add(toolStrip);
        Controls.Add(statusStrip);
        Controls.Add(menu);
        OnSectionChanged();
    }

    private bool IsConsumablesSection =>
        _sections is not null && _sections.SelectedIndex == 1;

    private void OnSectionChanged()
    {
        if (_assetsFilterPanel is null || _consumablesFilterPanel is null)
        {
            return;
        }

        var consumables = IsConsumablesSection;
        _assetsFilterPanel.Visible = !consumables;
        _consumablesFilterPanel.Visible = consumables;
        if (consumables)
        {
            RefreshConsumables(showMigrationPrompt: true);
        }
        else
        {
            RefreshAssets();
        }
    }

    private MenuStrip BuildMenu()
    {
        var menu = new MenuStrip { Dock = DockStyle.Top };

        var file = new ToolStripMenuItem("Файл");
        file.DropDownItems.Add(new ToolStripMenuItem("Открыть базу...", null, (_, _) => OpenDatabase()));
        file.DropDownItems.Add(new ToolStripMenuItem("Создать демонстрационную базу...", null, (_, _) => CreateDemoDatabase()));
        file.DropDownItems.Add(new ToolStripSeparator());
        file.DropDownItems.Add(new ToolStripMenuItem("Экспорт оборудования в CSV...", null, (_, _) => ExportCsv()));
        file.DropDownItems.Add(new ToolStripMenuItem("Экспорт расходных материалов в CSV...", null, (_, _) => ExportConsumablesCsv()));
        file.DropDownItems.Add(new ToolStripSeparator());
        file.DropDownItems.Add(new ToolStripMenuItem("Добавить лист «Расходные материалы»", null, (_, _) => EnsureConsumablesSheet()));
        file.DropDownItems.Add(new ToolStripMenuItem("Закрыть", null, (_, _) => Close()));

        var operations = new ToolStripMenuItem("Операции");
        operations.DropDownItems.Add(new ToolStripMenuItem("Добавить запись", null, (_, _) => AddSelected()) { ShortcutKeys = Keys.Control | Keys.N });
        operations.DropDownItems.Add(new ToolStripMenuItem("Удалить выбранную", null, (_, _) => DeleteSelected()) { ShortcutKeys = Keys.Delete });
        operations.DropDownItems.Add(new ToolStripMenuItem("Инвентаризация остатка...", null, (_, _) => RecordInventory()));
        operations.DropDownItems.Add(new ToolStripMenuItem("Обновить", null, (_, _) => RefreshCurrent()) { ShortcutKeys = Keys.F5 });
        operations.DropDownItems.Add(new ToolStripSeparator());
        operations.DropDownItems.Add(new ToolStripMenuItem("Проверить базу", null, (_, _) => ValidateDatabase()));
        operations.DropDownItems.Add(new ToolStripMenuItem("Сводка по оборудованию", null, (_, _) => ShowStatistics()));
        operations.DropDownItems.Add(new ToolStripMenuItem("Сводка по расходным материалам", null, (_, _) => ShowConsumablesStatistics()));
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

        strip.Items.Add(CreateToolButton("Добавить", Color.FromArgb(46, 125, 50), AddSelected));
        strip.Items.Add(CreateToolButton("Удалить", Color.FromArgb(183, 28, 28), DeleteSelected));
        strip.Items.Add(CreateToolButton("Инвентаризация", Color.FromArgb(0, 105, 148), RecordInventory));
        strip.Items.Add(CreateToolButton("Обновить", Color.FromArgb(55, 96, 145), RefreshCurrent));
        strip.Items.Add(new ToolStripSeparator());
        strip.Items.Add(CreateToolButton("Проверить", Color.FromArgb(117, 87, 2), ValidateDatabase));
        strip.Items.Add(CreateToolButton("Экспорт CSV", Color.FromArgb(84, 110, 122), ExportCurrent));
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

    private Panel BuildAssetsFilterPanel()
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

    private Panel BuildConsumablesFilterPanel()
    {
        var panel = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = true,
            BackColor = Color.White,
            Padding = new Padding(12, 8, 12, 8),
            Margin = Padding.Empty,
            Visible = false
        };

        _consumableSearchBox = CreateFilterTextBox("Поиск по материалу, коду, примечанию...", 280);
        _consumableCodeBox = CreateFilterTextBox("Код", 130);
        _consumableCategoryBox = CreateFilterTextBox("Категория", 190);
        _consumableAssigneeBox = CreateFilterTextBox("Ответственный", 180);

        _purchaseCombo = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 190,
            Margin = new Padding(4, 5, 10, 5)
        };
        _purchaseCombo.Items.Add("Все материалы");
        _purchaseCombo.Items.Add("Требуется закупка");
        _purchaseCombo.Items.Add("В норме");
        _purchaseCombo.SelectedIndex = 0;

        AddFilterControl(panel, "Поиск", _consumableSearchBox);
        AddFilterControl(panel, "Код", _consumableCodeBox);
        AddFilterControl(panel, "Категория", _consumableCategoryBox);
        AddFilterControl(panel, "Закупка", _purchaseCombo);
        AddFilterControl(panel, "Ответственный", _consumableAssigneeBox);

        panel.Controls.Add(CreateFilterButton("Найти", Color.FromArgb(55, 96, 145), RefreshConsumablesFromUi));
        panel.Controls.Add(CreateFilterButton("Сбросить", Color.FromArgb(117, 117, 117), ResetConsumablesFilters));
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
        _assetsGrid = new DataGridView();
        ConfigureGrid(_assetsGrid);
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

    private static void ConfigureGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.AutoGenerateColumns = false;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AllowUserToResizeRows = false;
        grid.ReadOnly = true;
        grid.RowHeadersVisible = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        grid.BackgroundColor = Color.White;
        grid.BorderStyle = BorderStyle.FixedSingle;
        grid.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
        grid.GridColor = Color.FromArgb(225, 229, 234);
        grid.EnableHeadersVisualStyles = false;
        grid.ColumnHeadersHeight = 36;
        grid.RowTemplate.Height = 30;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(31, 78, 121);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font(grid.Font, FontStyle.Bold);
        grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(207, 226, 243);
        grid.DefaultCellStyle.SelectionForeColor = Color.Black;
        grid.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
    }

    private DataGridView CreateConsumablesGrid()
    {
        _consumablesGrid = new DataGridView();
        ConfigureGrid(_consumablesGrid);
        _consumablesGrid.CellFormatting += ConsumablesGridCellFormatting;
        AddConsumableGridColumn("Code", "Код", 95);
        AddConsumableGridColumn("Name", "Наименование", 210);
        AddConsumableGridColumn("Category", "Категория", 150);
        AddConsumableGridColumn("Unit", "Ед. изм.", 80);
        var stock = AddConsumableGridColumn("Stock", "Остаток", 85);
        stock.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        var minimum = AddConsumableGridColumn("MinimumStock", "Мин. запас", 95);
        minimum.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        AddConsumableGridColumn("NeedsPurchase", "Закупка", 100, "PurchaseColumn");
        var toBuy = AddConsumableGridColumn("RecommendedPurchase", "К закупке", 90);
        toBuy.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        var inventoryDate = AddConsumableGridColumn("LastInventoryDate", "Инвентаризация", 115);
        inventoryDate.DefaultCellStyle.Format = "dd.MM.yyyy";
        AddConsumableGridColumn("Assignee", "Ответственный", 150);
        AddConsumableGridColumn("Location", "Местоположение", 170);
        AddConsumableGridColumn("Note", "Примечание", 180);
        return _consumablesGrid;
    }

    private DataGridViewTextBoxColumn AddConsumableGridColumn(
        string property, string header, int fillWeight, string? name = null)
    {
        var column = new DataGridViewTextBoxColumn
        {
            DataPropertyName = property,
            HeaderText = header,
            FillWeight = fillWeight,
            SortMode = DataGridViewColumnSortMode.NotSortable,
            Name = name ?? property + "Column"
        };
        _consumablesGrid.Columns.Add(column);
        return column;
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
            if (!IsConsumablesSection)
            {
                _countStatus.Text = $"Записей: {assets.Count}";
                _operationStatus.Text = $"База: {_databasePath}";
            }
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

    private void AddSelected()
    {
        if (IsConsumablesSection)
        {
            AddConsumable();
        }
        else
        {
            AddAsset();
        }
    }

    private void RefreshCurrent()
    {
        if (IsConsumablesSection)
        {
            RefreshConsumables(showMigrationPrompt: true);
        }
        else
        {
            RefreshAssets();
        }
    }

    private void RefreshConsumablesFromUi() => RefreshConsumables(showMigrationPrompt: true);

    private void ExportCurrent()
    {
        if (IsConsumablesSection)
        {
            ExportConsumablesCsv();
        }
        else
        {
            ExportCsv();
        }
    }

    private void RefreshConsumables(bool showMigrationPrompt)
    {
        try
        {
            var purchase = _purchaseCombo.SelectedIndex switch
            {
                1 => (bool?)true,
                2 => (bool?)false,
                _ => null
            };
            var items = _repository.SearchConsumables(new ConsumableFilter(
                Code: NullIfBlank(_consumableCodeBox.Text),
                Query: NullIfBlank(_consumableSearchBox.Text),
                Category: NullIfBlank(_consumableCategoryBox.Text),
                Assignee: NullIfBlank(_consumableAssigneeBox.Text),
                NeedsPurchase: purchase));
            _consumablesGrid.DataSource = items;
            _countStatus.Text = IsConsumablesSection
                ? $"Записей: {items.Count}"
                : $"Записей: {_assetsGrid.Rows.Count}";
            if (IsConsumablesSection)
            {
                _operationStatus.Text = $"База: {_databasePath}";
            }
        }
        catch (AssetValidationException ex) when (ex.Message.Contains(WorkbookSchema.ConsumablesSheet, StringComparison.Ordinal))
        {
            _consumablesGrid.DataSource = null;
            SetOperationStatus($"Лист «{WorkbookSchema.ConsumablesSheet}» отсутствует в книге.");
            if (showMigrationPrompt && !_consumablesPromptShown)
            {
                _consumablesPromptShown = true;
                if (MessageBox.Show(
                        this,
                        $"В книге нет листа «{WorkbookSchema.ConsumablesSheet}». Добавить его? Существующие записи «Оборудование» не изменятся.",
                        "Расходные материалы",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    EnsureConsumablesSheet();
                }
            }
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось загрузить расходные материалы", ex);
        }
    }

    private void ResetConsumablesFilters()
    {
        _consumableSearchBox.Clear();
        _consumableCodeBox.Clear();
        _consumableCategoryBox.Clear();
        _consumableAssigneeBox.Clear();
        _purchaseCombo.SelectedIndex = 0;
        RefreshConsumables(showMigrationPrompt: true);
    }

    private void EnsureConsumablesSheet()
    {
        try
        {
            if (_repository.EnsureConsumablesSheet())
            {
                RefreshConsumables(showMigrationPrompt: false);
                SetOperationStatus($"Добавлен лист «{WorkbookSchema.ConsumablesSheet}».");
            }
            else
            {
                MessageBox.Show(this, "Лист уже существует.", "Расходные материалы", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось добавить лист", ex);
        }
    }

    private Consumable? GetSelectedConsumable() => _consumablesGrid.CurrentRow?.DataBoundItem as Consumable;

    private void AddConsumable()
    {
        try
        {
            using var dialog = new ConsumableEditorForm();
            if (dialog.ShowDialog(this) != DialogResult.OK)
            {
                return;
            }

            var item = _repository.AddConsumable(
                dialog.Value,
                Environment.UserName,
                "Добавление через Windows Forms");
            RefreshConsumables(showMigrationPrompt: false);
            SelectConsumable(item.Code);
            SetOperationStatus($"Добавлен расходный материал {item.Code}.");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось добавить расходный материал", ex);
        }
    }

    private void SelectConsumable(string code)
    {
        foreach (DataGridViewRow row in _consumablesGrid.Rows)
        {
            if (row.DataBoundItem is Consumable item &&
                string.Equals(item.Code, code, StringComparison.OrdinalIgnoreCase))
            {
                _consumablesGrid.CurrentCell = row.Cells[0];
                row.Selected = true;
                _consumablesGrid.FirstDisplayedScrollingRowIndex = row.Index;
                break;
            }
        }
    }

    private void RecordInventory()
    {
        var item = GetSelectedConsumable();
        if (item is null)
        {
            MessageBox.Show(this, "Выберите расходный материал для инвентаризации.", "Инвентаризация", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var dialog = new InventoryForm(item);
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            var updated = _repository.RecordInventory(item.Code, dialog.Value, Environment.UserName);
            RefreshConsumables(showMigrationPrompt: false);
            SelectConsumable(updated.Code);
            SetOperationStatus(updated.NeedsPurchase
                ? $"Учтён остаток {item.Code}: {updated.Stock} {updated.Unit}. Требуется закупка."
                : $"Учтён остаток {item.Code}: {updated.Stock} {updated.Unit}.");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось провести инвентаризацию", ex);
        }
    }

    private void DeleteConsumableSelected()
    {
        var item = GetSelectedConsumable();
        if (item is null)
        {
            MessageBox.Show(this, "Выберите расходный материал для удаления.", "Удаление", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var dialog = new ReasonDialog(item.Code, item.Name, "Удаление расходного материала");
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            _repository.DeleteConsumable(item.Code, dialog.Reason, Environment.UserName);
            RefreshConsumables(showMigrationPrompt: false);
            SetOperationStatus($"Удалён расходный материал {item.Code}.");
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось удалить расходный материал", ex);
        }
    }

    private void ExportConsumablesCsv()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Экспорт расходных материалов в CSV",
            Filter = "CSV (*.csv)|*.csv",
            FileName = "Consumables_export.csv",
            InitialDirectory = Path.GetDirectoryName(_databasePath) ?? Environment.CurrentDirectory,
            OverwritePrompt = true
        };
        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        try
        {
            var path = _repository.ExportConsumablesCsv(dialog.FileName);
            SetOperationStatus($"Экспорт создан: {path}");
            MessageBox.Show(this, $"Экспорт создан:\n{path}", "Экспорт", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось выполнить экспорт", ex);
        }
    }

    private void ShowConsumablesStatistics()
    {
        try
        {
            var stats = _repository.GetConsumablesStatistics();
            var text = new StringBuilder();
            text.AppendLine($"Наименований расходных материалов: {stats.TotalItems}");
            text.AppendLine($"Единиц на складе: {stats.TotalUnits}");
            text.AppendLine($"Позиций, требующих закупки: {stats.ItemsNeedingPurchase}");
            text.AppendLine($"Рекомендуется закупить единиц: {stats.UnitsToPurchase}");
            text.AppendLine();
            if (stats.PurchaseList.Count == 0)
            {
                text.AppendLine("Закупка не требуется: все позиции выше минимального запаса.");
            }
            else
            {
                text.AppendLine("Требуется закупка:");
                foreach (var item in stats.PurchaseList)
                {
                    text.AppendLine($"  {item.Code} — {item.Name}: остаток {item.Stock} {item.Unit}, минимум {item.MinimumStock}, закупить {item.RecommendedPurchase} {item.Unit}");
                }
            }

            MessageBox.Show(this, text.ToString(), "Сводка по расходным материалам", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) when (IsExpectedException(ex))
        {
            ShowError("Не удалось получить сводку", ex);
        }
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
        if (IsConsumablesSection)
        {
            DeleteConsumableSelected();
            return;
        }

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

    private void ConsumablesGridCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || _consumablesGrid.Rows[e.RowIndex].DataBoundItem is not Consumable item)
        {
            return;
        }

        var cellStyle = e.CellStyle;
        if (cellStyle is null)
        {
            cellStyle = new DataGridViewCellStyle();
            e.CellStyle = cellStyle;
        }

        if (_consumablesGrid.Columns[e.ColumnIndex].Name == "PurchaseColumn")
        {
            e.Value = item.NeedsPurchase ? "Требуется" : "В норме";
            e.FormattingApplied = true;
            cellStyle.BackColor = item.NeedsPurchase
                ? Color.FromArgb(252, 228, 214)
                : Color.FromArgb(226, 240, 217);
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
            "IT Asset Registry 1.1.0\n\nУчёт ИТ-активов в Microsoft Excel.\nРазделы: «Оборудование» и «Расходные материалы».\nДобавление, поиск, инвентаризация, удаление, аудит и экспорт.",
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
