using System.Drawing;
using System.Windows.Forms;

namespace ItAssetRegistry;

public sealed class AssetEditorForm : Form
{
    private readonly TextBox _inventoryBox = new();
    private readonly TextBox _nameBox = new();
    private readonly ComboBox _categoryBox = new();
    private readonly TextBox _assetTypeBox = new();
    private readonly TextBox _manufacturerBox = new();
    private readonly TextBox _modelBox = new();
    private readonly TextBox _serialBox = new();
    private readonly TextBox _assigneeBox = new();
    private readonly TextBox _departmentBox = new();
    private readonly TextBox _locationBox = new();
    private readonly TextBox _costBox = new();
    private readonly ComboBox _statusBox = new();
    private readonly CheckBox _hasAcquisitionDate = new();
    private readonly DateTimePicker _acquisitionDate = new();
    private readonly CheckBox _hasInventoryDate = new();
    private readonly DateTimePicker _inventoryDate = new();
    private readonly TextBox _noteBox = new();

    public AssetEditorForm()
    {
        Text = "Добавление ИТ-актива";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(820, 760);
        BuildInterface();
    }

    public AssetInput Value { get; private set; } = new(null, null);

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Padding = new Padding(18),
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        ConfigureTextBox(_inventoryBox, 470, 50);
        ConfigureTextBox(_nameBox, 470, 200);
        _categoryBox.Width = 470;
        _categoryBox.MaxLength = 100;
        _categoryBox.DropDownStyle = ComboBoxStyle.DropDown;
        _categoryBox.Items.AddRange(WorkbookSchema.SuggestedCategories.Cast<object>().ToArray());
        ConfigureTextBox(_assetTypeBox, 470, 100);
        ConfigureTextBox(_manufacturerBox, 470, 100);
        ConfigureTextBox(_modelBox, 470, 100);
        ConfigureTextBox(_serialBox, 470, 200);
        ConfigureTextBox(_assigneeBox, 470, 150);
        ConfigureTextBox(_departmentBox, 470, 150);
        ConfigureTextBox(_locationBox, 470, 255);
        ConfigureTextBox(_costBox, 220, 30);
        _noteBox.Multiline = true;
        _noteBox.MaxLength = 2000;
        _noteBox.Width = 470;
        _noteBox.Height = 72;
        _noteBox.ScrollBars = ScrollBars.Vertical;

        var scrollHost = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
        scrollHost.Controls.Add(root);

        _statusBox.DropDownStyle = ComboBoxStyle.DropDownList;
        _statusBox.Width = 300;
        _statusBox.Items.AddRange(WorkbookSchema.AllowedStatuses.Cast<object>().ToArray());
        _statusBox.SelectedItem = WorkbookSchema.DefaultStatus;

        var acquisitionPanel = CreateDatePanel(_hasAcquisitionDate, _acquisitionDate);
        var inventoryPanel = CreateDatePanel(_hasInventoryDate, _inventoryDate);

        AddField(root, 0, "Инвентарный номер *", _inventoryBox);
        AddField(root, 1, "Наименование *", _nameBox);
        AddField(root, 2, "Категория", _categoryBox);
        AddField(root, 3, "Тип актива", _assetTypeBox);
        AddField(root, 4, "Производитель", _manufacturerBox);
        AddField(root, 5, "Модель", _modelBox);
        AddField(root, 6, "Серийный номер / лицензия", _serialBox);
        AddField(root, 7, "Ответственный", _assigneeBox);
        AddField(root, 8, "Подразделение", _departmentBox);
        AddField(root, 9, "Местоположение", _locationBox);
        AddField(root, 10, "Дата постановки на учёт", acquisitionPanel);
        AddField(root, 11, "Стоимость, руб.", _costBox);
        AddField(root, 12, "Состояние *", _statusBox);
        AddField(root, 13, "Дата инвентаризации", inventoryPanel);
        AddField(root, 14, "Примечание", _noteBox);

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(0, 12, 0, 0)
        };
        var cancel = CreateButton("Отмена", Color.FromArgb(117, 117, 117));
        cancel.DialogResult = DialogResult.Cancel;
        var save = CreateButton("Сохранить", Color.FromArgb(46, 125, 50));
        save.Click += (_, _) => SaveAsset();
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(save);
        root.Controls.Add(buttons, 0, 15);
        root.SetColumnSpan(buttons, 2);

        Controls.Add(scrollHost);
        AcceptButton = save;
        CancelButton = cancel;
        Shown += (_, _) => _inventoryBox.Focus();
    }

    private static void ConfigureTextBox(TextBox textBox, int width, int maxLength)
    {
        textBox.Width = width;
        textBox.MaxLength = maxLength;
        textBox.Margin = new Padding(3, 4, 3, 4);
    }

    private static FlowLayoutPanel CreateDatePanel(CheckBox checkBox, DateTimePicker picker)
    {
        checkBox.Text = "Указать дату";
        checkBox.AutoSize = true;
        checkBox.Margin = new Padding(0, 7, 12, 0);
        checkBox.CheckedChanged += (_, _) => picker.Enabled = checkBox.Checked;
        picker.Format = DateTimePickerFormat.Custom;
        picker.CustomFormat = "dd.MM.yyyy";
        picker.ShowUpDown = true;
        picker.Width = 145;
        picker.Enabled = false;
        picker.Value = DateTime.Today;

        var panel = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = Padding.Empty
        };
        panel.Controls.Add(checkBox);
        panel.Controls.Add(picker);
        return panel;
    }

    private static void AddField(TableLayoutPanel root, int row, string labelText, Control control)
    {
        var label = new Label
        {
            Text = labelText,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(3, 9, 8, 4)
        };
        root.Controls.Add(label, 0, row);
        control.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        root.Controls.Add(control, 1, row);
    }

    private static Button CreateButton(string text, Color color)
    {
        return new Button
        {
            Text = text,
            Width = 110,
            Height = 34,
            FlatStyle = FlatStyle.Flat,
            BackColor = color,
            ForeColor = Color.White,
            Margin = new Padding(8, 0, 0, 0),
            Cursor = Cursors.Hand
        };
    }

    private void SaveAsset()
    {
        try
        {
            var input = new AssetInput(
                _inventoryBox.Text,
                _nameBox.Text,
                _categoryBox.Text,
                _assetTypeBox.Text,
                _manufacturerBox.Text,
                _modelBox.Text,
                _serialBox.Text,
                _assigneeBox.Text,
                _departmentBox.Text,
                _locationBox.Text,
                _hasAcquisitionDate.Checked ? _acquisitionDate.Value.Date : null,
                InputValueParser.ParseDecimal(_costBox.Text),
                _statusBox.SelectedItem?.ToString(),
                _hasInventoryDate.Checked ? _inventoryDate.Value.Date : null,
                _noteBox.Text);

            AssetNormalizer.Normalize(input);
            Value = input;
            DialogResult = DialogResult.OK;
            Close();
        }
        catch (AssetValidationException ex)
        {
            MessageBox.Show(this, ex.Message, "Проверка данных", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
