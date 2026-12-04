using System.Drawing;
using System.Windows.Forms;

namespace ItAssetRegistry;

public sealed class ConsumableEditorForm : Form
{
    private readonly TextBox _codeBox = new();
    private readonly TextBox _nameBox = new();
    private readonly ComboBox _categoryBox = new();
    private readonly TextBox _unitBox = new();
    private readonly TextBox _stockBox = new();
    private readonly TextBox _minimumBox = new();
    private readonly CheckBox _hasInventoryDate = new();
    private readonly DateTimePicker _inventoryDate = new();
    private readonly TextBox _assigneeBox = new();
    private readonly TextBox _locationBox = new();
    private readonly TextBox _noteBox = new();

    public ConsumableEditorForm()
    {
        Text = "Добавление расходного материала";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(720, 590);
        BuildInterface();
    }

    public ConsumableInput Value { get; private set; } = new(null, null);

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

        ConfigureTextBox(_codeBox, 470, 50);
        ConfigureTextBox(_nameBox, 470, 200);
        _categoryBox.Width = 470;
        _categoryBox.MaxLength = 100;
        _categoryBox.DropDownStyle = ComboBoxStyle.DropDown;
        _categoryBox.Items.AddRange(WorkbookSchema.ConsumableCategories.Cast<object>().ToArray());
        ConfigureTextBox(_unitBox, 220, 30);
        _unitBox.Text = WorkbookSchema.DefaultUnit;
        ConfigureTextBox(_stockBox, 220, 12);
        _stockBox.Text = "0";
        ConfigureTextBox(_minimumBox, 220, 12);
        _minimumBox.Text = "0";
        ConfigureTextBox(_assigneeBox, 470, 150);
        ConfigureTextBox(_locationBox, 470, 255);
        _noteBox.Multiline = true;
        _noteBox.MaxLength = 2000;
        _noteBox.Width = 470;
        _noteBox.Height = 72;
        _noteBox.ScrollBars = ScrollBars.Vertical;

        _inventoryDate.Width = 220;
        _inventoryDate.Format = DateTimePickerFormat.Short;
        _inventoryDate.Enabled = false;
        _hasInventoryDate.CheckedChanged += (_, _) => _inventoryDate.Enabled = _hasInventoryDate.Checked;

        var datePanel = new FlowLayoutPanel
        {
            AutoSize = true,
            Margin = Padding.Empty,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false
        };
        _hasInventoryDate.Text = "Указать";
        _hasInventoryDate.AutoSize = true;
        _hasInventoryDate.Margin = new Padding(3, 8, 10, 3);
        datePanel.Controls.Add(_hasInventoryDate);
        datePanel.Controls.Add(_inventoryDate);

        AddField(root, 0, "Код *", _codeBox);
        AddField(root, 1, "Наименование *", _nameBox);
        AddField(root, 2, "Категория", _categoryBox);
        AddField(root, 3, "Единица измерения", _unitBox);
        AddField(root, 4, "Остаток", _stockBox);
        AddField(root, 5, "Минимальный запас", _minimumBox);
        AddField(root, 6, "Дата инвентаризации", datePanel);
        AddField(root, 7, "Ответственный", _assigneeBox);
        AddField(root, 8, "Местоположение", _locationBox);
        AddField(root, 9, "Примечание", _noteBox);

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
        save.Click += (_, _) => Save();
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(save);
        root.Controls.Add(buttons, 0, 10);
        root.SetColumnSpan(buttons, 2);

        var scrollHost = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
        scrollHost.Controls.Add(root);
        Controls.Add(scrollHost);
        AcceptButton = save;
        CancelButton = cancel;
        Shown += (_, _) => _codeBox.Focus();
    }

    private static void ConfigureTextBox(TextBox box, int width, int maxLength)
    {
        box.Width = width;
        box.MaxLength = maxLength;
        box.Margin = new Padding(3, 8, 3, 3);
    }

    private static void AddField(TableLayoutPanel root, int row, string label, Control control)
    {
        root.Controls.Add(new Label
        {
            Text = label,
            AutoSize = true,
            Margin = new Padding(3, 11, 8, 3),
            ForeColor = Color.FromArgb(60, 60, 60)
        }, 0, row);
        root.Controls.Add(control, 1, row);
    }

    private static Button CreateButton(string text, Color color) => new()
    {
        Text = text,
        Width = 110,
        Height = 34,
        FlatStyle = FlatStyle.Flat,
        BackColor = color,
        ForeColor = Color.White,
        Margin = new Padding(4, 0, 0, 0),
        Cursor = Cursors.Hand
    };

    private void Save()
    {
        try
        {
            var input = new ConsumableInput(
                _codeBox.Text,
                _nameBox.Text,
                _categoryBox.Text,
                _unitBox.Text,
                InputValueParser.ParseInt(_stockBox.Text) ?? 0,
                InputValueParser.ParseInt(_minimumBox.Text) ?? 0,
                _hasInventoryDate.Checked ? _inventoryDate.Value.Date : null,
                _assigneeBox.Text,
                _locationBox.Text,
                _noteBox.Text);

            ConsumableNormalizer.Normalize(input);
            Value = input;
            DialogResult = DialogResult.OK;
            Close();
        }
        catch (AssetValidationException ex)
        {
            MessageBox.Show(this, ex.Message, "Проверка формы", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
