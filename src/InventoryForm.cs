using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace ItAssetRegistry;

/// <summary>
/// Диалог инвентаризации: фактический остаток и уточнённый минимальный запас.
/// </summary>
public sealed class InventoryForm : Form
{
    private readonly TextBox _stockBox;
    private readonly TextBox _minimumBox;
    private readonly TextBox _noteBox = new();

    public InventoryForm(Consumable item)
    {
        Text = "Инвентаризация расходного материала";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(540, 370);

        var title = new Label
        {
            Text = $"{item.Code} — {item.Name}",
            AutoSize = false,
            Location = new Point(18, 12),
            Size = new Size(504, 40),
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(40, 40, 40)
        };
        var hint = new Label
        {
            Text = $"Учётный остаток: {item.Stock} {item.Unit}; минимальный запас: {item.MinimumStock} {item.Unit}.",
            AutoSize = true,
            Location = new Point(18, 52),
            ForeColor = Color.FromArgb(80, 80, 80)
        };

        _stockBox = CreateCountBox(new Point(150, 88), item.Stock);
        _minimumBox = CreateCountBox(new Point(150, 124), item.MinimumStock);
        _noteBox.Location = new Point(150, 160);
        _noteBox.Size = new Size(372, 72);
        _noteBox.Multiline = true;
        _noteBox.ScrollBars = ScrollBars.Vertical;
        _noteBox.MaxLength = 2000;
        _noteBox.PlaceholderText = "Причина расхождения, номер акта (необязательно)";

        var buttons = new FlowLayoutPanel
        {
            Location = new Point(280, 316),
            Size = new Size(242, 38),
            FlowDirection = FlowDirection.RightToLeft
        };
        var cancel = CreateButton("Отмена", Color.FromArgb(117, 117, 117), DialogResult.Cancel);
        var save = CreateButton("Сохранить остаток", Color.FromArgb(46, 125, 50), DialogResult.None);
        save.Click += (_, _) => Save();
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(save);

        Controls.Add(title);
        Controls.Add(hint);
        Controls.Add(new Label
        {
            Text = "Фактический остаток *",
            AutoSize = true,
            Location = new Point(18, 92)
        });
        Controls.Add(_stockBox);
        Controls.Add(new Label
        {
            Text = "Минимальный запас *",
            AutoSize = true,
            Location = new Point(18, 128)
        });
        Controls.Add(_minimumBox);
        Controls.Add(new Label
        {
            Text = "Примечание",
            AutoSize = true,
            Location = new Point(18, 164)
        });
        Controls.Add(_noteBox);
        Controls.Add(buttons);

        AcceptButton = save;
        CancelButton = cancel;
        Shown += (_, _) => _stockBox.Focus();
    }

    public ConsumableInventoryInput Value { get; private set; } = new(0, 0);

    private static TextBox CreateCountBox(Point location, int value) => new()
    {
        Location = location,
        Size = new Size(120, 26),
        MaxLength = 12,
        Text = value.ToString(CultureInfo.InvariantCulture)
    };

    private static Button CreateButton(string text, Color color, DialogResult result) => new()
    {
        Text = text,
        Width = text.Length > 10 ? 180 : 96,
        Height = 32,
        FlatStyle = FlatStyle.Flat,
        BackColor = color,
        ForeColor = Color.White,
        DialogResult = result
    };

    private void Save()
    {
        try
        {
            Value = new ConsumableInventoryInput(
                InputValueParser.ParseInt(_stockBox.Text) ?? -1,
                InputValueParser.ParseInt(_minimumBox.Text) ?? -1,
                _noteBox.Text);
            if (Value.CountedStock < 0 || Value.MinimumStock < 0)
            {
                throw new AssetValidationException("Остаток и минимальный запас не могут быть отрицательными.");
            }

            DialogResult = DialogResult.OK;
            Close();
        }
        catch (AssetValidationException ex)
        {
            MessageBox.Show(this, ex.Message, "Инвентаризация", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
