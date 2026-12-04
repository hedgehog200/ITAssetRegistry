using System.Drawing;
using System.Windows.Forms;

namespace ItAssetRegistry;

public sealed class ReasonDialog : Form
{
    private readonly TextBox _reasonBox = new();
    private readonly string _title;

    public ReasonDialog(Asset asset) : this(asset.InventoryNumber, asset.Name, "Удаление актива")
    {
    }

    public ReasonDialog(string code, string name, string title)
    {
        _title = title;
        Text = title;
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(560, 220);

        var titleLabel = new Label
        {
            Text = $"Удалить {code}?\n{name}",
            AutoSize = false,
            Location = new Point(18, 12),
            Size = new Size(524, 44),
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(40, 40, 40)
        };
        var prompt = new Label
        {
            Text = "Укажите причину удаления (она будет записана в историю):",
            AutoSize = true,
            Location = new Point(18, 72),
            ForeColor = Color.FromArgb(70, 70, 70)
        };
        _reasonBox.Multiline = true;
        _reasonBox.ScrollBars = ScrollBars.Vertical;
        _reasonBox.Location = new Point(18, 96);
        _reasonBox.Size = new Size(524, 62);

        var buttons = new FlowLayoutPanel
        {
            Location = new Point(330, 166),
            Size = new Size(212, 38),
            FlowDirection = FlowDirection.RightToLeft
        };
        var cancel = new Button
        {
            Text = "Отмена",
            DialogResult = DialogResult.Cancel,
            Width = 96,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(117, 117, 117),
            ForeColor = Color.White
        };
        var confirm = new Button
        {
            Text = "Удалить",
            Width = 96,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(183, 28, 28),
            ForeColor = Color.White
        };
        confirm.Click += (_, _) => Confirm();
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(confirm);

        Controls.Add(titleLabel);
        Controls.Add(prompt);
        Controls.Add(_reasonBox);
        Controls.Add(buttons);
        AcceptButton = confirm;
        CancelButton = cancel;
        Shown += (_, _) => _reasonBox.Focus();
    }

    public string Reason => _reasonBox.Text.Trim();

    private void Confirm()
    {
        if (string.IsNullOrWhiteSpace(_reasonBox.Text))
        {
            MessageBox.Show(this, "Укажите причину удаления.", _title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _reasonBox.Focus();
            return;
        }

        DialogResult = DialogResult.OK;
        Close();
    }
}
