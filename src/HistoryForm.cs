using System.Drawing;
using System.Windows.Forms;

namespace ItAssetRegistry;

public sealed class HistoryForm : Form
{
    public HistoryForm(IReadOnlyList<AuditEntry> entries)
    {
        Text = "История операций";
        StartPosition = FormStartPosition.CenterParent;
        MinimumSize = new Size(920, 450);
        Size = new Size(1120, 650);
        ShowInTaskbar = false;

        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            ReadOnly = true,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            GridColor = Color.FromArgb(225, 229, 234),
            EnableHeadersVisualStyles = false
        };
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(31, 78, 121);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font(grid.Font, FontStyle.Bold);
        grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.OperationAt),
            HeaderText = "Дата и время",
            FillWeight = 120
        });
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.Operation),
            HeaderText = "Операция",
            FillWeight = 85
        });
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.InventoryNumber),
            HeaderText = "Инвентарный №",
            FillWeight = 100
        });
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.Name),
            HeaderText = "Наименование",
            FillWeight = 180
        });
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.PreviousStatus),
            HeaderText = "Прежнее состояние",
            FillWeight = 110
        });
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.User),
            HeaderText = "Пользователь",
            FillWeight = 110
        });
        grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            DataPropertyName = nameof(AuditEntry.Comment),
            HeaderText = "Комментарий",
            FillWeight = 220
        });
        grid.DataSource = entries.ToList();

        var close = new Button
        {
            Text = "Закрыть",
            DialogResult = DialogResult.OK,
            Width = 100,
            Height = 32,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(55, 96, 145),
            ForeColor = Color.White,
            Dock = DockStyle.Right
        };
        var bottom = new Panel { Dock = DockStyle.Bottom, Height = 45, Padding = new Padding(8) };
        bottom.Controls.Add(close);
        Controls.Add(grid);
        Controls.Add(bottom);
        AcceptButton = close;
        CancelButton = close;
    }
}
