using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelAddIn1
{
    public class CellInfoTooltip : Form
    {
        private Label lblInfo;

        public CellInfoTooltip()
        {
            this.FormBorderStyle = FormBorderStyle.None;
            this.BackColor = Color.FromArgb(255, 255, 225);
            this.StartPosition = FormStartPosition.Manual;
            this.ShowInTaskbar = false;
            this.TopMost = true;
            this.AutoSize = true;
            this.AutoSizeMode = AutoSizeMode.GrowAndShrink;

            lblInfo = new Label
            {
                AutoSize = true,
                Padding = new Padding(8),
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.Black,
                BackColor = Color.Transparent
            };

            this.Controls.Add(lblInfo);

            this.Paint += (s, e) =>
            {
                ControlPaint.DrawBorder(e.Graphics, this.ClientRectangle,
                    Color.Gray, ButtonBorderStyle.Solid);
            };
        }

        public void ShowTooltip(string rowName, string columnName, Point position)
        {
            lblInfo.Text = $"Row: {rowName}\nColumn: {columnName}";
            this.Location = new Point(position.X + 15, position.Y + 15);
            this.Show();
        }

        public new void Hide()
        {
            base.Hide();
        }
    }
}
