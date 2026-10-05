using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace ClipCSH
{
    public static class Theme
    {
        public static Color BackgroundColor = Color.FromArgb(255, 255, 255);
        public static Color ForegroundColor = Color.DarkGreen;
        public static Color ButtonColor = Color.FromArgb(28, 151, 234);
        public static Color TextColor = Color.DarkGreen;
        public static float FontSize = 12f; // Set a default font size
        public static Font DefaultFont = new Font("Segoe UI", 12f, FontStyle.Bold); // Default font

        public static void ApplyTheme(Control control)
        {
            if (control is Form)
            {
                control.BackColor = BackgroundColor;
                control.ForeColor = ForegroundColor;
                control.Font = new Font(DefaultFont.FontFamily, FontSize, FontStyle.Bold);
            }

            foreach (Control childControl in control.Controls)
            {
                if (childControl is Button)
                {
                    childControl.BackColor = ButtonColor;
                    childControl.ForeColor = TextColor;
                    childControl.Font = new Font(DefaultFont.FontFamily, FontSize, FontStyle.Bold);
                }
                else if (childControl is Label || childControl is TextBox || childControl is DataGridView)
                {
                    childControl.BackColor = BackgroundColor;
                    childControl.ForeColor = TextColor;
                    childControl.Font = new Font(DefaultFont.FontFamily, FontSize, FontStyle.Bold);
                }
                else
                {
                    // For other controls, apply the general style
                    childControl.BackColor = BackgroundColor;
                    childControl.ForeColor = TextColor;
                    childControl.Font = new Font(DefaultFont.FontFamily, FontSize, FontStyle.Bold);
                }

                // Apply recursively for nested controls
                ApplyTheme(childControl);
            }
        }

    }

}
