// Form1.Designer.cs - Enhanced UI Version
using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace InvoicingApp
{
    partial class Form1
    {
        private IContainer components;
        private TabControl tabControl;
        private Image closeImage;
        private Image plusImage;

        private void InitializeComponent()
        {
            // Initialize the designer container
            this.components = new Container();

            this.Text = "Invoice Management System";
            this.WindowState = FormWindowState.Maximized;
            this.Font = new Font("Segoe UI", 10);
            this.BackColor = Color.FromArgb(249, 250, 251); // Light gray background
            this.StartPosition = FormStartPosition.CenterScreen;
            this.MinimumSize = new Size(1200, 700);

            // Wire up events
            this.FormClosing += Form1_FormClosing;
            this.KeyPreview = true;
            this.KeyDown += Form1_KeyDown;
            this.Load += Form1_Load;

            // Create the close-tab and plus-tab icons with better quality
            closeImage = CreateCloseImage();
            plusImage = CreatePlusImage();

            // TabControl with modern styling
            tabControl = new TabControl
            {
                Dock = DockStyle.Fill,
                DrawMode = TabDrawMode.OwnerDrawFixed,
                Padding = new Point(20, 8),
                BackColor = Color.FromArgb(249, 250, 251),
                ItemSize = new Size(150, 40),
                SizeMode = TabSizeMode.Fixed
            };

            tabControl.DrawItem += TabControl_DrawItem;
            tabControl.MouseDown += TabControl_MouseDown;
            tabControl.SelectedIndexChanged += TabControl_SelectedIndexChanged;

            this.Controls.Add(tabControl);

            // Set icon if available (optional enhancement)
            try
            {
                this.Icon = SystemIcons.Application;
            }
            catch { }
        }

        private Image CreateCloseImage()
        {
            Bitmap bmp = new Bitmap(16, 16);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                // Draw a modern X icon
                using (Pen pen = new Pen(Color.FromArgb(239, 68, 68), 2))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    g.DrawLine(pen, 4, 4, 12, 12);
                    g.DrawLine(pen, 12, 4, 4, 12);
                }
            }
            return bmp;
        }

        private Image CreatePlusImage()
        {
            Bitmap bmp = new Bitmap(20, 20);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                // Draw a modern plus icon with circular background
                using (SolidBrush bgBrush = new SolidBrush(Color.FromArgb(41, 98, 255)))
                {
                    g.FillEllipse(bgBrush, 2, 2, 16, 16);
                }

                using (Pen pen = new Pen(Color.White, 2))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    // Horizontal line
                    g.DrawLine(pen, 6, 10, 14, 10);
                    // Vertical line
                    g.DrawLine(pen, 10, 6, 10, 14);
                }
            }
            return bmp;
        }
    }
}