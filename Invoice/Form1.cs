// Form1.cs - Enhanced UI Version
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using System.Drawing.Printing;
using MySql.Data.MySqlClient;

namespace InvoicingApp
{
    public partial class Form1 : Form
    {
        // Column-name constants
        private static class Columns
        {
            public const string SrNo = "SrNo";
            public const string ProductEn = "ProductEn";
            public const string ProductHi = "ProductHi";
            public const string Quantity = "Quantity";
            public const string Price = "Price";
            public const string Amount = "Amount";
            public const string Delete = "Delete";
        }

        // Professional Color Scheme
        private static class UIColors
        {
            public static readonly Color Primary = Color.FromArgb(41, 98, 255);
            public static readonly Color PrimaryDark = Color.FromArgb(33, 78, 204);
            public static readonly Color Success = Color.FromArgb(16, 185, 129);
            public static readonly Color Danger = Color.FromArgb(239, 68, 68);
            public static readonly Color Warning = Color.FromArgb(245, 158, 11);
            public static readonly Color Info = Color.FromArgb(59, 130, 246);
            public static readonly Color Secondary = Color.FromArgb(107, 114, 128);
            public static readonly Color Background = Color.FromArgb(249, 250, 251);
            public static readonly Color Surface = Color.White;
            public static readonly Color Border = Color.FromArgb(229, 231, 235);
            public static readonly Color TextPrimary = Color.FromArgb(17, 24, 39);
            public static readonly Color TextSecondary = Color.FromArgb(107, 114, 128);
            public static readonly Color GridHeader = Color.FromArgb(31, 41, 55);
            public static readonly Color GridAlt = Color.FromArgb(249, 250, 251);
        }

        private const string ConnectionString =
            "server=localhost;user=root;password=075Amm@129;database=invoicingDB;";

        private readonly List<string> allProducts = new List<string>();
        private readonly Dictionary<string, string> productDictionary
            = new Dictionary<string, string>();
        private readonly PrintDocument printDoc = new PrintDocument();

        public Form1()
        {
            InitializeComponent();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                components?.Dispose();
                printDoc?.Dispose();
            }
            base.Dispose(disposing);
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            LoadAllProductsWithRetry();
            printDoc.PrintPage += PrintDoc_PrintPage;
            AddNewInvoiceTab();
        }

        #region Product Loading

        private void LoadAllProductsWithRetry(int maxRetries = 3, int delayMs = 500)
        {
            for (int attempt = 1; attempt <= maxRetries; attempt++)
            {
                try
                {
                    LoadAllProducts();
                    return;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Attempt {attempt} failed: {ex.Message}");
                    if (attempt == maxRetries)
                        MessageBox.Show(
                            $"Failed to load products after {maxRetries} attempts:\n{ex.Message}",
                            "Database Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error
                        );
                    else
                        Thread.Sleep(delayMs);
                }
            }
        }

        private void LoadAllProducts()
        {
            allProducts.Clear();
            productDictionary.Clear();

            using (MySqlConnection conn = new MySqlConnection(ConnectionString))
            {
                conn.Open();
                using (MySqlCommand cmd = new MySqlCommand(
                    "SELECT name_en, name_hi FROM products", conn))
                using (MySqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        string en = reader.GetString("name_en");
                        string hi = reader.GetString("name_hi");
                        allProducts.Add(en);
                        productDictionary[en] = hi;
                    }
                }
            }
        }

        private string GetHindiNameFromCache(string eng)
        {
            if (string.IsNullOrWhiteSpace(eng)) return null;
            if (productDictionary.TryGetValue(eng, out string hi))
                return hi;
            return null;
        }

        #endregion

        #region Keyboard & Shortcuts

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Enter && tabControl.SelectedTab != null)
            {
                DataGridView dgv = ActiveGrid();
                if (dgv?.CurrentCell != null)
                {
                    int row = dgv.CurrentCell.RowIndex;
                    string col = dgv.CurrentCell.OwningColumn.Name;
                    if (col == Columns.Quantity)
                    {
                        dgv.EndEdit();
                        dgv.CurrentCell = dgv.Rows[row].Cells[Columns.Price];
                        dgv.BeginEdit(true);
                        return true;
                    }
                    if (col == Columns.Price)
                    {
                        dgv.EndEdit();
                        AddRowCurrentGridAndFocus();
                        return true;
                    }
                }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void Form1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.N)
            {
                AddNewInvoiceTab();
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.L)
            {
                AddRowCurrentGridAndFocus();
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.P)
            {
                BeginPrint(tabControl.SelectedTab);
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.D)
            {
                DeleteLastRow();
                e.Handled = true;
            }
        }

        private void DeleteLastRow()
        {
            DataGridView dgv = ActiveGrid();
            if (dgv == null) return;

            if (dgv.Rows.Count > 0)
            {
                dgv.Rows.RemoveAt(dgv.Rows.Count - 1);
                if (dgv.Rows.Count == 0)
                    dgv.Rows.Add();
                RenumberRows(dgv);
                UpdateTotal(dgv);
            }
        }

        private void ShowShortcutInfo()
        {
            using (Form infoForm = new Form())
            {
                infoForm.Text = "Keyboard Shortcuts";
                infoForm.Size = new Size(420, 320);
                infoForm.StartPosition = FormStartPosition.CenterParent;
                infoForm.FormBorderStyle = FormBorderStyle.None;
                infoForm.MaximizeBox = false;
                infoForm.MinimizeBox = false;
                infoForm.BackColor = UIColors.Surface;
                infoForm.Padding = new Padding(0);

                // Header Panel
                Panel headerPanel = new Panel
                {
                    Dock = DockStyle.Top,
                    Height = 60,
                    BackColor = UIColors.Primary,
                    Padding = new Padding(20, 0, 20, 0)
                };

                Label lblTitle = new Label
                {
                    Text = "⌨️ Keyboard Shortcuts",
                    Font = new Font("Segoe UI", 14, FontStyle.Bold),
                    ForeColor = Color.White,
                    AutoSize = true,
                    Location = new Point(20, 18)
                };
                headerPanel.Controls.Add(lblTitle);
                infoForm.Controls.Add(headerPanel);

                // Content Panel
                Panel contentPanel = new Panel
                {
                    Dock = DockStyle.Fill,
                    BackColor = UIColors.Surface,
                    Padding = new Padding(30, 20, 30, 20)
                };

                Tuple<string, string>[] shortcuts = new[]
                {
                    Tuple.Create("Ctrl + N", "Create New Invoice"),
                    Tuple.Create("Ctrl + L", "Add New Row"),
                    Tuple.Create("Ctrl + P", "Print Invoice"),
                    Tuple.Create("Ctrl + D", "Delete Last Row"),
                    Tuple.Create("Enter", "Navigate to Next Field")
                };

                int y = 10;
                foreach (Tuple<string, string> t in shortcuts)
                {
                    Panel shortcutRow = new Panel
                    {
                        Location = new Point(0, y),
                        Size = new Size(360, 36),
                        BackColor = UIColors.GridAlt,
                        Padding = new Padding(15, 8, 15, 8)
                    };

                    Label lblKey = new Label
                    {
                        Text = t.Item1,
                        AutoSize = false,
                        Width = 120,
                        Font = new Font("Consolas", 9, FontStyle.Bold),
                        ForeColor = UIColors.Primary,
                        Location = new Point(0, 8),
                        TextAlign = ContentAlignment.MiddleLeft
                    };

                    Label lblDesc = new Label
                    {
                        Text = t.Item2,
                        AutoSize = false,
                        Width = 220,
                        Font = new Font("Segoe UI", 9),
                        ForeColor = UIColors.TextPrimary,
                        Location = new Point(130, 8),
                        TextAlign = ContentAlignment.MiddleLeft
                    };

                    shortcutRow.Controls.AddRange(new Control[] { lblKey, lblDesc });
                    contentPanel.Controls.Add(shortcutRow);
                    y += 42;
                }

                infoForm.Controls.Add(contentPanel);

                // Footer Panel
                Panel footerPanel = new Panel
                {
                    Dock = DockStyle.Bottom,
                    Height = 70,
                    BackColor = UIColors.Background,
                    Padding = new Padding(20)
                };

                Button btnClose = new Button
                {
                    Text = "Got it!",
                    Width = 100,
                    Height = 36,
                    Location = new Point(160, 17),
                    DialogResult = DialogResult.OK,
                    FlatStyle = FlatStyle.Flat,
                    BackColor = UIColors.Primary,
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnClose.FlatAppearance.BorderSize = 0;
                footerPanel.Controls.Add(btnClose);
                infoForm.Controls.Add(footerPanel);

                infoForm.AcceptButton = btnClose;
                infoForm.ShowDialog(this);
            }
        }

        #endregion

        #region Tabs & Grids

        private void AddNewInvoiceTab()
        {
            tabControl.SuspendLayout();

            // remove existing '+' tab
            TabPage plusTab = null;
            foreach (TabPage t in tabControl.TabPages)
                if (t.Name == "plusTab")
                    plusTab = t;
            if (plusTab != null)
                tabControl.TabPages.Remove(plusTab);

            // create new invoice tab
            TabPage tab = new TabPage($"Invoice {tabControl.TabCount + 1}")
            {
                Name = "invoice" + Guid.NewGuid(),
                BackColor = UIColors.Background
            };

            Panel panel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = UIColors.Background,
                Padding = new Padding(20)
            };

            // Header Card
            Panel headerCard = new Panel
            {
                Location = new Point(20, 20),
                Size = new Size(1120, 80),
                BackColor = UIColors.Surface,
                Padding = new Padding(20)
            };

            // Add shadow effect simulation
            headerCard.Paint += (s, e) =>
            {
                e.Graphics.DrawRectangle(new Pen(UIColors.Border), 0, 0, headerCard.Width - 1, headerCard.Height - 1);
            };

            Label lblCust = new Label
            {
                Text = "Customer Name",
                Location = new Point(15, 12),
                Width = 120,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                ForeColor = UIColors.TextSecondary
            };

            TextBox txtCust = new TextBox
            {
                Name = "txtCustomer",
                Location = new Point(15, 35),
                Width = 280,
                Font = new Font("Segoe UI", 11),
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = UIColors.Surface
            };
            txtCust.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter && !string.IsNullOrWhiteSpace(txtCust.Text))
                {
                    tab.Text = txtCust.Text.Trim();
                    BeginEditFirstProduct(panel);
                    e.Handled = true;
                }
            };

            headerCard.Controls.AddRange(new Control[] { lblCust, txtCust });
            panel.Controls.Add(headerCard);

            // Action Buttons Panel
            Panel actionPanel = new Panel
            {
                Location = new Point(20, 110),
                Size = new Size(1120, 50),
                BackColor = UIColors.Surface,
                Padding = new Padding(15, 10, 15, 10)
            };

            actionPanel.Paint += (s, e) =>
            {
                e.Graphics.DrawRectangle(new Pen(UIColors.Border), 0, 0, actionPanel.Width - 1, actionPanel.Height - 1);
            };

            int btnX = 10;
            Button btnAddRow = CreateActionButton("➕ Add Row", btnX, UIColors.Primary);
            btnAddRow.Click += (s, e) => AddRowCurrentGridAndFocus();
            actionPanel.Controls.Add(btnAddRow);
            btnX += 130;

            Button btnAddProduct = CreateActionButton("🆕 New Product", btnX, UIColors.Success);
            btnAddProduct.Click += (s, e) => ShowAddProductDialog();
            actionPanel.Controls.Add(btnAddProduct);
            btnX += 140;

            Button btnPrint = CreateActionButton("🖨️ Print", btnX, UIColors.Info);
            btnPrint.Click += (s, e) => BeginPrint(tab);
            actionPanel.Controls.Add(btnPrint);
            btnX += 110;

            Button btnBackup = CreateActionButton("💾 Backup", btnX, UIColors.Secondary);
            btnBackup.Click += (s, e) => BackupProductsToCSV();
            actionPanel.Controls.Add(btnBackup);
            btnX += 120;

            Button btnClear = CreateActionButton("🗑️ Clear", btnX, UIColors.Danger);
            btnClear.Click += (s, e) => ClearInvoice(tab);
            actionPanel.Controls.Add(btnClear);
            btnX += 110;

            Button btnInfo = CreateActionButton("ℹ️", btnX, UIColors.Secondary);
            btnInfo.Width = 40;
            btnInfo.Click += (s, e) => ShowShortcutInfo();
            actionPanel.Controls.Add(btnInfo);

            panel.Controls.Add(actionPanel);

            // DataGridView Container
            Panel gridContainer = new Panel
            {
                Location = new Point(20, 170),
                Size = new Size(1120, 340),
                BackColor = UIColors.Surface,
                Padding = new Padding(0)
            };

            gridContainer.Paint += (s, e) =>
            {
                e.Graphics.DrawRectangle(new Pen(UIColors.Border), 0, 0, gridContainer.Width - 1, gridContainer.Height - 1);
            };

            DataGridView dgv = CreateInvoiceGrid();
            dgv.Location = new Point(0, 0);
            gridContainer.Controls.Add(dgv);
            panel.Controls.Add(gridContainer);

            // Total Panel
            Panel totalPanel = new Panel
            {
                Location = new Point(20, 520),
                Size = new Size(1120, 60),
                BackColor = UIColors.Surface,
                Padding = new Padding(20)
            };

            totalPanel.Paint += (s, e) =>
            {
                e.Graphics.DrawRectangle(new Pen(UIColors.Border), 0, 0, totalPanel.Width - 1, totalPanel.Height - 1);
            };

            Label lblTotalLabel = new Label
            {
                Text = "Grand Total:",
                Location = new Point(820, 18),
                AutoSize = true,
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = UIColors.TextSecondary
            };

            Label lblTotal = new Label
            {
                Name = "lblTotal",
                Text = "₹ 0.00",
                Location = new Point(960, 15),
                AutoSize = false,
                Width = 140,
                Height = 30,
                Font = new Font("Segoe UI", 14, FontStyle.Bold),
                ForeColor = UIColors.Primary,
                TextAlign = ContentAlignment.MiddleRight
            };

            totalPanel.Controls.AddRange(new Control[] { lblTotalLabel, lblTotal });
            panel.Controls.Add(totalPanel);

            tab.Controls.Add(panel);
            tabControl.TabPages.Add(tab);
            tabControl.SelectedTab = tab;
            txtCust.Focus();

            // add '+' tab back
            TabPage newPlus = new TabPage { Name = "plusTab", Text = "" };
            tabControl.TabPages.Add(newPlus);
            tabControl.ResumeLayout();
        }

        private Button CreateActionButton(string text, int x, Color bgColor)
        {
            Button btn = new Button
            {
                Text = text,
                Location = new Point(x, 5),
                Width = text.Length > 5 ? 120 : 100,
                Height = 32,
                FlatStyle = FlatStyle.Flat,
                BackColor = bgColor,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                Cursor = Cursors.Hand,
                TabStop = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = ControlPaint.Dark(bgColor, 0.1f);
            return btn;
        }

        private DataGridView CreateInvoiceGrid()
        {
            DataGridView dgv = new DataGridView
            {
                Size = new Size(1120, 340),
                AutoGenerateColumns = false,
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                EnableHeadersVisualStyles = false,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = UIColors.Border,
                BackgroundColor = UIColors.Surface,
                BorderStyle = BorderStyle.None,
                AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = UIColors.GridAlt,
                    SelectionBackColor = Color.FromArgb(219, 234, 254),
                    SelectionForeColor = UIColors.TextPrimary
                },
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = UIColors.Surface,
                    ForeColor = UIColors.TextPrimary,
                    SelectionBackColor = Color.FromArgb(219, 234, 254),
                    SelectionForeColor = UIColors.TextPrimary,
                    Font = new Font("Segoe UI", 10)
                },
                ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = UIColors.GridHeader,
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 10, FontStyle.Bold),
                    Alignment = DataGridViewContentAlignment.MiddleLeft,
                    Padding = new Padding(10, 5, 5, 5)
                },
                ColumnHeadersHeight = 44,
                RowTemplate = { Height = 38 }
            };

            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = Columns.SrNo,
                HeaderText = "Sr. No.",
                ReadOnly = true,
                Width = 80
            });
            dgv.Columns.Add(new DataGridViewComboBoxColumn
            {
                Name = Columns.ProductEn,
                HeaderText = "Product (English)",
                Width = 240,
                DataSource = allProducts
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = Columns.ProductHi,
                HeaderText = "Product (हिंदी)",
                ReadOnly = true,
                Width = 240
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = Columns.Quantity,
                HeaderText = "Qty",
                Width = 100
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = Columns.Price,
                HeaderText = "Price (₹)",
                Width = 120
            });
            dgv.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = Columns.Amount,
                HeaderText = "Amount (₹)",
                ReadOnly = true,
                Width = 140
            });

            DataGridViewButtonColumn deleteCol = new DataGridViewButtonColumn
            {
                Name = Columns.Delete,
                Text = "✕",
                UseColumnTextForButtonValue = true,
                Width = 80
            };
            deleteCol.DefaultCellStyle.BackColor = UIColors.Danger;
            deleteCol.DefaultCellStyle.ForeColor = Color.White;
            deleteCol.DefaultCellStyle.SelectionBackColor = ControlPaint.Dark(UIColors.Danger, 0.1f);
            deleteCol.DefaultCellStyle.SelectionForeColor = Color.White;
            dgv.Columns.Add(deleteCol);

            dgv.Rows.Add();
            RenumberRows(dgv);

            dgv.EditingControlShowing += dgv_EditingControlShowing;
            dgv.CellEndEdit += dgv_CellEndEdit;
            dgv.CellValidating += dgv_CellValidating;
            dgv.CellContentClick += dgv_CellContentClick;

            return dgv;
        }

        #endregion

        #region DataGridView Events

        private void dgv_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
            DataGridView dgv = (DataGridView)sender;
            if (dgv.CurrentCell.OwningColumn.Name == Columns.ProductEn
                && e.Control is ComboBox cb)
            {
                cb.DropDownStyle = ComboBoxStyle.DropDown;
                cb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                cb.AutoCompleteSource = AutoCompleteSource.ListItems;
                cb.KeyDown -= ProdCombo_KeyDown;
                cb.KeyDown += ProdCombo_KeyDown;
            }
        }

        private void ProdCombo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && sender is ComboBox cb)
            {
                DataGridView dgv = ActiveGrid();
                int row = dgv.CurrentCell.RowIndex;
                string eng = cb.Text.Trim();
                dgv.CurrentCell.Value = eng;
                FillHindi(dgv, row, eng);

                dgv.CurrentCell = dgv.Rows[row].Cells[Columns.Quantity];
                dgv.BeginEdit(true);
                e.Handled = true;
            }
        }

        private void dgv_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            DataGridView dgv = (DataGridView)sender;
            string col = dgv.Columns[e.ColumnIndex].Name;
            int row = e.RowIndex;

            if (col == Columns.ProductEn)
            {
                FillHindi(dgv, row,
                    dgv.Rows[row].Cells[Columns.ProductEn].Value as string);
            }
            else if (col == Columns.Quantity || col == Columns.Price)
            {
                int qty;
                decimal price;
                int.TryParse(
                    Convert.ToString(
                        dgv.Rows[row].Cells[Columns.Quantity].Value), out qty);
                decimal.TryParse(
                    Convert.ToString(
                        dgv.Rows[row].Cells[Columns.Price].Value), out price);

                dgv.Rows[row].Cells[Columns.Amount].Value
                    = (qty * price).ToString("0.00");
            }

            RenumberRows(dgv);
            UpdateTotal(dgv);
        }

        private void dgv_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            DataGridView dgv = (DataGridView)sender;
            string name = dgv.Columns[e.ColumnIndex].Name;
            string val = e.FormattedValue.ToString();

            if (name == Columns.Quantity
                && !string.IsNullOrWhiteSpace(val)
                && !int.TryParse(val, out _))
            {
                MessageBox.Show("Please enter a valid quantity (whole number).",
                    "Invalid Input", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                e.Cancel = true;
            }
            if (name == Columns.Price
                && !string.IsNullOrWhiteSpace(val)
                && !decimal.TryParse(val, out _))
            {
                MessageBox.Show("Please enter a valid price (decimal number).",
                    "Invalid Input", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                e.Cancel = true;
            }
        }

        private void dgv_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            DataGridView dgv = (DataGridView)sender;
            if (e.ColumnIndex == dgv.Columns[Columns.Delete].Index
                && e.RowIndex >= 0)
            {
                if (MessageBox.Show(
                    "Are you sure you want to delete this row?",
                    "Confirm Delete",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    dgv.Rows.RemoveAt(e.RowIndex);
                    if (dgv.Rows.Count == 0)
                        dgv.Rows.Add();
                    RenumberRows(dgv);
                    UpdateTotal(dgv);
                }
            }
        }

        #endregion

        #region Helpers

        private void FillHindi(DataGridView dgv, int row, string eng)
        {
            string hi = GetHindiNameFromCache(eng);
            if (hi == null)
            {
                if (MessageBox.Show(
                    "Product not found in database. Do you want to continue without Hindi translation?",
                    "Product Not Found",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning) == DialogResult.Yes)
                {
                    dgv.Rows[row].Cells[Columns.ProductHi].Value = "";
                }
                else
                {
                    dgv.CurrentCell = dgv.Rows[row].Cells[Columns.ProductEn];
                }
            }
            else
            {
                dgv.Rows[row].Cells[Columns.ProductHi].Value = hi;
            }
        }

        private void RenumberRows(DataGridView dgv)
        {
            for (int i = 0; i < dgv.Rows.Count; i++)
            {
                dgv.Rows[i].Cells[Columns.SrNo].Value = (i + 1).ToString();
            }
        }

        private void UpdateTotal(DataGridView dgv)
        {
            decimal total = 0m;
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (decimal.TryParse(
                    Convert.ToString(r.Cells[Columns.Amount].Value),
                    out decimal amt))
                {
                    total += amt;
                }
            }

            if (tabControl.SelectedTab?.Controls[0] is Panel pnl)
            {
                Control[] found = pnl.Controls.Find("lblTotal", true);
                if (found.Length == 1 && found[0] is Label lbl)
                    lbl.Text = $"₹ {total:0.00}";
            }
        }

        private DataGridView ActiveGrid()
        {
            if (tabControl.SelectedTab?.Controls[0] is Panel pnl)
                return pnl.Controls.OfType<DataGridView>().FirstOrDefault();
            return null;
        }

        private void BeginEditFirstProduct(Panel panel)
        {
            DataGridView dgv = panel.Controls.OfType<DataGridView>().FirstOrDefault();
            if (dgv != null)
            {
                dgv.CurrentCell = dgv.Rows[0].Cells[Columns.ProductEn];
                dgv.BeginEdit(true);
            }
        }

        private void ClearInvoice(TabPage tab)
        {
            if (MessageBox.Show(
                "Are you sure you want to close this invoice? All unsaved data will be lost.",
                "Confirm Close",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning) == DialogResult.Yes)
            {
                tabControl.TabPages.Remove(tab);
                if (tabControl.TabPages.Count == 1)
                    this.Close();
            }
        }

        private void AddRowCurrentGridAndFocus()
        {
            DataGridView dgv = ActiveGrid();
            if (dgv == null) return;

            dgv.Rows.Add();
            RenumberRows(dgv);
            int idx = dgv.Rows.Count - 1;
            dgv.CurrentCell = dgv.Rows[idx].Cells[Columns.ProductEn];
            dgv.BeginEdit(true);
        }

        #endregion

        #region Printing

        private void BeginPrint(TabPage tab)
        {
            printDoc.DocumentName = tab.Text;
            printDoc.DefaultPageSettings.PaperSize
                = new PaperSize("Thermal80mm", 315, 10000);

            using (PrintDialog pd = new PrintDialog { Document = printDoc })
            {
                if (pd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        printDoc.Print();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Print error: {ex.Message}",
                            "Print Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void PrintDoc_PrintPage(
            object sender, PrintPageEventArgs e)
        {
            DataGridView dgv = ActiveGrid();
            if (dgv == null) return;

            float left = e.MarginBounds.Left;
            float y = e.MarginBounds.Top;
            float[] colW = new float[] { 30, 120, 40, 40, 50 };
            string[] hdr = new string[]
            {
                "Sr.", "Product (Hi)", "Qty", "Price", "Amt"
            };

            using (Font fHdr = new Font("Arial", 8, FontStyle.Bold))
            using (Font fCell = new Font("Arial", 8))
            {
                float rowH = fCell.GetHeight(e.Graphics) + 4;
                float x = left;

                for (int i = 0; i < hdr.Length; i++)
                {
                    e.Graphics.DrawString(
                        hdr[i], fHdr, Brushes.Black, x, y);
                    x += colW[i];
                }
                y += rowH;

                foreach (DataGridViewRow row in dgv.Rows)
                {
                    if (row.IsNewRow) continue;
                    x = left;
                    object[] vals = new object[]
                    {
                        row.Cells[Columns.SrNo].Value,
                        row.Cells[Columns.ProductHi].Value,
                        row.Cells[Columns.Quantity].Value,
                        row.Cells[Columns.Price].Value,
                        row.Cells[Columns.Amount].Value
                    };
                    for (int i = 0; i < vals.Length; i++)
                    {
                        e.Graphics.DrawString(
                            Convert.ToString(vals[i]),
                            fCell, Brushes.Black, x, y);
                        x += colW[i];
                    }
                    y += rowH;
                }

                decimal total = 0m;
                foreach (DataGridViewRow row in dgv.Rows)
                {
                    if (decimal.TryParse(
                        Convert.ToString(row.Cells[Columns.Amount].Value),
                        out decimal amt))
                    {
                        total += amt;
                    }
                }

                string lblText = "Total:";
                string valText = total.ToString("0.00");
                SizeF lblSz = e.Graphics.MeasureString(lblText, fHdr);
                SizeF valSz = e.Graphics.MeasureString(valText, fHdr);
                float rightEdge = e.MarginBounds.Right;
                float tx = rightEdge - (lblSz.Width + valSz.Width) - 5;
                float ty = y + 5;

                e.Graphics.DrawString(lblText, fHdr, Brushes.Black, tx, ty);
                e.Graphics.DrawString(valText, fHdr, Brushes.Black,
                    tx + lblSz.Width + 3, ty);
            }

            e.HasMorePages = false;
        }

        #endregion

        #region Add-Product Dialog & Backup

        private void ShowAddProductDialog()
        {
            using (Form dlg = new Form())
            {
                dlg.Text = "Add New Product";
                dlg.Size = new Size(480, 340);
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.FormBorderStyle = FormBorderStyle.None;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.BackColor = UIColors.Surface;

                // Header
                Panel headerPanel = new Panel
                {
                    Dock = DockStyle.Top,
                    Height = 60,
                    BackColor = UIColors.Success,
                    Padding = new Padding(20, 0, 20, 0)
                };

                Label lblHeader = new Label
                {
                    Text = "🆕 Add New Product",
                    Font = new Font("Segoe UI", 14, FontStyle.Bold),
                    ForeColor = Color.White,
                    AutoSize = true,
                    Location = new Point(20, 18)
                };
                headerPanel.Controls.Add(lblHeader);
                dlg.Controls.Add(headerPanel);

                // Content
                Panel contentPanel = new Panel
                {
                    Location = new Point(0, 60),
                    Size = new Size(480, 200),
                    BackColor = UIColors.Surface,
                    Padding = new Padding(30)
                };

                Label lblEn = new Label
                {
                    Text = "English Name",
                    Location = new Point(30, 20),
                    AutoSize = true,
                    Font = new Font("Segoe UI", 9, FontStyle.Bold),
                    ForeColor = UIColors.TextSecondary
                };

                TextBox txtEn = new TextBox
                {
                    Location = new Point(30, 45),
                    Width = 410,
                    Font = new Font("Segoe UI", 11),
                    BorderStyle = BorderStyle.FixedSingle
                };

                Label lblHi = new Label
                {
                    Text = "Hindi Name (हिंदी नाम)",
                    Location = new Point(30, 90),
                    AutoSize = true,
                    Font = new Font("Segoe UI", 9, FontStyle.Bold),
                    ForeColor = UIColors.TextSecondary
                };

                TextBox txtHi = new TextBox
                {
                    Location = new Point(30, 115),
                    Width = 410,
                    Font = new Font("Segoe UI", 11),
                    ReadOnly = true,
                    BorderStyle = BorderStyle.FixedSingle,
                    BackColor = UIColors.GridAlt
                };

                contentPanel.Controls.AddRange(new Control[]
                {
                    lblEn, txtEn, lblHi, txtHi
                });
                dlg.Controls.Add(contentPanel);

                // Footer
                Panel footerPanel = new Panel
                {
                    Dock = DockStyle.Bottom,
                    Height = 80,
                    BackColor = UIColors.Background,
                    Padding = new Padding(30, 20, 30, 20)
                };

                Button btnTranslate = new Button
                {
                    Text = "🌐 Translate",
                    Location = new Point(30, 20),
                    Width = 120,
                    Height = 36,
                    FlatStyle = FlatStyle.Flat,
                    BackColor = UIColors.Info,
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnTranslate.FlatAppearance.BorderSize = 0;
                btnTranslate.Click += (s, e) =>
                {
                    string en = txtEn.Text.Trim();
                    if (string.IsNullOrEmpty(en))
                    {
                        MessageBox.Show("Please enter the English name first.",
                            "Input Required", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    try
                    {
                        txtHi.Text = TranslateToHindi(en);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Translation failed: " + ex.Message,
                            "Translation Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                };

                Button btnSave = new Button
                {
                    Text = "💾 Save",
                    Location = new Point(170, 20),
                    Width = 100,
                    Height = 36,
                    FlatStyle = FlatStyle.Flat,
                    BackColor = UIColors.Success,
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSave.FlatAppearance.BorderSize = 0;
                btnSave.Click += (s, e) =>
                {
                    string en = txtEn.Text.Trim();
                    string hi = txtHi.Text.Trim();
                    if (string.IsNullOrEmpty(en) || string.IsNullOrEmpty(hi))
                    {
                        MessageBox.Show(
                            "Both English and Hindi names are required.",
                            "Input Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    try
                    {
                        SaveNewProduct(en, hi);
                        MessageBox.Show("Product saved successfully!",
                            "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        dlg.Close();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error saving product: " + ex.Message,
                            "Save Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                };

                Button btnCancel = new Button
                {
                    Text = "✕ Cancel",
                    Location = new Point(290, 20),
                    Width = 100,
                    Height = 36,
                    FlatStyle = FlatStyle.Flat,
                    BackColor = UIColors.Danger,
                    ForeColor = Color.White,
                    Font = new Font("Segoe UI", 9, FontStyle.Bold),
                    Cursor = Cursors.Hand,
                    DialogResult = DialogResult.Cancel
                };
                btnCancel.FlatAppearance.BorderSize = 0;

                footerPanel.Controls.AddRange(new Control[]
                {
                    btnTranslate, btnSave, btnCancel
                });
                dlg.Controls.Add(footerPanel);

                dlg.AcceptButton = btnSave;
                dlg.CancelButton = btnCancel;
                dlg.ShowDialog(this);
            }
        }

        private string TranslateToHindi(string en)
        {
            using (WebClient wc = new WebClient { Encoding = Encoding.UTF8 })
            {
                string url = $"https://translate.googleapis.com/translate_a/"
                           + $"single?client=gtx&sl=en&tl=hi&dt=t&q="
                           + Uri.EscapeDataString(en);
                string json = wc.DownloadString(url);
                Match m = Regex.Match(json, "\\[\\[\\[\"(.*?)\"");
                if (m.Success) return m.Groups[1].Value;
                throw new Exception("Unexpected translation response.");
            }
        }

        private void SaveNewProduct(string en, string hi)
        {
            using (MySqlConnection conn = new MySqlConnection(ConnectionString))
            {
                conn.Open();
                using (MySqlCommand cmd = new MySqlCommand(
                           "INSERT INTO products (name_en, name_hi) "
                         + "VALUES(@en, @hi)", conn))
                {
                    cmd.Parameters.AddWithValue("@en", en);
                    cmd.Parameters.AddWithValue("@hi", hi);
                    cmd.ExecuteNonQuery();
                }
            }

            // refresh cache & combos
            LoadAllProductsWithRetry();

            foreach (TabPage tp in tabControl.TabPages)
            {
                // skip the '+' tab or any empty tab
                if (tp.Name == "plusTab" || tp.Controls.Count == 0)
                    continue;

                Panel pnl = tp.Controls[0] as Panel;
                if (pnl == null)
                    continue;

                DataGridView dgv = pnl.Controls
                                      .OfType<DataGridView>()
                                      .FirstOrDefault();
                if (dgv == null)
                    continue;

                if (dgv.Columns[Columns.ProductEn]
                    is DataGridViewComboBoxColumn comboCol)
                {
                    comboCol.DataSource = null;
                    comboCol.DataSource = allProducts;
                }
            }
        }

        private void BackupProductsToCSV()
        {
            try
            {
                using (SaveFileDialog save = new SaveFileDialog())
                {
                    save.Filter = "CSV Files (*.csv)|*.csv";
                    save.FileName = "ProductBackup_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv";
                    save.Title = "Save Product Backup";

                    if (save.ShowDialog() == DialogResult.OK)
                    {
                        using (MySqlConnection conn = new MySqlConnection(ConnectionString))
                        using (MySqlCommand cmd = new MySqlCommand(
                                   "SELECT name_en, name_hi FROM products", conn))
                        using (StreamWriter writer = new StreamWriter(
                                   save.FileName, false, Encoding.UTF8))
                        {
                            conn.Open();
                            writer.WriteLine("English Name,Hindi Name");
                            using (MySqlDataReader reader = cmd.ExecuteReader())
                            {
                                while (reader.Read())
                                {
                                    string en = reader.GetString("name_en")
                                                      .Replace("\"", "\"\"");
                                    string hi = reader.GetString("name_hi")
                                                      .Replace("\"", "\"\"");
                                    writer.WriteLine($"\"{en}\",\"{hi}\"");
                                }
                            }
                        }

                        MessageBox.Show("Backup saved successfully!",
                            "Backup Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Backup failed: " + ex.Message,
                    "Backup Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        #endregion

        #region TabControl Events

        private void TabControl_DrawItem(object sender, DrawItemEventArgs e)
        {
            TabControl ctl = (TabControl)sender;
            TabPage tab = ctl.TabPages[e.Index];
            Rectangle rect = ctl.GetTabRect(e.Index);

            Color bgColor = (tab == ctl.SelectedTab)
                ? UIColors.Surface
                : UIColors.Background;

            using (SolidBrush brush = new SolidBrush(bgColor))
            {
                e.Graphics.FillRectangle(brush, rect);
            }

            if (tab == ctl.SelectedTab)
            {
                using (Pen pen = new Pen(UIColors.Primary, 3))
                {
                    e.Graphics.DrawLine(pen, rect.Left, rect.Bottom - 2,
                        rect.Right, rect.Bottom - 2);
                }
            }

            if (tab.Name == "plusTab")
            {
                e.Graphics.DrawImage(plusImage, rect.Left + 8, rect.Top + 6);
            }
            else
            {
                StringFormat sf = new StringFormat
                {
                    Alignment = StringAlignment.Near,
                    LineAlignment = StringAlignment.Center
                };

                using (Font tabFont = new Font("Segoe UI", 9,
                    tab == ctl.SelectedTab ? FontStyle.Bold : FontStyle.Regular))
                {
                    Rectangle textRect = new Rectangle(
                        rect.Left + 12, rect.Top, rect.Width - 35, rect.Height);

                    e.Graphics.DrawString(tab.Text, tabFont,
                        new SolidBrush(UIColors.TextPrimary), textRect, sf);
                }

                e.Graphics.DrawImage(closeImage, rect.Right - 22, rect.Top + 6);
            }
        }

        private void TabControl_MouseDown(object sender, MouseEventArgs e)
        {
            for (int i = 0; i < tabControl.TabPages.Count; i++)
            {
                Rectangle rect = tabControl.GetTabRect(i);
                TabPage page = tabControl.TabPages[i];

                // plus-tab
                if (page.Name == "plusTab" && rect.Contains(e.Location))
                {
                    AddNewInvoiceTab();
                    return;
                }

                // close-icon
                Rectangle closeRect
                    = new Rectangle(rect.Right - 22, rect.Top + 6, 16, 16);
                if (page.Name != "plusTab" && closeRect.Contains(e.Location))
                {
                    if (MessageBox.Show(
                        "Are you sure you want to close this invoice?",
                        "Confirm Close",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question) == DialogResult.Yes)
                    {
                        tabControl.TabPages.RemoveAt(i);
                        if (tabControl.TabPages.Count == 1)
                            this.Close();
                    }
                    return;
                }
            }
        }

        #endregion

        // empty handlers
        private void TabControl_SelectedIndexChanged(object sender, EventArgs e) { }
        private void Form1_FormClosing(object sender, FormClosingEventArgs e) { }
    }
}