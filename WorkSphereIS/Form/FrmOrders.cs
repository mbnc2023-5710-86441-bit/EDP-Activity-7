using System;
using System.Drawing;
using System.Windows.Forms;
using WorkSphereIS.Database;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmOrders : Form
    {
        private DataGridView dgv;
        private TextBox txtSearch;
        private Label lblCount, lblTotal;

        public FrmOrders()
        {
            Text = "WorkSphere IS — Orders";
            Size = new Size(1000, 600);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.FromArgb(248, 250, 252);
            BuildUI(); LoadData();
        }

        private void BuildUI()
        {
            // ── Grid (added FIRST so DockStyle.Fill works correctly) ──
            dgv = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                Font = new Font("Segoe UI", 9f),
                GridColor = Color.FromArgb(226, 232, 240),
                MultiSelect = false
            };
            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(71, 85, 105);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(219, 234, 254);
            dgv.DefaultCellStyle.SelectionForeColor = Color.FromArgb(15, 23, 42);
            dgv.EnableHeadersVisualStyles = false; dgv.RowTemplate.Height = 36;
            Controls.Add(dgv);  // Fill — must be added before Top-docked panels

            // ── Toolbar (added SECOND) ──
            var pnlBar = new Panel { Dock = DockStyle.Top, Height = 50, BackColor = Color.White };
            Controls.Add(pnlBar);
            txtSearch = new TextBox { Bounds = new Rectangle(16, 12, 220, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            txtSearch.TextChanged += (s, e) => LoadData(txtSearch.Text);
            pnlBar.Controls.Add(txtSearch);

            var btnRefresh = Btn("↻ Refresh", Color.FromArgb(241, 245, 249), Color.FromArgb(30, 41, 59), new Rectangle(248, 10, 90, 30));
            btnRefresh.Click += (s, e) => LoadData();
            pnlBar.Controls.Add(btnRefresh);

            var btnAdd = Btn("+ Add", Color.FromArgb(59, 130, 246), Color.White, new Rectangle(348, 10, 80, 30));
            btnAdd.Click += (s, e) => { if (new FrmOrderEditor(0).ShowDialog() == DialogResult.OK) LoadData(); };
            pnlBar.Controls.Add(btnAdd);

            var btnDelete = Btn("✕ Delete", Color.FromArgb(239, 68, 68), Color.White, new Rectangle(438, 10, 90, 30));
            btnDelete.Click += (s, e) =>
            {
                if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select an order."); return; }
                int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
                if (MessageBox.Show("Delete this order?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
                try
                {
                    using (var conn = DBConnection.GetConnection())
                    {
                        var cmd = new MySqlCommand("DELETE FROM orders WHERE order_id=@id", conn);
                        cmd.Parameters.AddWithValue("@id", id); cmd.ExecuteNonQuery(); LoadData();
                    }
                }
                catch (Exception ex) { MessageBox.Show("Cannot delete: " + ex.Message); }
            };
            pnlBar.Controls.Add(btnDelete);

            // ── Title bar (added LAST so it appears at the very top) ──
            var pnlTop = new Panel { Dock = DockStyle.Top, Height = 60, BackColor = Color.White };
            pnlTop.Paint += (s, e) => { using (var pen = new Pen(Color.FromArgb(226, 232, 240))) e.Graphics.DrawLine(pen, 0, 59, pnlTop.Width, 59); };
            Controls.Add(pnlTop);
            pnlTop.Controls.Add(new Label { Text = "Orders", Font = new Font("Segoe UI", 14, FontStyle.Bold), ForeColor = Color.FromArgb(15, 23, 42), Bounds = new Rectangle(16, 12, 200, 32), BackColor = Color.Transparent });
            lblCount = new Label { Bounds = new Rectangle(16, 40, 300, 16), Font = new Font("Segoe UI", 8.5f), ForeColor = Color.Gray, BackColor = Color.Transparent };
            pnlTop.Controls.Add(lblCount);
            lblTotal = new Label { Bounds = new Rectangle(600, 20, 350, 24), Font = new Font("Segoe UI", 10, FontStyle.Bold), ForeColor = Color.FromArgb(59, 130, 246), BackColor = Color.Transparent, TextAlign = System.Drawing.ContentAlignment.MiddleRight };
            pnlTop.Controls.Add(lblTotal);
        }

        private void LoadData(string filter = "")
        {
            dgv.Rows.Clear(); dgv.Columns.Clear();
            dgv.Columns.Add("id", "Order ID"); dgv.Columns.Add("customer", "Customer");
            dgv.Columns.Add("dept", "Department"); dgv.Columns.Add("amount", "Amount");
            dgv.Columns.Add("date", "Date");
            dgv.Columns["id"].FillWeight = 50;

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    string sql = @"SELECT o.order_id, CONCAT(c.first_name,' ',c.last_name) AS cust,
                                          d.dept_name, o.order_amount, o.order_date
                                   FROM orders o
                                   JOIN customer c ON o.customer_id=c.customer_id
                                   JOIN department d ON o.department_id=d.department_id
                                   WHERE c.first_name LIKE @f OR c.last_name LIKE @f OR d.dept_name LIKE @f
                                   ORDER BY o.order_date DESC";
                    using (var cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@f", "%" + filter + "%");
                        using (var rdr = cmd.ExecuteReader())
                        {
                            int count = 0; decimal total = 0;
                            while (rdr.Read())
                            {
                                decimal amt = rdr.GetDecimal(3);
                                int rawId = rdr.GetInt32(0);
                                dgv.Rows.Add(string.Format("ORD-{0:D3}", rawId), rdr[1], rdr[2], string.Format("₱{0:N2}", amt), rdr.GetDateTime(4).ToString("yyyy-MM-dd"));
                                dgv.Rows[dgv.Rows.Count - 1].Cells["id"].Value = rawId;
                                total += amt; count++;
                            }
                            lblCount.Text = count + " order(s)";
                            lblTotal.Text = "Total: ₱" + total.ToString("N2");
                        }
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private static Button Btn(string t, Color b, Color f, Rectangle r)
        {
            var btn = new Button { Text = t, Bounds = r, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), BackColor = b, ForeColor = f, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
            btn.FlatAppearance.BorderSize = 0; return btn;
        }
    }

    public class FrmOrderEditor : Form
    {
        private int _id;
        private ComboBox cboCustomer, cboDept;
        private TextBox txtAmount;
        private DateTimePicker dtpDate;

        public FrmOrderEditor(int id)
        {
            _id = id; Text = "Add Order";
            Size = new Size(400, 320); StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; BackColor = Color.White;
            int x = 30, y = 20, w = 320;

            Controls.Add(Lbl("Customer", x, y, w));
            cboCustomer = new ComboBox { Bounds = new Rectangle(x, y + 20, w, 28), Font = new Font("Segoe UI", 9.5f), DropDownStyle = ComboBoxStyle.DropDownList };
            Controls.Add(cboCustomer);

            Controls.Add(Lbl("Department", x, y + 60, w));
            cboDept = new ComboBox { Bounds = new Rectangle(x, y + 80, w, 28), Font = new Font("Segoe UI", 9.5f), DropDownStyle = ComboBoxStyle.DropDownList };
            Controls.Add(cboDept);

            Controls.Add(Lbl("Amount", x, y + 120, w));
            txtAmount = new TextBox { Bounds = new Rectangle(x, y + 140, w, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(txtAmount);

            Controls.Add(Lbl("Order Date", x, y + 180, w));
            dtpDate = new DateTimePicker { Bounds = new Rectangle(x, y + 200, w, 28), Font = new Font("Segoe UI", 9.5f), Format = DateTimePickerFormat.Short };
            Controls.Add(dtpDate);

            var btnOK = new Button { Text = "Save", Bounds = new Rectangle(x, y + 240, 150, 36), Font = new Font("Segoe UI", 10, FontStyle.Bold), BackColor = Color.FromArgb(59, 130, 246), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            btnOK.FlatAppearance.BorderSize = 0; btnOK.Click += Save_Click; Controls.Add(btnOK);
            var btnCancel = new Button { Text = "Cancel", Bounds = new Rectangle(x + 160, y + 240, 150, 36), Font = new Font("Segoe UI", 10), FlatStyle = FlatStyle.Flat, DialogResult = DialogResult.Cancel };
            Controls.Add(btnCancel);

            LoadDropdowns();
        }

        private void LoadDropdowns()
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    using (var cmd = new MySqlCommand("SELECT customer_id,CONCAT(first_name,' ',last_name) FROM customer ORDER BY first_name", conn))
                    using (var rdr = cmd.ExecuteReader())
                        while (rdr.Read()) cboCustomer.Items.Add(new ComboItem(rdr.GetInt32(0), rdr.GetString(1)));

                    using (var cmd = new MySqlCommand("SELECT department_id,dept_name FROM department ORDER BY dept_name", conn))
                    using (var rdr = cmd.ExecuteReader())
                        while (rdr.Read()) cboDept.Items.Add(new ComboItem(rdr.GetInt32(0), rdr.GetString(1)));
                }
                if (cboCustomer.Items.Count > 0) cboCustomer.SelectedIndex = 0;
                if (cboDept.Items.Count > 0) cboDept.SelectedIndex = 0;
            }
            catch { }
        }

        private void Save_Click(object sender, EventArgs e)
        {
            if (cboCustomer.SelectedItem == null || cboDept.SelectedItem == null) { MessageBox.Show("Select customer and department."); return; }
            decimal amount;
            if (!decimal.TryParse(txtAmount.Text, out amount)) { MessageBox.Show("Enter a valid amount."); return; }
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    var cmd = new MySqlCommand("INSERT INTO orders (order_id,customer_id,department_id,order_date,order_amount) VALUES ((SELECT IFNULL(MAX(order_id),0)+1 FROM orders o2),@c,@d,@dt,@a)", conn);
                    cmd.Parameters.AddWithValue("@c", ((ComboItem)cboCustomer.SelectedItem).Id);
                    cmd.Parameters.AddWithValue("@d", ((ComboItem)cboDept.SelectedItem).Id);
                    cmd.Parameters.AddWithValue("@dt", dtpDate.Value.ToString("yyyy-MM-dd"));
                    cmd.Parameters.AddWithValue("@a", amount);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = DialogResult.OK; Close();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private static Label Lbl(string t, int x, int y, int w) =>
            new Label { Text = t, Bounds = new Rectangle(x, y, w, 18), Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), BackColor = Color.Transparent };
    }
}