using System;
using System.Drawing;
using System.Windows.Forms;
using WorkSphereIS.Database;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmCustomers : Form
    {
        private DataGridView dgv;
        private TextBox txtSearch;
        private Label lblCount;

        public FrmCustomers()
        {
            Text = "WorkSphere IS — Customers";
            Size = new Size(800, 560);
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
            btnAdd.Click += (s, e) => { if (new FrmCustomerEditor(0).ShowDialog() == DialogResult.OK) LoadData(); };
            pnlBar.Controls.Add(btnAdd);

            var btnEdit = Btn("✎ Edit", Color.FromArgb(234, 179, 8), Color.White, new Rectangle(438, 10, 80, 30));
            btnEdit.Click += (s, e) =>
            {
                if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select a customer."); return; }
                int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
                if (new FrmCustomerEditor(id).ShowDialog() == DialogResult.OK) LoadData();
            };
            pnlBar.Controls.Add(btnEdit);

            var btnDelete = Btn("✕ Delete", Color.FromArgb(239, 68, 68), Color.White, new Rectangle(528, 10, 90, 30));
            btnDelete.Click += (s, e) =>
            {
                if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select a customer."); return; }
                int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
                if (MessageBox.Show("Delete this customer?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
                try
                {
                    using (var conn = DBConnection.GetConnection())
                    {
                        var cmd = new MySqlCommand("DELETE FROM customer WHERE customer_id=@id", conn);
                        cmd.Parameters.AddWithValue("@id", id);
                        cmd.ExecuteNonQuery(); LoadData();
                    }
                }
                catch (Exception ex) { MessageBox.Show("Cannot delete: " + ex.Message); }
            };
            pnlBar.Controls.Add(btnDelete);

            // ── Title bar (added LAST so it appears at the very top) ──
            var pnlTop = new Panel { Dock = DockStyle.Top, Height = 60, BackColor = Color.White };
            pnlTop.Paint += (s, e) => { using (var pen = new Pen(Color.FromArgb(226, 232, 240))) e.Graphics.DrawLine(pen, 0, 59, pnlTop.Width, 59); };
            Controls.Add(pnlTop);
            pnlTop.Controls.Add(new Label { Text = "Customers", Font = new Font("Segoe UI", 14, FontStyle.Bold), ForeColor = Color.FromArgb(15, 23, 42), Bounds = new Rectangle(16, 12, 300, 32), BackColor = Color.Transparent });
            lblCount = new Label { Bounds = new Rectangle(16, 40, 300, 16), Font = new Font("Segoe UI", 8.5f), ForeColor = Color.Gray, BackColor = Color.Transparent };
            pnlTop.Controls.Add(lblCount);
        }

        private void LoadData(string filter = "")
        {
            dgv.Rows.Clear(); dgv.Columns.Clear();
            dgv.Columns.Add("id", "ID"); dgv.Columns.Add("fname", "First Name"); dgv.Columns.Add("lname", "Last Name");
            dgv.Columns["id"].FillWeight = 40;
            try
            {
                using (var conn = DBConnection.GetConnection())
                using (var cmd = new MySqlCommand("SELECT customer_id,first_name,last_name FROM customer WHERE first_name LIKE @f OR last_name LIKE @f ORDER BY customer_id", conn))
                {
                    cmd.Parameters.AddWithValue("@f", "%" + filter + "%");
                    using (var rdr = cmd.ExecuteReader())
                    {
                        int count = 0;
                        while (rdr.Read()) { dgv.Rows.Add(rdr[0], rdr[1], rdr[2]); count++; }
                        lblCount.Text = count + " customer(s) found";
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

    public class FrmCustomerEditor : Form
    {
        private int _id;
        private TextBox txtFirst, txtLast;

        public FrmCustomerEditor(int id)
        {
            _id = id; Text = id == 0 ? "Add Customer" : "Edit Customer";
            Size = new Size(360, 200); StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; BackColor = Color.White;
            int x = 30, y = 20, w = 280;

            Controls.Add(new Label { Text = "First Name", Bounds = new Rectangle(x, y, w, 18), Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), BackColor = Color.Transparent });
            txtFirst = new TextBox { Bounds = new Rectangle(x, y + 20, w, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(txtFirst);

            Controls.Add(new Label { Text = "Last Name", Bounds = new Rectangle(x, y + 55, w, 18), Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), BackColor = Color.Transparent });
            txtLast = new TextBox { Bounds = new Rectangle(x, y + 75, w, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(txtLast);

            var btnOK = new Button { Text = "Save", Bounds = new Rectangle(x, y + 115, 130, 34), Font = new Font("Segoe UI", 10, FontStyle.Bold), BackColor = Color.FromArgb(59, 130, 246), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            btnOK.FlatAppearance.BorderSize = 0; btnOK.Click += Save_Click; Controls.Add(btnOK);
            var btnCancel = new Button { Text = "Cancel", Bounds = new Rectangle(x + 140, y + 115, 130, 34), Font = new Font("Segoe UI", 10), FlatStyle = FlatStyle.Flat, DialogResult = DialogResult.Cancel };
            Controls.Add(btnCancel);

            if (id > 0) LoadCustomer(id);
        }

        private void LoadCustomer(int id)
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                using (var cmd = new MySqlCommand("SELECT first_name,last_name FROM customer WHERE customer_id=@id", conn))
                {
                    cmd.Parameters.AddWithValue("@id", id);
                    using (var rdr = cmd.ExecuteReader())
                        if (rdr.Read()) { txtFirst.Text = rdr[0].ToString(); txtLast.Text = rdr[1].ToString(); }
                }
            }
            catch { }
        }

        private void Save_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtFirst.Text) || string.IsNullOrWhiteSpace(txtLast.Text)) { MessageBox.Show("Enter first and last name."); return; }
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    MySqlCommand cmd;
                    if (_id == 0) cmd = new MySqlCommand("INSERT INTO customer (customer_id,first_name,last_name) VALUES ((SELECT IFNULL(MAX(customer_id),0)+1 FROM customer c2),@f,@l)", conn);
                    else { cmd = new MySqlCommand("UPDATE customer SET first_name=@f,last_name=@l WHERE customer_id=@id", conn); cmd.Parameters.AddWithValue("@id", _id); }
                    cmd.Parameters.AddWithValue("@f", txtFirst.Text.Trim()); cmd.Parameters.AddWithValue("@l", txtLast.Text.Trim());
                    cmd.ExecuteNonQuery();
                }
                DialogResult = DialogResult.OK; Close();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }
    }
}