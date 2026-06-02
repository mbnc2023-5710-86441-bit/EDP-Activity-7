using System;
using System.Drawing;
using System.Windows.Forms;
using WorkSphereIS.Database;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmDepartments : Form
    {
        private DataGridView dgv;
        private TextBox txtSearch;
        private Button btnAdd, btnEdit, btnDelete, btnRefresh;
        private Label lblCount;

        public FrmDepartments()
        {
            Text = "WorkSphere IS — Departments";
            Size = new Size(800, 560);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.FromArgb(248, 250, 252);

            BuildUI();
            LoadData();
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
            dgv.EnableHeadersVisualStyles = false;
            dgv.RowTemplate.Height = 36;
            Controls.Add(dgv);  // Fill — must be added before Top-docked panels

            // ── Toolbar (added SECOND) ──
            var pnlBar = new Panel { Dock = DockStyle.Top, Height = 50, BackColor = Color.White };
            Controls.Add(pnlBar);

            txtSearch = new TextBox { Bounds = new Rectangle(16, 12, 220, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            txtSearch.TextChanged += (s, e) => LoadData(txtSearch.Text);
            pnlBar.Controls.Add(txtSearch);

            btnRefresh = Btn("↻ Refresh", Color.FromArgb(241, 245, 249), Color.FromArgb(30, 41, 59), new Rectangle(248, 10, 90, 30));
            btnRefresh.Click += (s, e) => LoadData();
            pnlBar.Controls.Add(btnRefresh);

            btnAdd = Btn("+ Add", Color.FromArgb(59, 130, 246), Color.White, new Rectangle(348, 10, 80, 30));
            btnAdd.Click += (s, e) => { if (new FrmDeptEditor(0).ShowDialog() == DialogResult.OK) LoadData(); };
            pnlBar.Controls.Add(btnAdd);

            btnEdit = Btn("✎ Edit", Color.FromArgb(234, 179, 8), Color.White, new Rectangle(438, 10, 80, 30));
            btnEdit.Click += (s, e) =>
            {
                if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select a department."); return; }
                int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
                if (new FrmDeptEditor(id).ShowDialog() == DialogResult.OK) LoadData();
            };
            pnlBar.Controls.Add(btnEdit);

            btnDelete = Btn("✕ Delete", Color.FromArgb(239, 68, 68), Color.White, new Rectangle(528, 10, 90, 30));
            btnDelete.Click += (s, e) =>
            {
                if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select a department."); return; }
                int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
                if (MessageBox.Show("Delete this department?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
                try
                {
                    using (var conn = DBConnection.GetConnection())
                    {
                        var cmd = new MySqlCommand("DELETE FROM department WHERE department_id=@id", conn);
                        cmd.Parameters.AddWithValue("@id", id);
                        cmd.ExecuteNonQuery();
                        LoadData();
                    }
                }
                catch (Exception ex) { MessageBox.Show("Cannot delete: " + ex.Message); }
            };
            pnlBar.Controls.Add(btnDelete);

            // ── Title bar (added LAST so it appears at the very top) ──
            var pnlTop = new Panel { Dock = DockStyle.Top, Height = 60, BackColor = Color.White };
            pnlTop.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 59, pnlTop.Width, 59);
            };
            Controls.Add(pnlTop);

            pnlTop.Controls.Add(new Label
            {
                Text = "Departments",
                Font = new Font("Segoe UI", 14, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Bounds = new Rectangle(16, 12, 300, 32),
                BackColor = Color.Transparent
            });

            lblCount = new Label
            {
                Bounds = new Rectangle(16, 40, 300, 16),
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblCount);
        }

        private void LoadData(string filter = "")
        {
            dgv.Rows.Clear(); dgv.Columns.Clear();
            dgv.Columns.Add("id", "ID");
            dgv.Columns.Add("name", "Department Name");
            dgv.Columns.Add("manager", "Manager");
            dgv.Columns["id"].FillWeight = 40;

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    string sql = @"SELECT d.department_id, d.dept_name,
                                          IFNULL(CONCAT(e.first_name,' ',e.last_name),'—') AS manager
                                   FROM department d
                                   LEFT JOIN employee e ON d.manager_id = e.employee_id
                                   WHERE d.dept_name LIKE @f ORDER BY d.department_id";
                    using (var cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@f", "%" + filter + "%");
                        using (var rdr = cmd.ExecuteReader())
                        {
                            int count = 0;
                            while (rdr.Read()) { dgv.Rows.Add(rdr[0], rdr[1], rdr[2]); count++; }
                            lblCount.Text = count + " department(s) found";
                        }
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }

        private static Button Btn(string t, Color b, Color f, Rectangle r)
        {
            var btn = new Button { Text = t, Bounds = r, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), BackColor = b, ForeColor = f, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }
    }

    public class FrmDeptEditor : Form
    {
        private int _id;
        private TextBox txtName;
        private ComboBox cboManager;

        public FrmDeptEditor(int id)
        {
            _id = id;
            Text = id == 0 ? "Add Department" : "Edit Department";
            Size = new Size(380, 240);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BackColor = Color.White;

            int x = 30, y = 20, w = 300;

            Controls.Add(new Label { Text = "Department Name", Bounds = new Rectangle(x, y, w, 18), Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), BackColor = Color.Transparent });
            txtName = new TextBox { Bounds = new Rectangle(x, y + 20, w, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(txtName);

            Controls.Add(new Label { Text = "Manager (optional)", Bounds = new Rectangle(x, y + 60, w, 18), Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), BackColor = Color.Transparent });
            cboManager = new ComboBox { Bounds = new Rectangle(x, y + 80, w, 28), Font = new Font("Segoe UI", 9.5f), DropDownStyle = ComboBoxStyle.DropDownList };
            Controls.Add(cboManager);

            LoadManagers();

            var btnOK = new Button { Text = "Save", Bounds = new Rectangle(x, y + 120, 140, 36), Font = new Font("Segoe UI", 10, FontStyle.Bold), BackColor = Color.FromArgb(59, 130, 246), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            btnOK.FlatAppearance.BorderSize = 0;
            btnOK.Click += Save_Click;
            Controls.Add(btnOK);

            var btnCancel = new Button { Text = "Cancel", Bounds = new Rectangle(x + 150, y + 120, 140, 36), Font = new Font("Segoe UI", 10), FlatStyle = FlatStyle.Flat, DialogResult = DialogResult.Cancel };
            Controls.Add(btnCancel);

            if (id > 0) LoadDept(id);
        }

        private void LoadManagers()
        {
            cboManager.Items.Add(new ComboItem(0, "— None —"));
            try
            {
                using (var conn = DBConnection.GetConnection())
                using (var cmd = new MySqlCommand("SELECT employee_id, CONCAT(first_name,' ',last_name) FROM employee ORDER BY first_name", conn))
                using (var rdr = cmd.ExecuteReader())
                    while (rdr.Read()) cboManager.Items.Add(new ComboItem(rdr.GetInt32(0), rdr.GetString(1)));
            }
            catch { }
            cboManager.SelectedIndex = 0;
        }

        private void LoadDept(int id)
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                using (var cmd = new MySqlCommand("SELECT dept_name, manager_id FROM department WHERE department_id=@id", conn))
                {
                    cmd.Parameters.AddWithValue("@id", id);
                    using (var rdr = cmd.ExecuteReader())
                    {
                        if (rdr.Read())
                        {
                            txtName.Text = rdr["dept_name"].ToString();
                            int mgr = rdr["manager_id"] == DBNull.Value ? 0 : Convert.ToInt32(rdr["manager_id"]);
                            foreach (ComboItem item in cboManager.Items)
                                if (item.Id == mgr) { cboManager.SelectedItem = item; break; }
                        }
                    }
                }
            }
            catch { }
        }

        private void Save_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtName.Text)) { MessageBox.Show("Enter department name."); return; }
            int mgr = cboManager.SelectedItem != null ? ((ComboItem)cboManager.SelectedItem).Id : 0;
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    MySqlCommand cmd;
                    if (_id == 0)
                        cmd = new MySqlCommand("INSERT INTO department (department_id, dept_name, manager_id) VALUES ((SELECT IFNULL(MAX(department_id),0)+1 FROM department d2),@n,@m)", conn);
                    else
                    {
                        cmd = new MySqlCommand("UPDATE department SET dept_name=@n, manager_id=@m WHERE department_id=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _id);
                    }
                    cmd.Parameters.AddWithValue("@n", txtName.Text.Trim());
                    cmd.Parameters.AddWithValue("@m", mgr == 0 ? (object)DBNull.Value : mgr);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = DialogResult.OK; Close();
            }
            catch (Exception ex) { MessageBox.Show("Error: " + ex.Message); }
        }
    }
}