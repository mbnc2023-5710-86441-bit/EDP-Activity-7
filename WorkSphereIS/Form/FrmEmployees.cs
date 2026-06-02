using System;
using System.Drawing;
using System.Windows.Forms;
using WorkSphereIS.Database;
using WorkSphereIS.Helpers;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmEmployees : Form
    {
        private DataGridView dgv;
        private TextBox txtSearch;
        private Button btnAdd, btnEdit, btnDelete, btnRefresh;
        private Label lblTitle, lblCount;

        public FrmEmployees()
        {
            Text = "WorkSphere IS — Employees";
            Size = new Size(900, 600);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.FromArgb(248, 250, 252);
            MinimumSize = new Size(800, 500);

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
            var pnlBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 50,
                BackColor = Color.White,
                Padding = new Padding(16, 8, 16, 8)
            };
            Controls.Add(pnlBar);

            txtSearch = new TextBox
            {
                Bounds = new Rectangle(16, 12, 220, 28),
                Font = new Font("Segoe UI", 9.5f),
                BorderStyle = BorderStyle.FixedSingle
            };
            txtSearch.TextChanged += (s, e) => FilterGrid(txtSearch.Text);
            pnlBar.Controls.Add(txtSearch);

            var lblSearch = new Label
            {
                Text = "🔍",
                Bounds = new Rectangle(16, 14, 20, 20),
                BackColor = Color.Transparent,
                ForeColor = Color.Gray
            };
            pnlBar.Controls.Add(lblSearch);

            btnRefresh = MakeBtn("↻ Refresh", Color.FromArgb(241, 245, 249), Color.FromArgb(30, 41, 59), new Rectangle(248, 10, 90, 30));
            btnRefresh.Click += (s, e) => LoadData();
            pnlBar.Controls.Add(btnRefresh);

            btnAdd = MakeBtn("+ Add", Color.FromArgb(59, 130, 246), Color.White, new Rectangle(348, 10, 80, 30));
            btnAdd.Click += BtnAdd_Click;
            pnlBar.Controls.Add(btnAdd);

            btnEdit = MakeBtn("✎ Edit", Color.FromArgb(234, 179, 8), Color.White, new Rectangle(438, 10, 80, 30));
            btnEdit.Click += BtnEdit_Click;
            pnlBar.Controls.Add(btnEdit);

            btnDelete = MakeBtn("✕ Delete", Color.FromArgb(239, 68, 68), Color.White, new Rectangle(528, 10, 90, 30));
            btnDelete.Click += BtnDelete_Click;
            pnlBar.Controls.Add(btnDelete);

            // ── Title bar (added LAST so it appears at the very top) ──
            var pnlTop = new Panel
            {
                Dock = DockStyle.Top,
                Height = 60,
                BackColor = Color.White,
                Padding = new Padding(16, 0, 16, 0)
            };
            pnlTop.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 59, pnlTop.Width, 59);
            };
            Controls.Add(pnlTop);

            lblTitle = new Label
            {
                Text = "Employees",
                Font = new Font("Segoe UI", 14, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Bounds = new Rectangle(16, 12, 300, 32),
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblTitle);

            lblCount = new Label
            {
                Text = "",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                Bounds = new Rectangle(16, 40, 300, 16),
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblCount);
        }

        private void LoadData(string filter = "")
        {
            dgv.Rows.Clear();
            dgv.Columns.Clear();
            dgv.Columns.Add("id", "ID");
            dgv.Columns.Add("fname", "First Name");
            dgv.Columns.Add("lname", "Last Name");
            dgv.Columns.Add("salary", "Salary");
            dgv.Columns.Add("dept", "Department");
            dgv.Columns["id"].FillWeight = 40;

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    string sql = @"SELECT e.employee_id, e.first_name, e.last_name,
                                          e.salary, IFNULL(d.dept_name,'—') AS dept_name
                                   FROM employee e
                                   LEFT JOIN department d ON e.department_id = d.department_id
                                   WHERE e.first_name LIKE @f OR e.last_name LIKE @f OR d.dept_name LIKE @f
                                   ORDER BY e.employee_id";
                    using (var cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@f", "%" + filter + "%");
                        using (var rdr = cmd.ExecuteReader())
                        {
                            int count = 0;
                            while (rdr.Read())
                            {
                                dgv.Rows.Add(
                                    rdr["employee_id"],
                                    rdr["first_name"],
                                    rdr["last_name"],
                                    string.Format("₱{0:N2}", rdr["salary"]),
                                    rdr["dept_name"]);
                                count++;
                            }
                            lblCount.Text = count + " employee(s) found";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FilterGrid(string text) { LoadData(text); }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            using (var dlg = new FrmEmployeeEditor(0))
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                    LoadData();
            }
        }

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select an employee to edit."); return; }
            int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
            using (var dlg = new FrmEmployeeEditor(id))
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                    LoadData();
            }
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            if (dgv.SelectedRows.Count == 0) { MessageBox.Show("Select an employee to delete."); return; }
            int id = Convert.ToInt32(dgv.SelectedRows[0].Cells["id"].Value);
            if (MessageBox.Show("Delete this employee?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    var cmd = new MySqlCommand("DELETE FROM employee WHERE employee_id=@id", conn);
                    cmd.Parameters.AddWithValue("@id", id);
                    cmd.ExecuteNonQuery();
                    LoadData();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Cannot delete: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static Button MakeBtn(string text, Color back, Color fore, Rectangle bounds)
        {
            var b = new Button
            {
                Text = text,
                Bounds = bounds,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                BackColor = back,
                ForeColor = fore,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            b.FlatAppearance.BorderSize = 0;
            return b;
        }
    }

    // ── Employee Add/Edit dialog ───────────────────────────────────
    public class FrmEmployeeEditor : Form
    {
        private int _id;
        private TextBox txtFirst, txtLast, txtSalary;
        private ComboBox cboDept;

        public FrmEmployeeEditor(int id)
        {
            _id = id;
            Text = id == 0 ? "Add Employee" : "Edit Employee";
            Size = new Size(400, 320);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BackColor = Color.White;

            int x = 30, y = 20, w = 320;

            AddLabel("First Name", x, y);
            txtFirst = AddTxt(x, y + 20, w);

            AddLabel("Last Name", x, y + 60);
            txtLast = AddTxt(x, y + 80, w);

            AddLabel("Salary", x, y + 120);
            txtSalary = AddTxt(x, y + 140, w);

            AddLabel("Department", x, y + 180);
            cboDept = new ComboBox
            {
                Bounds = new Rectangle(x, y + 200, w, 28),
                Font = new Font("Segoe UI", 9.5f),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            Controls.Add(cboDept);

            LoadDepartments();

            var btnOK = new Button
            {
                Text = "Save",
                Bounds = new Rectangle(x, y + 240, 150, 36),
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                BackColor = Color.FromArgb(59, 130, 246),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                DialogResult = DialogResult.None
            };
            btnOK.FlatAppearance.BorderSize = 0;
            btnOK.Click += BtnOK_Click;
            Controls.Add(btnOK);

            var btnCancel = new Button
            {
                Text = "Cancel",
                Bounds = new Rectangle(x + 160, y + 240, 150, 36),
                Font = new Font("Segoe UI", 10),
                FlatStyle = FlatStyle.Flat,
                DialogResult = DialogResult.Cancel
            };
            Controls.Add(btnCancel);

            if (id > 0) LoadEmployee(id);
        }

        private void LoadDepartments()
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                using (var cmd = new MySqlCommand("SELECT department_id, dept_name FROM department ORDER BY dept_name", conn))
                using (var rdr = cmd.ExecuteReader())
                {
                    cboDept.Items.Clear();
                    while (rdr.Read())
                        cboDept.Items.Add(new ComboItem(rdr.GetInt32(0), rdr.GetString(1)));
                }
            }
            catch { }
        }

        private void LoadEmployee(int id)
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                using (var cmd = new MySqlCommand("SELECT * FROM employee WHERE employee_id=@id", conn))
                {
                    cmd.Parameters.AddWithValue("@id", id);
                    using (var rdr = cmd.ExecuteReader())
                    {
                        if (rdr.Read())
                        {
                            txtFirst.Text = rdr["first_name"].ToString();
                            txtLast.Text = rdr["last_name"].ToString();
                            txtSalary.Text = rdr["salary"].ToString();
                            int deptId = rdr["department_id"] == DBNull.Value ? 0 : Convert.ToInt32(rdr["department_id"]);
                            foreach (ComboItem item in cboDept.Items)
                                if (item.Id == deptId) { cboDept.SelectedItem = item; break; }
                        }
                    }
                }
            }
            catch { }
        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtFirst.Text) || string.IsNullOrWhiteSpace(txtLast.Text))
            { MessageBox.Show("Enter first and last name."); return; }

            double salary;
            if (!double.TryParse(txtSalary.Text, out salary))
            { MessageBox.Show("Enter a valid salary."); return; }

            int deptId = cboDept.SelectedItem != null ? ((ComboItem)cboDept.SelectedItem).Id : 0;

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    MySqlCommand cmd;
                    if (_id == 0)
                    {
                        cmd = new MySqlCommand(
                            "INSERT INTO employee (employee_id, first_name, last_name, salary, department_id) " +
                            "VALUES ((SELECT IFNULL(MAX(employee_id),0)+1 FROM employee e2), @f, @l, @s, @d)", conn);
                    }
                    else
                    {
                        cmd = new MySqlCommand(
                            "UPDATE employee SET first_name=@f, last_name=@l, salary=@s, department_id=@d WHERE employee_id=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _id);
                    }
                    cmd.Parameters.AddWithValue("@f", txtFirst.Text.Trim());
                    cmd.Parameters.AddWithValue("@l", txtLast.Text.Trim());
                    cmd.Parameters.AddWithValue("@s", salary);
                    cmd.Parameters.AddWithValue("@d", deptId == 0 ? (object)DBNull.Value : deptId);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void AddLabel(string text, int x, int y)
        {
            Controls.Add(new Label
            {
                Text = text,
                Bounds = new Rectangle(x, y, 320, 18),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                BackColor = Color.Transparent
            });
        }

        private TextBox AddTxt(int x, int y, int w)
        {
            var t = new TextBox { Bounds = new Rectangle(x, y, w, 28), Font = new Font("Segoe UI", 9.5f), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(t);
            return t;
        }
    }

    public class ComboItem
    {
        public int Id { get; set; }
        public string Name { get; set; }
        public ComboItem(int id, string name) { Id = id; Name = name; }
        public override string ToString() { return Name; }
    }
}