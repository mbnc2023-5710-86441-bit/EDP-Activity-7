using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using WorkSphereIS.Database;
using WorkSphereIS.Helpers;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmUserManagement : System.Windows.Forms.Form
    {
        private DataGridView dgv;
        private TextBox txtSearch;
        private Button btnAdd, btnEdit, btnToggle;
        private Label lblTitle, lblCount;
        private ComboBox cmbFilter;

        // FIX: flag to prevent LoadData() firing during placeholder text reset
        private bool _suppressSearch = false;

        public FrmUserManagement()
        {
            Text = "WorkSphere IS — User Management";
            Size = new Size(1000, 620);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            BackColor = Color.FromArgb(248, 250, 252);
            BuildUI();
            LoadData();
        }

        private void BuildUI()
        {
            var pnlTop = new Panel { Bounds = new Rectangle(0, 0, 1000, 64), BackColor = Color.White };
            pnlTop.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 63, pnlTop.Width, 63);
                using (var pen = new Pen(Color.FromArgb(59, 130, 246), 3))
                    e.Graphics.DrawLine(pen, 0, 0, 3, 64);
            };
            Controls.Add(pnlTop);

            lblTitle = new Label
            {
                Text = "User Management",
                Font = new Font("Segoe UI", 14, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Bounds = new Rectangle(18, 12, 360, 28),
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblTitle);

            lblCount = new Label
            {
                Text = "",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                Bounds = new Rectangle(18, 42, 300, 16),
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblCount);

            var pnlBar = new Panel { Bounds = new Rectangle(0, 64, 1000, 52), BackColor = Color.FromArgb(248, 250, 252) };
            pnlBar.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 51, pnlBar.Width, 51);
            };
            Controls.Add(pnlBar);

            txtSearch = new TextBox
            {
                Bounds = new Rectangle(16, 12, 240, 28),
                Font = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle,
                Text = "Search users...",
                ForeColor = Color.Silver
            };
            txtSearch.GotFocus += (s, e) =>
            {
                if (txtSearch.ForeColor == Color.Silver)
                {
                    _suppressSearch = true;
                    txtSearch.Text = "";
                    txtSearch.ForeColor = Color.Black;
                    _suppressSearch = false;
                }
            };
            txtSearch.LostFocus += (s, e) =>
            {
                if (txtSearch.Text == "")
                {
                    // FIX: suppress LoadData() while restoring the placeholder
                    _suppressSearch = true;
                    txtSearch.Text = "Search users...";
                    txtSearch.ForeColor = Color.Silver;
                    _suppressSearch = false;
                }
            };
            txtSearch.TextChanged += (s, e) =>
            {
                if (!_suppressSearch) LoadData();
            };
            pnlBar.Controls.Add(txtSearch);

            cmbFilter = new ComboBox
            {
                Bounds = new Rectangle(268, 12, 110, 28),
                Font = new Font("Segoe UI", 9),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cmbFilter.Items.AddRange(new object[] { "All", "Admin", "Staff", "Active", "Inactive" });
            cmbFilter.SelectedIndex = 0;
            cmbFilter.SelectedIndexChanged += (s, e) => LoadData();
            pnlBar.Controls.Add(cmbFilter);

            btnAdd = MakeBtn("+ Add User", Color.FromArgb(59, 130, 246), Color.White, new Rectangle(700, 11, 110, 30));
            btnAdd.Click += BtnAdd_Click;
            pnlBar.Controls.Add(btnAdd);

            btnEdit = MakeBtn("Edit", Color.FromArgb(234, 179, 8), Color.White, new Rectangle(820, 11, 80, 30));
            btnEdit.Click += BtnEdit_Click;
            pnlBar.Controls.Add(btnEdit);

            btnToggle = MakeBtn("Toggle", Color.FromArgb(100, 116, 139), Color.White, new Rectangle(908, 11, 80, 30));
            btnToggle.Click += BtnToggle_Click;
            pnlBar.Controls.Add(btnToggle);

            dgv = new DataGridView
            {
                Bounds = new Rectangle(0, 116, 1000, 470),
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
                RowTemplate = { Height = 36 },
                StandardTab = true
            };
            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(71, 85, 105);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(219, 234, 254);
            dgv.DefaultCellStyle.SelectionForeColor = Color.FromArgb(15, 23, 42);
            dgv.EnableHeadersVisualStyles = false;

            dgv.Columns.Add("user_id", "ID");
            dgv.Columns.Add("username", "Username");
            dgv.Columns.Add("full_name", "Full Name");
            dgv.Columns.Add("email", "Email");
            dgv.Columns.Add("role", "Role");
            dgv.Columns.Add("status", "Status");
            dgv.Columns.Add("created", "Created");

            dgv.Columns["user_id"].FillWeight = 5;
            dgv.Columns["username"].FillWeight = 13;
            dgv.Columns["full_name"].FillWeight = 18;
            dgv.Columns["email"].FillWeight = 22;
            dgv.Columns["role"].FillWeight = 10;
            dgv.Columns["status"].FillWeight = 10;
            dgv.Columns["created"].FillWeight = 14;

            dgv.CellFormatting += Dgv_CellFormatting;
            dgv.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex >= 0)
                    BtnEdit_Click(s, EventArgs.Empty);
            };

            Controls.Add(dgv);
        }

        private void LoadData()
        {
            string keyword = txtSearch.ForeColor == Color.Silver ? "" : txtSearch.Text.Trim();
            string filter = cmbFilter.SelectedItem?.ToString() ?? "All";
            dgv.Rows.Clear();
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    string where = "WHERE 1=1";
                    if (!string.IsNullOrEmpty(keyword))
                        where += " AND (username LIKE @kw OR full_name LIKE @kw OR email LIKE @kw)";
                    if (filter == "Admin") where += " AND role='admin'";
                    if (filter == "Staff") where += " AND role='staff'";
                    if (filter == "Active") where += " AND is_active=1";
                    if (filter == "Inactive") where += " AND is_active=0";

                    string sql = string.Format(
                        "SELECT user_id, username, full_name, email, role, is_active, created_at FROM users {0} ORDER BY user_id DESC",
                        where);

                    using (var cmd = new MySqlCommand(sql, conn))
                    {
                        if (!string.IsNullOrEmpty(keyword))
                            cmd.Parameters.AddWithValue("@kw", "%" + keyword + "%");
                        using (var rdr = cmd.ExecuteReader())
                        {
                            int count = 0;
                            while (rdr.Read())
                            {
                                dgv.Rows.Add(
                                    rdr["user_id"],
                                    rdr["username"],
                                    rdr["full_name"],
                                    rdr["email"],
                                    rdr["role"],
                                    Convert.ToBoolean(rdr["is_active"]) ? "Active" : "Inactive",
                                    Convert.ToDateTime(rdr["created_at"]).ToString("yyyy-MM-dd"));
                                count++;
                            }
                            lblCount.Text = count + " user(s) found";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Load error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Dgv_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.ColumnIndex == dgv.Columns["status"].Index && e.Value != null)
            {
                e.CellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
                e.CellStyle.ForeColor = e.Value.ToString() == "Active"
                    ? Color.FromArgb(16, 185, 129) : Color.FromArgb(239, 68, 68);
            }
            if (e.ColumnIndex == dgv.Columns["role"].Index && e.Value != null)
            {
                e.CellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
                e.CellStyle.ForeColor = e.Value.ToString() == "admin"
                    ? Color.FromArgb(59, 130, 246) : Color.FromArgb(71, 85, 105);
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            using (var dlg = new FrmUserForm(0))
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    LoadData();
        }

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            if (dgv.SelectedRows.Count == 0)
            { MessageBox.Show("Select a user to edit.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
            int uid = Convert.ToInt32(dgv.SelectedRows[0].Cells["user_id"].Value);
            using (var dlg = new FrmUserForm(uid))
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    LoadData();
        }

        private void BtnToggle_Click(object sender, EventArgs e)
        {
            if (dgv.SelectedRows.Count == 0)
            { MessageBox.Show("Select a user first.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

            var row = dgv.SelectedRows[0];
            int uid = Convert.ToInt32(row.Cells["user_id"].Value);
            string cur = row.Cells["status"].Value.ToString();

            if (uid == Session.UserId)
            { MessageBox.Show("You cannot deactivate your own account.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

            string action = cur == "Active" ? "deactivate" : "activate";
            if (MessageBox.Show("Are you sure you want to " + action + " this user?",
                "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    var cmd = new MySqlCommand("UPDATE users SET is_active=@s WHERE user_id=@id", conn);
                    cmd.Parameters.AddWithValue("@s", cur == "Active" ? 0 : 1);
                    cmd.Parameters.AddWithValue("@id", uid);
                    cmd.ExecuteNonQuery();
                }
                LoadData();
            }
            catch (Exception ex)
            { MessageBox.Show("Error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); }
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

    public class FrmUserForm : System.Windows.Forms.Form
    {
        private readonly int _userId;
        private bool _isAdd { get { return _userId == 0; } }

        private TextBox txtUsername, txtFullName, txtEmail;
        private TextBox txtPassword, txtConfirmPass;
        private ComboBox cmbRole;
        private CheckBox chkActive;
        private Button btnSave;

        public FrmUserForm(int userId)
        {
            _userId = userId;
            Text = userId == 0 ? "Add New User" : "Edit User Profile";
            Size = new Size(480, 520);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            BackColor = Color.White;
            BuildUI();
            if (!_isAdd) LoadUser();
        }

        private void BuildUI()
        {
            var pnlHeader = new Panel { Bounds = new Rectangle(0, 0, 480, 56), BackColor = Color.White };
            pnlHeader.Paint += (s, e) =>
            {
                using (var pen = new Pen(_isAdd ? Color.FromArgb(59, 130, 246) : Color.FromArgb(234, 179, 8), 3))
                    e.Graphics.DrawLine(pen, 0, 0, 480, 0);
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 55, 480, 55);
            };
            Controls.Add(pnlHeader);

            pnlHeader.Controls.Add(new Label
            {
                Text = _isAdd ? "Add New User" : "Edit User Profile",
                Font = new Font("Segoe UI", 13, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Bounds = new Rectangle(16, 14, 440, 28),
                BackColor = Color.Transparent
            });

            int lx = 28, rx = 248, y = 74, fh = 28, gap = 50;

            AddLbl("Username", lx, y); txtUsername = AddBox(lx, y + 20, 180, fh);
            AddLbl("Full Name", rx, y); txtFullName = AddBox(rx, y + 20, 200, fh);

            y += gap + 10;
            AddLbl("Email Address", lx, y); txtEmail = AddBox(lx, y + 20, 410, fh);

            y += gap + 5;
            AddLbl("Role", lx, y);
            cmbRole = new ComboBox
            {
                Bounds = new Rectangle(lx, y + 20, 180, fh),
                Font = new Font("Segoe UI", 10),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cmbRole.Items.AddRange(new object[] { "admin", "staff" });
            cmbRole.SelectedIndex = 1;
            Controls.Add(cmbRole);

            chkActive = new CheckBox
            {
                Text = "Account Active",
                Bounds = new Rectangle(rx, y + 22, 160, 24),
                Font = new Font("Segoe UI", 9),
                ForeColor = Color.FromArgb(30, 41, 59),
                Checked = true
            };
            Controls.Add(chkActive);

            y += gap + 10;
            Controls.Add(new Label
            {
                Text = _isAdd ? "Password (min. 6 characters)" : "New Password (leave blank to keep current)",
                Bounds = new Rectangle(lx, y, 410, 16),
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                BackColor = Color.Transparent
            });

            txtPassword = new TextBox
            {
                Bounds = new Rectangle(lx, y + 18, 190, fh),
                Font = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle,
                PasswordChar = '*'
            };
            Controls.Add(txtPassword);

            AddLbl("Confirm Password", rx, y);
            txtConfirmPass = new TextBox
            {
                Bounds = new Rectangle(rx, y + 18, 200, fh),
                Font = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle,
                PasswordChar = '*'
            };
            Controls.Add(txtConfirmPass);

            y += gap + 30;
            btnSave = new Button
            {
                Text = _isAdd ? "Create Account" : "Save Changes",
                Bounds = new Rectangle(lx, y, 180, 38),
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                BackColor = _isAdd ? Color.FromArgb(59, 130, 246) : Color.FromArgb(234, 179, 8),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Click += BtnSave_Click;
            Controls.Add(btnSave);

            var btnCancel = new Button
            {
                Text = "Cancel",
                Bounds = new Rectangle(rx, y, 120, 38),
                Font = new Font("Segoe UI", 10),
                BackColor = Color.FromArgb(241, 245, 249),
                ForeColor = Color.FromArgb(71, 85, 105),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                DialogResult = DialogResult.Cancel
            };
            btnCancel.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            Controls.Add(btnCancel);
        }

        private void AddLbl(string text, int x, int y)
        {
            Controls.Add(new Label
            {
                Text = text,
                Bounds = new Rectangle(x, y, 200, 16),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                BackColor = Color.Transparent
            });
        }

        private TextBox AddBox(int x, int y, int w, int h)
        {
            var tb = new TextBox { Bounds = new Rectangle(x, y, w, h), Font = new Font("Segoe UI", 10), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(tb);
            return tb;
        }

        private void LoadUser()
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    var cmd = new MySqlCommand(
                        "SELECT username, full_name, email, role, is_active FROM users WHERE user_id=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _userId);
                    using (var rdr = cmd.ExecuteReader())
                    {
                        if (rdr.Read())
                        {
                            txtUsername.Text = rdr.GetString("username");
                            txtFullName.Text = rdr.GetString("full_name");
                            txtEmail.Text = rdr.GetString("email");
                            cmbRole.SelectedItem = rdr.GetString("role");
                            chkActive.Checked = rdr.GetBoolean("is_active");
                        }
                    }
                }
            }
            catch (Exception ex)
            { MessageBox.Show("Load error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            string username = txtUsername.Text.Trim();
            string fullname = txtFullName.Text.Trim();
            string email = txtEmail.Text.Trim();
            string role = cmbRole.SelectedItem != null ? cmbRole.SelectedItem.ToString() : "staff";
            string pass = txtPassword.Text;
            string confirm = txtConfirmPass.Text;
            bool active = chkActive.Checked;

            if (string.IsNullOrEmpty(username)) { Warn("Username is required."); return; }
            if (string.IsNullOrEmpty(fullname)) { Warn("Full name is required."); return; }
            if (!Utils.IsValidEmail(email)) { Warn("Enter a valid email address."); return; }

            if (_isAdd)
            {
                if (pass.Length < 6) { Warn("Password must be at least 6 characters."); return; }
                if (pass != confirm) { Warn("Passwords do not match."); return; }
            }
            else if (pass.Length > 0)
            {
                if (pass.Length < 6) { Warn("New password must be at least 6 characters."); return; }
                if (pass != confirm) { Warn("Passwords do not match."); return; }
            }

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    if (_isAdd)
                    {
                        var chk = new MySqlCommand("SELECT COUNT(*) FROM users WHERE username=@u OR email=@e", conn);
                        chk.Parameters.AddWithValue("@u", username);
                        chk.Parameters.AddWithValue("@e", email);
                        if (Convert.ToInt32(chk.ExecuteScalar()) > 0) { Warn("Username or email already exists."); return; }

                        var ins = new MySqlCommand(
                            "INSERT INTO users (username, full_name, email, password, role, is_active, created_at) VALUES (@u,@f,@e,@p,@r,@a,NOW())", conn);
                        ins.Parameters.AddWithValue("@u", username);
                        ins.Parameters.AddWithValue("@f", fullname);
                        ins.Parameters.AddWithValue("@e", email);
                        ins.Parameters.AddWithValue("@p", Utils.HashPassword(pass));
                        ins.Parameters.AddWithValue("@r", role);
                        ins.Parameters.AddWithValue("@a", active ? 1 : 0);
                        ins.ExecuteNonQuery();
                        MessageBox.Show("User account created successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        var chk = new MySqlCommand("SELECT COUNT(*) FROM users WHERE (username=@u OR email=@e) AND user_id<>@id", conn);
                        chk.Parameters.AddWithValue("@u", username);
                        chk.Parameters.AddWithValue("@e", email);
                        chk.Parameters.AddWithValue("@id", _userId);
                        if (Convert.ToInt32(chk.ExecuteScalar()) > 0) { Warn("Username or email already used."); return; }

                        string sql = pass.Length > 0
                            ? "UPDATE users SET username=@u, full_name=@f, email=@e, password=@p, role=@r, is_active=@a WHERE user_id=@id"
                            : "UPDATE users SET username=@u, full_name=@f, email=@e, role=@r, is_active=@a WHERE user_id=@id";

                        var upd = new MySqlCommand(sql, conn);
                        upd.Parameters.AddWithValue("@u", username);
                        upd.Parameters.AddWithValue("@f", fullname);
                        upd.Parameters.AddWithValue("@e", email);
                        if (pass.Length > 0) upd.Parameters.AddWithValue("@p", Utils.HashPassword(pass));
                        upd.Parameters.AddWithValue("@r", role);
                        upd.Parameters.AddWithValue("@a", active ? 1 : 0);
                        upd.Parameters.AddWithValue("@id", _userId);
                        upd.ExecuteNonQuery();
                        MessageBox.Show("User profile updated successfully!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            { MessageBox.Show("Save error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        private static void Warn(string msg) =>
            MessageBox.Show(msg, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }
}