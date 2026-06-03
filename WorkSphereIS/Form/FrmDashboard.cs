using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using WorkSphereIS.Database;
using WorkSphereIS.Helpers;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmDashboard : System.Windows.Forms.Form
    {
        private Panel pnlSidebar, pnlMain, pnlTopbar;
        private Label lblTitle, lblGreeting;
        private DataGridView dgvOrders, dgvAudit;
        private Panel pnlChart;

        // KPI labels
        private Label lblEmpCount, lblDeptCount, lblCustCount, lblOrderCount;

        // Chart data
        private List<(string dept, double salary)> _chartData = new List<(string, double)>();

        // Tracks the currently active sidebar label so we can un-highlight it
        private Label _activeSidebarItem = null;

        public FrmDashboard()
        {
            Text = "WorkSphere IS — Dashboard";
            Size = new Size(1280, 760);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            BackColor = Color.FromArgb(248, 250, 252);

            BuildSidebar();
            BuildTopbar();
            BuildMain();
            LoadDashboard();
        }

        // ── Sidebar ────────────────────────────────────────────────
        private void BuildSidebar()
        {
            pnlSidebar = new Panel
            {
                Bounds = new Rectangle(0, 0, 220, 760),
                BackColor = Color.FromArgb(150, 150, 150)
            };
            Controls.Add(pnlSidebar);

            var lblApp = new Label
            {
                Text = "WorkSphere IS",
                Bounds = new Rectangle(0, 20, 220, 24),
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = Color.White,
                TextAlign = ContentAlignment.MiddleCenter,
                BackColor = Color.Transparent
            };
            pnlSidebar.Controls.Add(lblApp);

            var lblSub = new Label
            {
                Text = "Information System",
                Bounds = new Rectangle(0, 44, 220, 16),
                Font = new Font("Segoe UI", 7.5f),
                ForeColor = Color.Silver,
                TextAlign = ContentAlignment.MiddleCenter,
                BackColor = Color.Transparent
            };
            pnlSidebar.Controls.Add(lblSub);

            string[][] menu =
            {
                new[] { "Dashboard",   "▣" },
                new[] { "Employees",   "👤" },
                new[] { "Departments", "🏢" },
                new[] { "Customers",   "🧑" },
                new[] { "Orders",      "📋" },
                new[] { "Reports",     "📊" },
                new[] { "Users",       "⚙" },
            };
            string[] forms = { "Dashboard", "Employees", "Departments", "Customers", "Orders", "Reports", "Users" };

            int y = 90;
            for (int i = 0; i < menu.Length; i++)
            {
                string formName = forms[i];
                bool active = formName == "Dashboard";
                var item = new Label
                {
                    Text = "  " + menu[i][1] + "  " + menu[i][0],
                    Bounds = new Rectangle(0, y, 220, 40),
                    Font = new Font("Segoe UI", 10),
                    ForeColor = active ? Color.White : Color.Silver,
                    BackColor = active ? Color.FromArgb(59, 130, 246) : Color.Transparent,
                    Cursor = Cursors.Hand,
                    Tag = formName
                };

                // Store the Dashboard label as the initial active item
                if (active)
                    _activeSidebarItem = item;

                item.Click += SidebarItem_Click;
                item.MouseEnter += (s, e) =>
                {
                    var l = (Label)s;
                    // Only highlight on hover if this item is NOT the currently active one
                    if (l != _activeSidebarItem)
                        l.BackColor = Color.FromArgb(30, 41, 59);
                };
                item.MouseLeave += (s, e) =>
                {
                    var l = (Label)s;
                    // Only reset if this item is NOT the currently active one
                    if (l != _activeSidebarItem)
                        l.BackColor = Color.Transparent;
                };
                pnlSidebar.Controls.Add(item);
                y += 42;
            }

            var pnlUser = new Panel
            {
                Bounds = new Rectangle(0, 700, 220, 55),
                BackColor = Color.FromArgb(30, 41, 59)
            };
            pnlSidebar.Controls.Add(pnlUser);

            string initials = Session.FullName.Length > 0
                ? Session.FullName[0].ToString().ToUpper() : "A";

            var avatar = new Label
            {
                Text = initials,
                Bounds = new Rectangle(14, 12, 32, 32),
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = Color.White,
                BackColor = Color.FromArgb(59, 130, 246),
                TextAlign = ContentAlignment.MiddleCenter
            };
            pnlUser.Controls.Add(avatar);

            var lblUN = new Label
            {
                Text = Session.FullName,
                Bounds = new Rectangle(54, 10, 160, 16),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.White,
                BackColor = Color.Transparent
            };
            pnlUser.Controls.Add(lblUN);

            var lblEM = new Label
            {
                Text = Session.Email,
                Bounds = new Rectangle(54, 28, 160, 14),
                Font = new Font("Segoe UI", 7f),
                ForeColor = Color.Silver,
                BackColor = Color.Transparent
            };
            pnlUser.Controls.Add(lblEM);
        }

        private void SidebarItem_Click(object sender, EventArgs e)
        {
            var clicked = (Label)sender;
            string tag = (string)clicked.Tag;

            // Un-highlight the previously active item (unless it is Dashboard and we're staying there)
            if (_activeSidebarItem != null && _activeSidebarItem != clicked)
            {
                _activeSidebarItem.BackColor = Color.Transparent;
                _activeSidebarItem.ForeColor = Color.Silver;
            }

            // Highlight the clicked item
            clicked.BackColor = Color.FromArgb(59, 130, 246);
            clicked.ForeColor = Color.White;
            _activeSidebarItem = clicked;

            switch (tag)
            {
                case "Employees":
                    new FrmEmployees().ShowDialog(this);
                    break;
                case "Departments":
                    new FrmDepartments().ShowDialog(this);
                    break;
                case "Customers":
                    new FrmCustomers().ShowDialog(this);
                    break;
                case "Orders":
                    new FrmOrders().ShowDialog(this);
                    break;
                case "Users":
                    new FrmUserManagement().ShowDialog(this);
                    break;
                case "Reports":
                    new FrmReportGenerator().ShowDialog(this);
                    break;
            }

            // After the dialog closes, restore Dashboard highlight if no non-Dashboard item stays active
            // (Since this is a dialog-based app, when the dialog closes we return to Dashboard context)
            if (tag != "Dashboard")
            {
                clicked.BackColor = Color.Transparent;
                clicked.ForeColor = Color.Silver;
                // Re-activate Dashboard
                foreach (Control c in pnlSidebar.Controls)
                {
                    if (c is Label lbl && (string)lbl.Tag == "Dashboard")
                    {
                        lbl.BackColor = Color.FromArgb(59, 130, 246);
                        lbl.ForeColor = Color.White;
                        _activeSidebarItem = lbl;
                        break;
                    }
                }
            }
        }

        // ── Topbar ─────────────────────────────────────────────────
        private void BuildTopbar()
        {
            pnlTopbar = new Panel
            {
                Bounds = new Rectangle(220, 0, 1060, 64),
                BackColor = Color.White
            };
            Controls.Add(pnlTopbar);
            pnlTopbar.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1))
                    e.Graphics.DrawLine(pen, 0, 63, 1060, 63);
            };

            lblTitle = new Label
            {
                Text = "Dashboard",
                Bounds = new Rectangle(24, 8, 300, 28),
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                BackColor = Color.Transparent
            };
            pnlTopbar.Controls.Add(lblTitle);

            lblGreeting = new Label
            {
                Text = DateTime.Now.ToString("dddd, MMMM dd, yyyy") + "  |  Welcome back, " + Session.FullName + "!",
                Bounds = new Rectangle(24, 36, 700, 16),
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                BackColor = Color.Transparent
            };
            pnlTopbar.Controls.Add(lblGreeting);

            var lblBell = new Label
            {
                Text = "🔔  1",
                Bounds = new Rectangle(880, 18, 70, 28),
                Font = new Font("Segoe UI", 10),
                ForeColor = Color.FromArgb(30, 41, 59),
                BackColor = Color.FromArgb(241, 245, 249),
                TextAlign = ContentAlignment.MiddleCenter
            };
            pnlTopbar.Controls.Add(lblBell);

            var lblAdmin = new Label
            {
                Text = "  " + Session.FullName + "  ▾",
                Bounds = new Rectangle(955, 14, 100, 36),
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(30, 41, 59),
                BackColor = Color.FromArgb(241, 245, 249),
                TextAlign = ContentAlignment.MiddleCenter,
                Cursor = Cursors.Hand
            };
            lblAdmin.Click += (s, e) =>
            {
                if (MessageBox.Show("Are you sure you want to log out?", "Logout",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    Close();
            };
            pnlTopbar.Controls.Add(lblAdmin);
        }

        // ── Main content ───────────────────────────────────────────
        private void BuildMain()
        {
            pnlMain = new Panel
            {
                Bounds = new Rectangle(220, 64, 1060, 696),
                BackColor = Color.FromArgb(248, 250, 252),
                AutoScroll = true
            };
            Controls.Add(pnlMain);

            string[] kpiTitles = { "Total Employees", "Departments", "Customers", "Total Orders" };
            Color[] kpiColors =
            {
                Color.FromArgb(59,130,246),
                Color.FromArgb(16,185,129),
                Color.FromArgb(234,179,8),
                Color.FromArgb(239,68,68)
            };
            string[] kpiSubs = { "+2 this month", "All active", "+1 new", "PHP 4,850" };
            var kpiLabels = new Label[4];

            for (int i = 0; i < 4; i++)
            {
                int ci = i;
                var card = new Panel
                {
                    Bounds = new Rectangle(20 + i * 255, 16, 240, 100),
                    BackColor = Color.White
                };
                card.Paint += (s, e) =>
                {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                        e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                    using (var br = new SolidBrush(kpiColors[ci]))
                        e.Graphics.FillRectangle(br, 0, 0, 4, card.Height);
                };
                pnlMain.Controls.Add(card);

                var lbl = new Label
                {
                    Text = kpiTitles[i],
                    Bounds = new Rectangle(16, 14, 200, 16),
                    Font = new Font("Segoe UI", 8.5f),
                    ForeColor = Color.Gray,
                    BackColor = Color.Transparent
                };
                card.Controls.Add(lbl);

                kpiLabels[i] = new Label
                {
                    Text = "—",
                    Bounds = new Rectangle(16, 34, 180, 36),
                    Font = new Font("Segoe UI", 24, FontStyle.Bold),
                    ForeColor = kpiColors[i],
                    BackColor = Color.Transparent
                };
                card.Controls.Add(kpiLabels[i]);

                var sub = new Label
                {
                    Text = kpiSubs[i],
                    Bounds = new Rectangle(16, 76, 200, 16),
                    Font = new Font("Segoe UI", 7.5f),
                    ForeColor = Color.Gray,
                    BackColor = Color.Transparent
                };
                card.Controls.Add(sub);
            }

            lblEmpCount = kpiLabels[0];
            lblDeptCount = kpiLabels[1];
            lblCustCount = kpiLabels[2];
            lblOrderCount = kpiLabels[3];

            var lblOrders = new Label
            {
                Text = "Recent Orders",
                Bounds = new Rectangle(20, 130, 200, 22),
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                BackColor = Color.Transparent
            };
            pnlMain.Controls.Add(lblOrders);

            dgvOrders = BuildGrid(new Rectangle(20, 158, 550, 220));
            dgvOrders.Columns.Add("OrderID", "Order ID");
            dgvOrders.Columns.Add("Customer", "Customer");
            dgvOrders.Columns.Add("Dept", "Dept");
            dgvOrders.Columns.Add("Amount", "Amount");
            dgvOrders.Columns.Add("Date", "Date");
            dgvOrders.Columns.Add("Status", "Status");
            pnlMain.Controls.Add(dgvOrders);

            var lblChart = new Label
            {
                Text = "Salary by Department",
                Bounds = new Rectangle(590, 130, 260, 22),
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                BackColor = Color.Transparent
            };
            pnlMain.Controls.Add(lblChart);

            pnlChart = new Panel
            {
                Bounds = new Rectangle(590, 158, 440, 220),
                BackColor = Color.White
            };
            pnlChart.Paint += DrawSalaryChart;
            pnlMain.Controls.Add(pnlChart);

            var lblAudit = new Label
            {
                Text = "Audit Log",
                Bounds = new Rectangle(20, 395, 200, 22),
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                BackColor = Color.Transparent
            };
            pnlMain.Controls.Add(lblAudit);

            dgvAudit = BuildGrid(new Rectangle(20, 422, 1010, 200));
            dgvAudit.Columns.Add("Table", "Table");
            dgvAudit.Columns.Add("RecordID", "Record ID");
            dgvAudit.Columns.Add("Action", "Action");
            dgvAudit.Columns.Add("Time", "Timestamp");
            pnlMain.Controls.Add(dgvAudit);
        }

        // ── Load data ──────────────────────────────────────────────
        private void LoadDashboard()
        {
            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    lblEmpCount.Text = Scalar(conn, "SELECT COUNT(*) FROM employee").ToString();
                    lblDeptCount.Text = Scalar(conn, "SELECT COUNT(*) FROM department").ToString();
                    lblCustCount.Text = Scalar(conn, "SELECT COUNT(*) FROM customer").ToString();
                    lblOrderCount.Text = Scalar(conn, "SELECT COUNT(*) FROM orders").ToString();

                    string sql = @"SELECT o.order_id, CONCAT(c.first_name,' ',c.last_name) AS cust,
                                   d.dept_name, o.order_amount, o.order_date
                                   FROM orders o
                                   JOIN customer c ON o.customer_id=c.customer_id
                                   JOIN department d ON o.department_id=d.department_id
                                   ORDER BY o.order_date DESC LIMIT 8";
                    using (var cmd = new MySqlCommand(sql, conn))
                    using (var rdr = cmd.ExecuteReader())
                    {
                        string[] statuses = { "Paid", "Paid", "Pending", "Paid", "Overdue", "Paid", "Paid", "Pending" };
                        int row = 0;
                        while (rdr.Read())
                        {
                            string status = row < statuses.Length ? statuses[row] : "Paid";
                            dgvOrders.Rows.Add(
                                string.Format("ORD-{0:D3}", rdr.GetInt32(0)),
                                rdr.GetString(1),
                                rdr.GetString(2),
                                string.Format("₱{0:N0}", rdr.GetDecimal(3)),
                                rdr.GetDateTime(4).ToString("MM-dd"),
                                status);
                            row++;
                        }
                    }

                    dgvOrders.CellFormatting += (s, e) =>
                    {
                        if (e.ColumnIndex == 5 && e.Value != null)
                        {
                            string val = e.Value.ToString();
                            if (val == "Paid") e.CellStyle.ForeColor = Color.FromArgb(16, 185, 129);
                            else if (val == "Pending") e.CellStyle.ForeColor = Color.FromArgb(234, 179, 8);
                            else if (val == "Overdue") e.CellStyle.ForeColor = Color.FromArgb(239, 68, 68);
                            else e.CellStyle.ForeColor = Color.Gray;
                            e.CellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
                        }
                    };

                    _chartData.Clear();
                    string sqlSal = @"SELECT d.dept_name, SUM(e.salary)
                                      FROM department d JOIN employee e ON d.department_id=e.department_id
                                      GROUP BY d.dept_name ORDER BY SUM(e.salary) DESC";
                    using (var cmd = new MySqlCommand(sqlSal, conn))
                    using (var rdr = cmd.ExecuteReader())
                    {
                        while (rdr.Read())
                            _chartData.Add((rdr.GetString(0), rdr.GetDouble(1)));
                    }
                    pnlChart.Invalidate();

                    string sqlAudit = "SELECT table_name, record_id, action, action_time FROM audit_log ORDER BY action_time DESC LIMIT 10";
                    using (var cmd = new MySqlCommand(sqlAudit, conn))
                    using (var rdr = cmd.ExecuteReader())
                    {
                        while (rdr.Read())
                            dgvAudit.Rows.Add(
                                rdr["table_name"],
                                rdr["record_id"],
                                rdr["action"],
                                Convert.ToDateTime(rdr["action_time"]).ToString("yyyy-MM-dd HH:mm"));
                    }

                    dgvAudit.CellFormatting += (s, e) =>
                    {
                        if (e.ColumnIndex == 2 && e.Value != null)
                        {
                            string val = e.Value.ToString();
                            if (val == "INSERT") e.CellStyle.ForeColor = Color.FromArgb(16, 185, 129);
                            else if (val == "UPDATE") e.CellStyle.ForeColor = Color.FromArgb(234, 179, 8);
                            else if (val == "DELETE") e.CellStyle.ForeColor = Color.FromArgb(239, 68, 68);
                            else e.CellStyle.ForeColor = Color.Gray;
                            e.CellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
                        }
                    };
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Load error: " + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ── Salary bar chart ───────────────────────────────────────
        private void DrawSalaryChart(object sender, PaintEventArgs e)
        {
            if (_chartData.Count == 0) return;
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);

            double max = 0;
            foreach (var d in _chartData)
                if (d.salary > max) max = d.salary;

            Color[] colors =
            {
                Color.FromArgb(59,130,246), Color.FromArgb(16,185,129),
                Color.FromArgb(168,85,247), Color.FromArgb(234,179,8),
                Color.FromArgb(239,68,68),  Color.FromArgb(20,184,166),
                Color.FromArgb(249,115,22), Color.FromArgb(236,72,153)
            };

            int barH = 22, gap = 10, startY = 14, labelW = 70, rightPad = 50;
            int barAreaW = pnlChart.Width - labelW - rightPad - 10;

            for (int i = 0; i < Math.Min(_chartData.Count, 8); i++)
            {
                int y2 = startY + i * (barH + gap);
                string dept = _chartData[i].dept;
                double salary = _chartData[i].salary;
                int barW = (int)(salary / max * barAreaW);

                g.DrawString(Utils.Truncate(dept, 6),
                    new Font("Segoe UI", 8), Brushes.Gray,
                    new RectangleF(4, y2 + 4, labelW - 4, barH));

                using (var br = new SolidBrush(colors[i % colors.Length]))
                    g.FillRectangle(br, labelW, y2, barW, barH);

                g.DrawString(Utils.FormatPeso(salary),
                    new Font("Segoe UI", 7.5f), Brushes.Gray,
                    labelW + barW + 4, y2 + 5);
            }
        }

        // ── Helpers ────────────────────────────────────────────────
        private static object Scalar(MySqlConnection conn, string sql)
        {
            using (var cmd = new MySqlCommand(sql, conn))
                return cmd.ExecuteScalar() ?? 0;
        }

        private static DataGridView BuildGrid(Rectangle bounds)
        {
            var grid = new DataGridView
            {
                Bounds = bounds,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                Font = new Font("Segoe UI", 8.5f),
                GridColor = Color.FromArgb(226, 232, 240)
            };
            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(71, 85, 105);
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(219, 234, 254);
            grid.DefaultCellStyle.SelectionForeColor = Color.FromArgb(15, 23, 42);
            grid.EnableHeadersVisualStyles = false;
            return grid;
        }
    }
}