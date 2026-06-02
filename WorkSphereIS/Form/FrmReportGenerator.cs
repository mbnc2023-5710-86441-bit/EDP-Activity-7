using System;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using WorkSphereIS.Database;
using WorkSphereIS.Helpers;
using MySql.Data.MySqlClient;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Style;

namespace WorkSphereIS.Forms
{
    public class FrmReportGenerator : System.Windows.Forms.Form
    {
        private ComboBox cmbReport;
        private DataGridView dgv;
        private Button btnGenerate, btnExport;
        private Label lblTitle, lblStatus;
        private DataTable _data;
        private string _reportTitle = "";

        // ── WorkSphere logo embedded as base64 PNG ──────────────────
        private const string WS_LOGO_BASE64 = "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";

        public FrmReportGenerator()
        {
            Text = "WorkSphere IS — Report Generator";
            Size = new Size(1000, 660);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            BackColor = Color.FromArgb(248, 250, 252);
            BuildUI();
        }

        private void BuildUI()
        {
            // ── Top bar ──
            var pnlTop = new Panel { Bounds = new Rectangle(0, 0, 1000, 64), BackColor = Color.White };
            pnlTop.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 63, pnlTop.Width, 63);
                using (var pen = new Pen(Color.FromArgb(16, 185, 129), 3))
                    e.Graphics.DrawLine(pen, 0, 0, 3, 64);
            };
            Controls.Add(pnlTop);

            lblTitle = new Label
            {
                Text = "Report Generator",
                Font = new Font("Segoe UI", 14, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Bounds = new Rectangle(18, 12, 360, 28),
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblTitle);

            lblStatus = new Label
            {
                Text = "Select a report type and click Generate.",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                Bounds = new Rectangle(18, 42, 600, 16),
                BackColor = Color.Transparent
            };
            pnlTop.Controls.Add(lblStatus);

            // ── Toolbar ──
            var pnlBar = new Panel { Bounds = new Rectangle(0, 64, 1000, 52), BackColor = Color.FromArgb(248, 250, 252) };
            pnlBar.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(pen, 0, 51, pnlBar.Width, 51);
            };
            Controls.Add(pnlBar);

            pnlBar.Controls.Add(new Label
            {
                Text = "Report:",
                Bounds = new Rectangle(16, 16, 55, 20),
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                BackColor = Color.Transparent
            });

            cmbReport = new ComboBox
            {
                Bounds = new Rectangle(74, 13, 280, 28),
                Font = new Font("Segoe UI", 9),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cmbReport.Items.AddRange(new object[]
            {
                "Employee - Department Report",
                "Salary by Department",
                "Sales by Department",
                "Order Details Report"
            });
            cmbReport.SelectedIndex = 0;
            pnlBar.Controls.Add(cmbReport);

            btnGenerate = MakeBtn("Generate", Color.FromArgb(59, 130, 246), Color.White,
                new Rectangle(368, 11, 100, 30));
            btnGenerate.Click += BtnGenerate_Click;
            pnlBar.Controls.Add(btnGenerate);

            btnExport = MakeBtn("Export to Excel", Color.FromArgb(16, 185, 129), Color.White,
                new Rectangle(478, 11, 130, 30));
            btnExport.Click += BtnExport_Click;
            btnExport.Enabled = false;
            pnlBar.Controls.Add(btnExport);

            // ── Grid ──
            dgv = new DataGridView
            {
                Bounds = new Rectangle(0, 116, 1000, 520),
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
                RowTemplate = { Height = 34 }
            };
            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(71, 85, 105);
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(219, 234, 254);
            dgv.DefaultCellStyle.SelectionForeColor = Color.FromArgb(15, 23, 42);
            dgv.EnableHeadersVisualStyles = false;
            Controls.Add(dgv);
        }

        // ── Generate ─────────────────────────────────────────────────
        private void BtnGenerate_Click(object sender, EventArgs e)
        {
            string[] titles =
            {
                "Employee - Department Report",
                "Salary by Department",
                "Sales by Department",
                "Order Details Report"
            };
            string[] sqls =
            {
                @"SELECT e.employee_id AS 'Emp ID',
                         CONCAT(e.first_name,' ',e.last_name) AS 'Employee',
                         e.salary AS 'Salary',
                         IFNULL(d.dept_name,'—') AS 'Department'
                  FROM employee e
                  LEFT JOIN department d ON e.department_id = d.department_id
                  ORDER BY e.employee_id",

                @"SELECT d.dept_name AS 'Department',
                         IFNULL(SUM(e.salary),0) AS 'Total Salary'
                  FROM department d
                  LEFT JOIN employee e ON d.department_id = e.department_id
                  GROUP BY d.dept_name
                  ORDER BY SUM(e.salary) DESC",

                @"SELECT d.dept_name AS 'Department',
                         IFNULL(SUM(o.order_amount),0) AS 'Total Sales'
                  FROM department d
                  LEFT JOIN orders o ON d.department_id = o.department_id
                  GROUP BY d.dept_name
                  ORDER BY SUM(o.order_amount) DESC",

                @"SELECT o.order_id AS 'Order ID',
                         CONCAT(c.first_name,' ',c.last_name) AS 'Customer',
                         d.dept_name AS 'Department',
                         o.order_date AS 'Date',
                         o.order_amount AS 'Amount'
                  FROM orders o
                  JOIN customer c ON o.customer_id = c.customer_id
                  JOIN department d ON o.department_id = d.department_id
                  ORDER BY o.order_date DESC"
            };

            int idx = cmbReport.SelectedIndex;
            _reportTitle = titles[idx];

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    var da = new MySqlDataAdapter(sqls[idx], conn);
                    _data = new DataTable();
                    da.Fill(_data);
                    dgv.DataSource = _data;
                    lblStatus.Text = _data.Rows.Count + " record(s)  —  " + _reportTitle;
                    btnExport.Enabled = _data.Rows.Count > 0;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ── Export to Excel ──────────────────────────────────────────
        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (_data == null || _data.Rows.Count == 0)
            {
                MessageBox.Show("Generate a report first.", "Info",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var sfd = new SaveFileDialog
            {
                Title = "Save Excel Report",
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                FileName = _reportTitle.Replace(" ", "_") + "_" +
                           DateTime.Now.ToString("yyyyMMdd_HHmm") + ".xlsx"
            };
            if (sfd.ShowDialog() != DialogResult.OK) return;

            try
            {
                using (var pkg = new ExcelPackage())
                {
                    // ════════════════════════════════════════════════
                    // SHEET 1 — Report
                    // ════════════════════════════════════════════════
                    var ws = pkg.Workbook.Worksheets.Add("Report");
                    int cols = _data.Columns.Count;
                    string lastCol = GetExcelCol(Math.Max(cols, 8));

                    // ── Logo area background (A1:B3) ──────────────
                    ws.Cells["A1:B3"].Merge = true;
                    ws.Cells["A1"].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells["A1"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(15, 23, 42));

                    ws.Row(1).Height = 32;
                    ws.Row(2).Height = 32;
                    ws.Row(3).Height = 32;

                    ws.Column(1).Width = 13;
                    ws.Column(2).Width = 13;

                    // ── Embed actual WorkSphere logo ───────────────
                    try
                    {
                        byte[] logoBytes = Convert.FromBase64String(WS_LOGO_BASE64);
                        using (var ms = new MemoryStream(logoBytes))
                        using (var logoImg = Image.FromStream(ms))
                        {
                            var logoPic = ws.Drawings.AddPicture("CompanyLogo", logoImg);
                            logoPic.SetPosition(0, 0, 0, 0);
                            logoPic.SetSize(182, 126);
                        }
                    }
                    catch
                    {
                        // Fallback: styled "WS" text if image fails to load
                        ws.Cells["A1"].Value = "WS";
                        ws.Cells["A1"].Style.Font.Bold = true;
                        ws.Cells["A1"].Style.Font.Size = 20;
                        ws.Cells["A1"].Style.Font.Color.SetColor(Color.White);
                        ws.Cells["A1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        ws.Cells["A1"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    }

                    // ── Company name (C1:lastCol 3) ──
                    ws.Cells["C1:" + lastCol + "1"].Merge = true;
                    ws.Cells["C1"].Value = "WORKSPHERE INFORMATION SYSTEM";
                    ws.Cells["C1"].Style.Font.Bold = true;
                    ws.Cells["C1"].Style.Font.Size = 16;
                    ws.Cells["C1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    ws.Cells["C1"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    ws.Cells["C1"].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells["C1"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(15, 23, 42));
                    ws.Cells["C1"].Style.Font.Color.SetColor(Color.White);

                    ws.Cells["C2:" + lastCol + "2"].Merge = true;
                    ws.Cells["C2"].Value = "Bicol Region, Philippines";
                    ws.Cells["C2"].Style.Font.Size = 9;
                    ws.Cells["C2"].Style.Font.Italic = true;
                    ws.Cells["C2"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    ws.Cells["C2"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    ws.Cells["C2"].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells["C2"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(15, 23, 42));
                    ws.Cells["C2"].Style.Font.Color.SetColor(Color.Silver);

                    ws.Cells["C3:" + lastCol + "3"].Merge = true;
                    ws.Cells["C3"].Value = "worksphere@gmail.com  |  +63 969 143 6769";
                    ws.Cells["C3"].Style.Font.Size = 8;
                    ws.Cells["C3"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    ws.Cells["C3"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    ws.Cells["C3"].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells["C3"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(15, 23, 42));
                    ws.Cells["C3"].Style.Font.Color.SetColor(Color.Silver);

                    // ── Report title row ──
                    ws.Cells["A4:" + lastCol + "4"].Merge = true;
                    ws.Cells["A4"].Value = _reportTitle.ToUpper();
                    ws.Cells["A4"].Style.Font.Bold = true;
                    ws.Cells["A4"].Style.Font.Size = 12;
                    ws.Cells["A4"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    ws.Cells["A4"].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws.Cells["A4"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(59, 130, 246));
                    ws.Cells["A4"].Style.Font.Color.SetColor(Color.White);
                    ws.Row(4).Height = 22;

                    // ── Generated info ──
                    ws.Cells["A5:" + lastCol + "5"].Merge = true;
                    ws.Cells["A5"].Value = "Generated: " + DateTime.Now.ToString("MMMM dd, yyyy  hh:mm tt") +
                                           "   |   Generated by: " + Session.FullName;
                    ws.Cells["A5"].Style.Font.Size = 8;
                    ws.Cells["A5"].Style.Font.Italic = true;
                    ws.Cells["A5"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    ws.Cells["A5"].Style.Font.Color.SetColor(Color.Gray);
                    ws.Row(6).Height = 6; // spacer

                    // ── Column headers ──
                    int headerRow = 7;
                    for (int c = 0; c < cols; c++)
                    {
                        var hCell = ws.Cells[headerRow, c + 1];
                        hCell.Value = _data.Columns[c].ColumnName;
                        hCell.Style.Font.Bold = true;
                        hCell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                        hCell.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(241, 245, 249));
                        hCell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                        StyleBorder(hCell, Color.FromArgb(203, 213, 225));
                    }

                    // ── Data rows ──
                    for (int r = 0; r < _data.Rows.Count; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            var cell = ws.Cells[headerRow + 1 + r, c + 1];
                            cell.Value = _data.Rows[r][c];
                            if (r % 2 == 1)
                            {
                                cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                                cell.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(248, 250, 252));
                            }
                            StyleBorder(cell, Color.FromArgb(226, 232, 240));
                        }
                    }

                    ws.Cells[ws.Dimension.Address].AutoFitColumns();

                    // Keep logo/header dimensions fixed
                    ws.Column(1).Width = 13;
                    ws.Column(2).Width = 13;

                    // Make title area wider
                    if (cols >= 3)
                        ws.Column(3).Width = 25;

                    // ── Signature placeholder ──
                    int lastDataRow = headerRow + _data.Rows.Count;
                    int sigRow = lastDataRow + 3;

                    // Left side
                    ws.Cells[sigRow, 1].Value = "Prepared by:";
                    ws.Cells[sigRow, 1].Style.Font.Bold = true;

                    ws.Cells[sigRow + 2, 1].Value = Session.FullName;
                    ws.Cells[sigRow + 2, 1].Style.Font.Bold = true;
                    ws.Cells[sigRow + 2, 1].Style.Font.UnderLine = true;

                    ws.Cells[sigRow + 3, 1].Value = Session.Role.ToUpper();
                    ws.Cells[sigRow + 3, 1].Style.Font.Size = 8;
                    ws.Cells[sigRow + 3, 1].Style.Font.Color.SetColor(Color.Gray);

                    ws.Cells[sigRow + 4, 1].Value = "Date: ___________________";

                    // Right side
                    int notedCol = Math.Max(cols, 4);

                    ws.Cells[sigRow, notedCol].Value = "Noted by:";
                    ws.Cells[sigRow, notedCol].Style.Font.Bold = true;

                    ws.Cells[sigRow + 2, notedCol].Value = "______________________________";

                    ws.Cells[sigRow + 3, notedCol].Value = "Signature over Printed Name";
                    ws.Cells[sigRow + 3, notedCol].Style.Font.Size = 8;
                    ws.Cells[sigRow + 3, notedCol].Style.Font.Color.SetColor(Color.Gray);

                    ws.Cells[sigRow + 4, notedCol].Value = "Date: ___________________";

                    // ════════════════════════════════════════════════
                    // SHEET 2 — Chart
                    // ════════════════════════════════════════════════
                    var ws2 = pkg.Workbook.Worksheets.Add("Chart");

                    ws2.Cells["A1"].Value = "Category";
                    ws2.Cells["B1"].Value = "Value";
                    ws2.Cells["A1:B1"].Style.Font.Bold = true;
                    ws2.Cells["A1:B1"].Style.Fill.PatternType = ExcelFillStyle.Solid;
                    ws2.Cells["A1:B1"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(59, 130, 246));
                    ws2.Cells["A1:B1"].Style.Font.Color.SetColor(Color.White);
                    ws2.Cells["A1:B1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                    // Find last numeric column for chart values
                    int valCol = cols - 1;
                    for (int c = cols - 1; c >= 0; c--)
                    {
                        var t = _data.Columns[c].DataType;
                        if (t == typeof(decimal) || t == typeof(double) ||
                            t == typeof(int) || t == typeof(long))
                        { valCol = c; break; }
                    }

                    int chartRows = Math.Min(_data.Rows.Count, 20);
                    for (int r = 0; r < chartRows; r++)
                    {
                        ws2.Cells[r + 2, 1].Value = _data.Rows[r][0].ToString();
                        try { ws2.Cells[r + 2, 2].Value = Convert.ToDouble(_data.Rows[r][valCol]); }
                        catch { ws2.Cells[r + 2, 2].Value = 0; }
                    }

                    ws2.Cells[ws2.Dimension.Address].AutoFitColumns();

                    var chart = ws2.Drawings.AddChart("ReportChart", eChartType.BarClustered)
                                    as ExcelBarChart;
                    if (chart != null)
                    {
                        chart.SetPosition(1, 0, 3, 0);
                        chart.SetSize(600, 400);
                        chart.Title.Text = _reportTitle;
                        chart.Title.Font.Bold = true;
                        var ser = chart.Series.Add(
                            ws2.Cells[2, 2, chartRows + 1, 2],
                            ws2.Cells[2, 1, chartRows + 1, 1]);
                        ser.Header = _data.Columns[valCol].ColumnName;
                        chart.Legend.Position = eLegendPosition.Bottom;
                    }

                    // Save
                    pkg.SaveAs(new FileInfo(sfd.FileName));
                }

                MessageBox.Show("Excel report saved!\n\n" + sfd.FileName,
                    "Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);

                System.Diagnostics.Process.Start(sfd.FileName);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "Export Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        // ── Helpers ──────────────────────────────────────────────────
        private static void StyleBorder(ExcelRange cell, Color color)
        {
            cell.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            cell.Style.Border.Top.Color.SetColor(color);
            cell.Style.Border.Bottom.Color.SetColor(color);
            cell.Style.Border.Left.Color.SetColor(color);
            cell.Style.Border.Right.Color.SetColor(color);
        }

        private static string GetExcelCol(int colNumber)
        {
            string col = "";
            while (colNumber > 0)
            {
                int rem = (colNumber - 1) % 26;
                col = (char)(65 + rem) + col;
                colNumber = (colNumber - 1) / 26;
            }
            return col;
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
}