using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using WorkSphereIS.Database;
using WorkSphereIS.Helpers;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmLogin : System.Windows.Forms.Form
    {
        private Panel    pnlLeft, pnlCard;
        private Label    lblLogo, lblTitle, lblSub, lblUser, lblPass, lblVersion, lblCopy;
        private TextBox  txtUsername, txtPassword;
        private CheckBox chkRemember;
        private LinkLabel lnkForgot;
        private Button   btnSignIn;
        private PictureBox picEye;
        private bool     _showPass = false;

        public FrmLogin()
        {
            InitUI();
            LoadRemembered();
        }

        private void InitUI()
        {
            Text            = "WorkSphere IS — Login";
            Size            = new Size(1100, 680);
            StartPosition   = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox     = false;
            BackColor       = Color.FromArgb(15, 23, 42);

            var bg = new Panel { Dock = DockStyle.Fill, BackColor = Color.Transparent };
            bg.Paint += (s, e) =>
            {
                using (var br = new SolidBrush(Color.FromArgb(30, 59, 130, 246)))
                {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    e.Graphics.FillEllipse(br, -80, -80, 350, 350);
                    e.Graphics.FillEllipse(br, Width - 200, -60, 300, 300);
                    e.Graphics.FillEllipse(br, -60, Height - 200, 250, 250);
                }
            };
            Controls.Add(bg);

            pnlCard = new Panel
            {
                Size      = new Size(370, 480),
                BackColor = Color.White,
                Cursor    = Cursors.Default
            };
            pnlCard.Paint += (s, e) =>
            {
                var r = new Rectangle(0, 0, pnlCard.Width - 1, pnlCard.Height - 1);
                using (var path = RoundRect(r, 12))
                {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    e.Graphics.FillPath(new SolidBrush(Color.White), path);
                    using (var pen = new Pen(Color.FromArgb(59, 130, 246), 4))
                        e.Graphics.DrawLine(pen, 12, 0, pnlCard.Width - 12, 0);
                }
            };
            Controls.Add(pnlCard);
            CenterCard();
            Resize += (s, e) => { CenterCard(); bg.Invalidate(); };

            int x = 35, y = 30, w = 300;

            lblLogo = MakeLabel("WS", new Font("Segoe UI", 16, FontStyle.Bold),
                Color.White, new Rectangle(x + 105, y, 90, 44));
            lblLogo.BackColor = Color.FromArgb(59, 130, 246);
            lblLogo.TextAlign = ContentAlignment.MiddleCenter;
            RoundControl(lblLogo, 10);
            pnlCard.Controls.Add(lblLogo);

            lblTitle = MakeLabel("Welcome Back",
                new Font("Segoe UI", 17, FontStyle.Bold),
                Color.FromArgb(15, 23, 42),
                new Rectangle(x, y + 55, w, 30));
            lblTitle.TextAlign = ContentAlignment.MiddleCenter;
            pnlCard.Controls.Add(lblTitle);

            lblSub = MakeLabel("Sign in to WorkSphere Information System",
                new Font("Segoe UI", 8.5f), Color.Gray,
                new Rectangle(x, y + 88, w, 20));
            lblSub.TextAlign = ContentAlignment.MiddleCenter;
            pnlCard.Controls.Add(lblSub);

            lblUser = MakeLabel("Username / Email",
                new Font("Segoe UI", 8.5f, FontStyle.Bold),
                Color.FromArgb(30, 41, 59),
                new Rectangle(x, y + 120, w, 18));
            pnlCard.Controls.Add(lblUser);

            txtUsername = new TextBox
            {
                Bounds      = new Rectangle(x, y + 140, w, 32),
                Font        = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle,
                Text        = "admin@worksphere.local"
            };
            pnlCard.Controls.Add(txtUsername);

            lblPass = MakeLabel("Password",
                new Font("Segoe UI", 8.5f, FontStyle.Bold),
                Color.FromArgb(30, 41, 59),
                new Rectangle(x, y + 185, w, 18));
            pnlCard.Controls.Add(lblPass);

            txtPassword = new TextBox
            {
                Bounds       = new Rectangle(x, y + 205, w, 32),
                Font         = new Font("Segoe UI", 10),
                BorderStyle  = BorderStyle.FixedSingle,
                PasswordChar = '●'
            };
            pnlCard.Controls.Add(txtPassword);

            picEye = new PictureBox
            {
                Bounds    = new Rectangle(x + 272, y + 210, 22, 22),
                Cursor    = Cursors.Hand,
                SizeMode  = PictureBoxSizeMode.CenterImage,
                BackColor = Color.Transparent
            };
            picEye.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var p = new Pen(Color.Gray, 1.5f))
                {
                    e.Graphics.DrawEllipse(p, 5, 7, 12, 8);
                    e.Graphics.FillEllipse(Brushes.Gray, 9, 9, 4, 4);
                    if (_showPass)
                        e.Graphics.DrawLine(p, 3, 4, 19, 18);
                }
            };
            picEye.Click += (s, e) =>
            {
                _showPass = !_showPass;
                txtPassword.PasswordChar = _showPass ? '\0' : '●';
                picEye.Invalidate();
            };
            pnlCard.Controls.Add(picEye);

            chkRemember = new CheckBox
            {
                Text      = "Remember me",
                Bounds    = new Rectangle(x, y + 248, 130, 20),
                Font      = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(30, 41, 59)
            };
            pnlCard.Controls.Add(chkRemember);

            lnkForgot = new LinkLabel
            {
                Text      = "Forgot password?",
                Bounds    = new Rectangle(x + 190, y + 248, 110, 20),
                Font      = new Font("Segoe UI", 8.5f),
                LinkColor = Color.FromArgb(59, 130, 246),
                TextAlign = ContentAlignment.MiddleRight
            };
            lnkForgot.LinkClicked += (s, e) =>
            {
                Hide();
                new FrmPasswordRecovery().ShowDialog();
                Show();
            };
            pnlCard.Controls.Add(lnkForgot);

            btnSignIn = new Button
            {
                Text      = "Sign In",
                Bounds    = new Rectangle(x, y + 280, w, 40),
                Font      = new Font("Segoe UI", 11, FontStyle.Bold),
                BackColor = Color.FromArgb(59, 130, 246),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor    = Cursors.Hand
            };
            btnSignIn.FlatAppearance.BorderSize = 0;
            btnSignIn.Click      += BtnSignIn_Click;
            btnSignIn.MouseEnter += (s, e) => btnSignIn.BackColor = Color.FromArgb(37, 99, 235);
            btnSignIn.MouseLeave += (s, e) => btnSignIn.BackColor = Color.FromArgb(59, 130, 246);
            RoundControl(btnSignIn, 6);
            pnlCard.Controls.Add(btnSignIn);

            var divider = MakeLabel("— or —",
                new Font("Segoe UI", 8), Color.LightGray,
                new Rectangle(x, y + 334, w, 16));
            divider.TextAlign = ContentAlignment.MiddleCenter;
            pnlCard.Controls.Add(divider);

            lblVersion = MakeLabel("WorkSphere Information System  v1.0.0",
                new Font("Segoe UI", 7.5f), Color.Silver,
                new Rectangle(x, y + 360, w, 16));
            lblVersion.TextAlign = ContentAlignment.MiddleCenter;
            pnlCard.Controls.Add(lblVersion);

            lblCopy = MakeLabel("© 2026 All Rights Reserved",
                new Font("Segoe UI", 7.5f), Color.Silver,
                new Rectangle(x, y + 378, w, 16));
            lblCopy.TextAlign = ContentAlignment.MiddleCenter;
            pnlCard.Controls.Add(lblCopy);

            txtPassword.KeyDown += (s, e) =>
            { if (e.KeyCode == Keys.Enter) BtnSignIn_Click(s, e); };
            AcceptButton = btnSignIn;
        }

        private void CenterCard()
        {
            pnlCard.Location = new Point(
                (ClientSize.Width  - pnlCard.Width)  / 2,
                (ClientSize.Height - pnlCard.Height) / 2);
                pnlCard.BringToFront();
        }

        private void BtnSignIn_Click(object sender, EventArgs e)
        {
            string input = txtUsername.Text.Trim();
            string pass  = txtPassword.Text;

            if (string.IsNullOrEmpty(input) || string.IsNullOrEmpty(pass))
            {
                ShowError("Please enter your username/email and password.");
                return;
            }

            string hashed = Utils.HashPassword(pass);

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    string sql = @"SELECT user_id, username, email, full_name, role, is_active
                                   FROM users
                                   WHERE (username=@i OR email=@i) AND password=@p
                                   LIMIT 1";
                    using (var cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@i", input);
                        cmd.Parameters.AddWithValue("@p", hashed);

                        using (var rdr = cmd.ExecuteReader())
                        {
                            if (rdr.Read())
                            {
                                if (!rdr.GetBoolean("is_active"))
                                {
                                    ShowError("This account is inactive. Contact your administrator.");
                                    return;
                                }

                                Session.UserId   = rdr.GetInt32("user_id");
                                Session.Username = rdr.GetString("username");
                                Session.Email    = rdr.GetString("email");
                                Session.FullName = rdr.GetString("full_name");
                                Session.Role     = rdr.GetString("role");
                                Session.IsActive = true;

                                if (chkRemember.Checked)
                                    Properties.Settings.Default.SavedUsername = input;
                                else
                                    Properties.Settings.Default.SavedUsername = "";
                                Properties.Settings.Default.Save();

                                rdr.Close();
                                conn.Close();

                                Hide();
                                new FrmDashboard().ShowDialog();
                                Session.Clear();
                                txtPassword.Clear();
                                Show();
                            }
                            else
                            {
                                ShowError("Invalid username/email or password.");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ShowError("Database error: " + ex.Message);
            }
        }

        private void LoadRemembered()
        {
            try
            {
                string saved = Properties.Settings.Default.SavedUsername;
                if (!string.IsNullOrEmpty(saved))
                {
                    txtUsername.Text    = saved;
                    chkRemember.Checked = true;
                    txtPassword.Focus();
                }
            }
            catch { }
        }

        private static void ShowError(string msg) =>
            MessageBox.Show(msg, "Login Failed",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);

        private static Label MakeLabel(string text, Font font, Color fore, Rectangle bounds)
        {
            return new Label
            {
                Text      = text,
                Font      = font,
                ForeColor = fore,
                Bounds    = bounds,
                BackColor = Color.Transparent
            };
        }

        private static void RoundControl(Control c, int radius)
        {
            var r = new Rectangle(0, 0, c.Width, c.Height);
            using (var path = RoundRect(r, radius))
                c.Region = new Region(path);
        }

        private static GraphicsPath RoundRect(Rectangle r, int radius)
        {
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, radius * 2, radius * 2, 180, 90);
            path.AddArc(r.Right - radius * 2, r.Y, radius * 2, radius * 2, 270, 90);
            path.AddArc(r.Right - radius * 2, r.Bottom - radius * 2, radius * 2, radius * 2, 0, 90);
            path.AddArc(r.X, r.Bottom - radius * 2, radius * 2, radius * 2, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
