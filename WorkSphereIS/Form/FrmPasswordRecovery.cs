using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using WorkSphereIS.Database;
using WorkSphereIS.Helpers;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Forms
{
    public class FrmPasswordRecovery : System.Windows.Forms.Form
    {
        private Panel pnlCard;
        private TextBox txtEmail, txtNewPass, txtConfirmPass;
        private Button btnReset;
        private Label lblStatus;
        private bool _showPass = false;

        public FrmPasswordRecovery()
        {
            Text = "WorkSphere IS — Password Recovery";
            Size = new Size(500, 400);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            BackColor = Color.FromArgb(15, 23, 42);
            BuildUI();
        }

        private void BuildUI()
        {
            pnlCard = new Panel
            {
                Size = new Size(400, 320),
                BackColor = Color.White
            };
            pnlCard.Paint += (s, e) =>
            {
                var r = new Rectangle(0, 0, pnlCard.Width - 1, pnlCard.Height - 1);
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var pen = new Pen(Color.FromArgb(59, 130, 246), 4))
                    e.Graphics.DrawLine(pen, 12, 0, pnlCard.Width - 12, 0);
            };
            Controls.Add(pnlCard);
            CenterCard();
            Resize += (s, e) => CenterCard();

            int x = 30, y = 24, w = 340;

            var lblTitle = new Label
            {
                Text = "Password Recovery",
                Font = new Font("Segoe UI", 15, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Bounds = new Rectangle(x, y, w, 30),
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            };
            pnlCard.Controls.Add(lblTitle);

            var lblSub = new Label
            {
                Text = "Enter your account email to reset your password.",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.Gray,
                Bounds = new Rectangle(x, y + 34, w, 18),
                BackColor = Color.Transparent
            };
            pnlCard.Controls.Add(lblSub);

            // Email
            pnlCard.Controls.Add(MakeLbl("Account Email", x, y + 66, w));
            txtEmail = new TextBox
            {
                Bounds = new Rectangle(x, y + 86, w, 30),
                Font = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle
            };
            pnlCard.Controls.Add(txtEmail);

            // New Password
            pnlCard.Controls.Add(MakeLbl("New Password", x, y + 130, w));
            txtNewPass = new TextBox
            {
                Bounds = new Rectangle(x, y + 150, w, 30),
                Font = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle,
                PasswordChar = '●'
            };
            pnlCard.Controls.Add(txtNewPass);

            // Confirm Password
            pnlCard.Controls.Add(MakeLbl("Confirm Password", x, y + 194, w));
            txtConfirmPass = new TextBox
            {
                Bounds = new Rectangle(x, y + 214, w, 30),
                Font = new Font("Segoe UI", 10),
                BorderStyle = BorderStyle.FixedSingle,
                PasswordChar = '●'
            };
            pnlCard.Controls.Add(txtConfirmPass);

            // Status label
            lblStatus = new Label
            {
                Text = "",
                Bounds = new Rectangle(x, y + 254, w, 18),
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(239, 68, 68),
                BackColor = Color.Transparent
            };
            pnlCard.Controls.Add(lblStatus);

            // Reset button
            btnReset = new Button
            {
                Text = "Reset Password",
                Bounds = new Rectangle(x, y + 276, w, 38),
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                BackColor = Color.FromArgb(59, 130, 246),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnReset.FlatAppearance.BorderSize = 0;
            btnReset.Click += BtnReset_Click;
            btnReset.MouseEnter += (s, e) => btnReset.BackColor = Color.FromArgb(37, 99, 235);
            btnReset.MouseLeave += (s, e) => btnReset.BackColor = Color.FromArgb(59, 130, 246);
            pnlCard.Controls.Add(btnReset);
        }

        private void CenterCard()
        {
            pnlCard.Location = new System.Drawing.Point(
                (ClientSize.Width - pnlCard.Width) / 2,
                (ClientSize.Height - pnlCard.Height) / 2);
            pnlCard.BringToFront();
        }

        private void BtnReset_Click(object sender, EventArgs e)
        {
            lblStatus.Text = "";
            string email = txtEmail.Text.Trim();
            string newPass = txtNewPass.Text;
            string confirmPass = txtConfirmPass.Text;

            if (string.IsNullOrEmpty(email))
            { lblStatus.Text = "Please enter your email address."; return; }

            if (string.IsNullOrEmpty(newPass) || newPass.Length < 6)
            { lblStatus.Text = "Password must be at least 6 characters."; return; }

            if (newPass != confirmPass)
            { lblStatus.Text = "Passwords do not match."; return; }

            try
            {
                using (var conn = DBConnection.GetConnection())
                {
                    // Check if email exists
                    string checkSql = "SELECT COUNT(*) FROM users WHERE email=@e AND is_active=1";
                    using (var cmd = new MySqlCommand(checkSql, conn))
                    {
                        cmd.Parameters.AddWithValue("@e", email);
                        int count = Convert.ToInt32(cmd.ExecuteScalar());
                        if (count == 0)
                        {
                            lblStatus.Text = "No active account found with that email.";
                            return;
                        }
                    }

                    // Update password
                    string hashed = Utils.HashPassword(newPass);
                    string updateSql = "UPDATE users SET password=@p WHERE email=@e AND is_active=1";
                    using (var cmd = new MySqlCommand(updateSql, conn))
                    {
                        cmd.Parameters.AddWithValue("@p", hashed);
                        cmd.Parameters.AddWithValue("@e", email);
                        cmd.ExecuteNonQuery();
                    }
                }

                MessageBox.Show("Password reset successfully!\nYou can now log in with your new password.",
                    "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Close();
            }
            catch (Exception ex)
            {
                lblStatus.Text = "Error: " + ex.Message;
            }
        }

        private static Label MakeLbl(string text, int x, int y, int w)
        {
            return new Label
            {
                Text = text,
                Bounds = new System.Drawing.Rectangle(x, y, w, 18),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                BackColor = Color.Transparent
            };
        }
    }
}
