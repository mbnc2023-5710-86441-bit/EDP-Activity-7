using System.Drawing;
using System.Windows.Forms;

namespace WorkSphereIS.Forms
{
    public class FrmAbout : System.Windows.Forms.Form
    {
        public FrmAbout()
        {
            Text = "About WorkSphere IS";
            Size = new System.Drawing.Size(400, 250);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = Color.White;

            Controls.Add(new Label
            {
                Text = "WorkSphere Information System\nv1.0.0\n© 2026 All Rights Reserved",
                Dock = DockStyle.Fill,
                Font = new System.Drawing.Font("Segoe UI", 11),
                ForeColor = Color.FromArgb(30, 41, 59),
                TextAlign = System.Drawing.ContentAlignment.MiddleCenter
            });
        }
    }
}