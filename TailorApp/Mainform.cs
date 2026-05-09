using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;

using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using MetroFramework.Forms; // Metro
using MaterialSkin.Controls; // MaterialSkin

namespace TailorApp
{
    public partial class Mainform : Form
    {

        // ===============================
        // 🔌 CONNECTION (Any PC)
        // ===============================
        // Do not initialize SqlConnection at field declaration time because
        // that triggers SqlClient type initialization (which reads config)
        // before the form is constructed. Initialize in the constructor.
        private SqlConnection con;

       

        private Form activeForm = null;
        // ✅ NOW USING USERCONTROL INSTEAD OF FORM
        private UserControl activeControl = null;
        public Mainform()
        {
            InitializeComponent();

            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=localhost\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");


            // === MAIN FORM DOUBLE BUFFER ===
            this.SetStyle(ControlStyles.AllPaintingInWmPaint |
                          ControlStyles.OptimizedDoubleBuffer |
                          ControlStyles.UserPaint, true);
            this.UpdateStyles();

            // === PANEL DOUBLE BUFFER (MOST IMPORTANT) ===
            EnableDoubleBuffering(_Mainpanel);
        }


        // ================== MAGIC FIX FOR FLICKER ==================
        private void EnableDoubleBuffering(Control control)
        {
            if (control == null) return;

            PropertyInfo prop = typeof(Control).GetProperty(
                "DoubleBuffered",
                BindingFlags.NonPublic | BindingFlags.Instance);

            prop?.SetValue(control, true, null);
        }

        // ================== OPEN USER CONTROL ==================
        private void OpenChildControl(UserControl newControl)
        {
            if (newControl == null || _Mainpanel == null)
                return;

            try
            {
                _Mainpanel.SuspendLayout();

                // 🔴 Remove old control completely
                if (activeControl != null)
                {
                    _Mainpanel.Controls.Remove(activeControl);
                    activeControl.Dispose();
                    activeControl = null;
                }

                // ✅ Add new control
                activeControl = newControl;
                activeControl.Dock = DockStyle.Fill;

                _Mainpanel.Controls.Add(activeControl);
                activeControl.BringToFront();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading view:\n" + ex.Message);
            }
            finally
            {
                _Mainpanel.ResumeLayout();
            }
        }
        // ================== BUTTON EVENTS ==================
        private void _customerlistbtn_Click(object sender, EventArgs e)
        {
          
        }

        private void _sellingcloths_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.SellingRakht());

        }

        private void _clothes_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.CustomerClothe());
        }
        private void _home_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.Home());
        }

        private void _veste_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.CustomerGoth());
        }
        private void _empolleys_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.Empolleys());
        }

        private void _stocks_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.Stock());
        }

        private void _clothstatus_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.ClohtStatus());
        }

        //==================================
        private void ApplyUserRoles()
        {
            if (Usersesion.UserType == "Admin")
            {
                // Admin → هر څه Enable
                // btnBackup.Enabled = true;

                //  menuReports.Enabled = true;
            }
            else if (Usersesion.UserType == "Employee")
            {
                // Employee → محدود صلاحیت

                _empolleys.Enabled = false;
                //_unpaidcustomer.ForeColor = Color.White;

                _settings.Enabled = false;
                //_empolleysbtn.ForeColor = Color.White;

                _unpaidfrakhat.Enabled = false;

                _unfclothes.Enabled = false;


                // btnBackup.Enabled = false;

                //  menuReports.Enabled = true; // که غواړې اجازه ورکړې
            }
        }







        //=========================================

        // ================== BACKUP ==================
        private void btnBackup_Click(object sender, EventArgs e)
        {
            try
            {
                FolderBrowserDialog fbd = new FolderBrowserDialog();
                fbd.Description = "د Backup فولډر انتخاب کړئ";

                if (fbd.ShowDialog() != DialogResult.OK)
                    return;

                using (SqlConnection con = new SqlConnection(
                    @"Data Source=localhost\SQLEXPRESS;
                      Initial Catalog=TailorsDBs;
                      Integrated Security=True;
                      Encrypt=False"))
                {
                    con.Open();

                    string dbName = con.Database;

                    string backupPath = Path.Combine(
                        fbd.SelectedPath,
                        $"{dbName}_{DateTime.Now:yyyy_MM_dd_HH_mm_ss}.bak"
                    );

                    string query = $@"
                        BACKUP DATABASE [{dbName}]
                        TO DISK = N'{backupPath}'
                        WITH INIT";

                    using (SqlCommand cmd = new SqlCommand(query, con))
                    {
                        cmd.CommandTimeout = 0;
                        cmd.ExecuteNonQuery();
                    }
                }

                MessageBox.Show(
                    "Backup په بریالیتوب سره واخیستل شو ✅",
                    "Backup",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Backup کې ستونزه راغله ❌\n\n" + ex.Message,
                    "Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }
        private void _balckup_Click(object sender, EventArgs e)
        {
            btnBackup_Click(sender, e);
        }


        private void btnExit_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
                "ایا میخواهید پروگرام بند شود؟",
                "Exit Confirmation",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (result == DialogResult.Yes)
            {
                Application.Exit();
            }
        }
        //====================================
        private void Form1_Load(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.Home());
            ApplyUserRoles();

        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void _settings_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.Settings());
        }

        private void _unpidcustomer_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.Unpaidcoustomerfromcloths());
        }
        private void unpaidcoustromerformclothes_Click(object sender, EventArgs e)
        {
            OpenChildControl(new Forms.UnpaidcustomerFormrakht());
        }

        private void siticoneMaximizeButton1_Click(object sender, EventArgs e)
        {
            this.WindowState = FormWindowState.Minimized;
        }

        private void siticoneCloseButton1_Click(object sender, EventArgs e)
        {
           
        }

        private void _Mainpanel_Paint(object sender, PaintEventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
               "ایا میخواهید  پروگرام بند شود؟",
               "Exit Confirmation",
               MessageBoxButtons.YesNo,
               MessageBoxIcon.Question
           );

            if (result == DialogResult.Yes)
            {
                Application.Exit();
            }
        }
















        //=========================
    }
}
