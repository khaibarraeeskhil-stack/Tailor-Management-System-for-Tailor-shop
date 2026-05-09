using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TailorApp.Forms
{
    public partial class login : Form
    {
        private SqlConnection con;
        public login()
        {
            InitializeComponent();


            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=localhost\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");

        }
        private void clear()
        {
            try
            {
                _username.Clear();
                _passord.Clear();
                _Usertype.SelectedItem = -1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        void Usertype()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [UserID], [UserType] FROM dbo.Users", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _Usertype.DisplayMember = "UserType"; // ښکارې نوم
                    _Usertype.ValueMember = "UserID"; // اصلي ID
                    _Usertype.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Users:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnLogin_Click(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection con = new SqlConnection(
                    @"Data Source=.\SQLEXPRESS;
              Initial Catalog=TailorsDBs;
              Integrated Security=True;
              Encrypt=False"))
                {
                    string query = @"
                SELECT COUNT(*)
                FROM Users
                WHERE UserName = @username
                  AND UserPassword = @password
                  AND UserType = @usertype";

                    SqlCommand cmd = new SqlCommand(query, con);
                    cmd.Parameters.AddWithValue("@username", _username.Text.Trim());
                    cmd.Parameters.AddWithValue("@password", _passord.Text.Trim());
                    cmd.Parameters.AddWithValue("@usertype", _Usertype.Text);

                    con.Open();

                    int result = (int)cmd.ExecuteScalar();

                    if (result > 0)
                    {
                        // ✅ دلته Session Save کېږي
                        Usersesion.UserName = _username.Text.Trim();
                        Usersesion.UserType = _Usertype.Text;

                        // Main Form خلاص کړه
                        this.Hide();
                        new Mainform().ShowDialog();
                        this.Close();
                    }
                    else
                    {
                        MessageBox.Show(
                            "Username، Password یا User Type غلط دی",
                            "Login Failed",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }


        private void login_Load(object sender, EventArgs e)
        {
            Usertype();
        }

        private void _login_Click(object sender, EventArgs e)
        {
            btnLogin_Click(sender, e);
        }

        private void pictureBox5_Click(object sender, EventArgs e)
        {
            _passord.UseSystemPasswordChar = !_passord.UseSystemPasswordChar;
        }

        private void _exit_Click(object sender, EventArgs e)
        {
            login log = new login();
            //  this.Close();
            Application.Exit();
        }
    }
}
