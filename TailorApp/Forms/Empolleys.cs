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
    public partial class Empolleys : UserControl
    {
        private SqlConnection con;

        int selectedWorkerId = 0;
        public Empolleys()
        {
            InitializeComponent();
            this.DoubleBuffered = true;

            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");

        }

        //================ VALIDATION =================
        bool IsValidWorker()
        {
            if (string.IsNullOrWhiteSpace(_empname.Text))
            {
                MessageBox.Show("نام الزامی است");
                return false;
            }
            if (!long.TryParse(_empnumber.Text, out _))
            {
                MessageBox.Show("شماره تماس باید عددی باشد");
                return false;
            }
            return true;
        }

        bool IsValidSalary()
        {
            if (_enamecombo.SelectedIndex == -1)
            {
                MessageBox.Show("کارگر انتخاب نشده");
                return false;
            }
            if (!decimal.TryParse(_salary.Text, out _))
            {
                MessageBox.Show("معاش باید عددی باشد");
                return false;
            }
            return true;
        }

        //================ ID =================
        void IncrementId()
        {
            try
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(
                    "SELECT ISNULL(MAX(WorkerId),0)+1 FROM Workers", con);
                _cid.Text = cmd.ExecuteScalar().ToString();
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (ID): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی: " + ex.Message);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        //================ LOAD COMBO =================
        void LoadWorkers()
        {
            try
            {
                SqlDataAdapter da =
                    new SqlDataAdapter("SELECT WorkerId,WorkerName FROM Workers", con);

                DataTable dt = new DataTable();
                da.Fill(dt);

                _enamecombo.DataSource = dt;
                _enamecombo.DisplayMember = "WorkerName";
                _enamecombo.ValueMember = "WorkerId";
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (Load Workers): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی: " + ex.Message);
            }
        }

        //================ GRID =================
        void LoadAllDataToGrid()
        {
            try
            {
                SqlDataAdapter da = new SqlDataAdapter(
                @"SELECT 
                    w.WorkerId AS [آی دی],
                    w.WorkerName AS [نام],
                    w.Phone AS [شماره],
                    w.Address AS [آدرس],
                    s.SalaryAmount AS [معاش],
                    s.AdvanceAmount AS [پیشکی],
                    s.PayDate AS [تاریخ]
                FROM Workers w
                LEFT JOIN SalaryPayments s ON w.WorkerId = s.WorkerId
                ORDER BY s.PayDate DESC", con);

                DataTable dt = new DataTable();
                da.Fill(dt);
                _ClothedataGridView.DataSource = dt;
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (Grid): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی: " + ex.Message);
            }
        }

        //DataGridView CellClick Event

        private void _DgvStyle_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex < 0) return;
                DataGridViewRow row = _ClothedataGridView.Rows[e.RowIndex]; // WorkerId (اصلي ID د Update/Delete لپاره)
                selectedWorkerId = Convert.ToInt32(row.Cells["آی دی"].Value); // TextBoxes
                _cid.Text = row.Cells["آی دی"].Value?.ToString();
                _empname.Text = row.Cells["نام"].Value?.ToString();
                _empnumber.Text = row.Cells["شماره"].Value?.ToString();
                _empaddres.Text = row.Cells["آدرس"].Value?.ToString(); // ComboBox select (Salary لپاره)
                if (_enamecombo.DataSource != null)
                {
                    _enamecombo.SelectedValue = selectedWorkerId;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطا در انتخاب سطر: " + ex.Message);
            }
            buttonEnabledtrue();
        }
        private void _ClothedataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            _DgvStyle_CellContentClick(sender, e);
        }


        //================ INSERT =================
        private void btnRegister_Click(object sender, EventArgs e)
        {
            if (!IsValidWorker()) return;

            try
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(
                    "INSERT INTO Workers (WorkerName,Phone,Address) VALUES (@n,@p,@a)", con);

                cmd.Parameters.AddWithValue("@n", _empname.Text);
                cmd.Parameters.AddWithValue("@p", _empnumber.Text);
                cmd.Parameters.AddWithValue("@a", _empaddres.Text);

                cmd.ExecuteNonQuery();

                MessageBox.Show("کارگر ثبت شد ✅");
                clearFields();
                LoadWorkers();
                LoadAllDataToGrid();
                IncrementId();
                con.Close();
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (Insert): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی: " + ex.Message);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        private void _save_Click(object sender, EventArgs e)
        {
            btnRegister_Click(sender, e);
        }

        //================ UPDATE =================
        private void btnUpdate_Click(object sender, EventArgs e)
        {
            // if (selectedWorkerId == 0 || !IsValidWorker()) return;

            try
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(
                    "UPDATE Workers SET WorkerName=@n,Phone=@p,Address=@a WHERE WorkerId=@id", con);

                cmd.Parameters.AddWithValue("@n", _empname.Text);
                cmd.Parameters.AddWithValue("@p", _empnumber.Text);
                cmd.Parameters.AddWithValue("@a", _empaddres.Text);
                cmd.Parameters.AddWithValue("@id", selectedWorkerId);

                cmd.ExecuteNonQuery();

                MessageBox.Show("اطلاعات ویرایش شد ✅");
                clearFields();
                LoadAllDataToGrid();
                con.Close();
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (Update): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی: " + ex.Message);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        private void _update_Click(object sender, EventArgs e)
        {
            btnUpdate_Click(sender, e);
        }

        //================ DELETE =================
        private void btnDelete_Click(object sender, EventArgs e)
        {
            if (selectedWorkerId == 0)
            {
                MessageBox.Show("مهرباني وکړئ لومړی یو کارګر انتخاب کړئ");
                return;
            }
            DialogResult dr = MessageBox.Show("دا کارګر معاشونه لري.\nکه حذف شي، ټول معاشونه به هم حذف شي.\n\nآیا ادامه ورکول غواړئ؟", "تایید حذف", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dr == DialogResult.No) return; try
            {
                if (con.State != ConnectionState.Open)
                    con.Open();

                // ⿡ Delete Salary Payments (Child Table)
                SqlCommand cmdOrder = new SqlCommand("DELETE FROM Orders WHERE WorkerId = @id", con);
                cmdOrder.Parameters.AddWithValue("@id", selectedWorkerId);
                cmdOrder.ExecuteNonQuery();

                // ⿡ Delete Salary Payments (Child Table)
                SqlCommand cmdSalary = new SqlCommand("DELETE FROM SalaryPayments WHERE WorkerId = @id", con);
                cmdSalary.Parameters.AddWithValue("@id", selectedWorkerId);
                cmdSalary.ExecuteNonQuery();

                // ⿢ Delete Worker (Parent Table)
                SqlCommand cmdWorker = new SqlCommand("DELETE FROM Workers WHERE WorkerId = @id", con);
                cmdWorker.Parameters.AddWithValue("@id", selectedWorkerId);
                cmdWorker.ExecuteNonQuery();
                MessageBox.Show("کارګر او ټول معاشونه حذف شول ✅");
                con.Close();
                // ⿣ Refresh UI
               clearFields();
                clearSalaryFields();
                LoadAllDataToGrid();
                LoadWorkers();
                IncrementId();

            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database Error: " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("General Error: " + ex.Message);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        private void _clrar_Click(object sender, EventArgs e)
        {
            btnDelete_Click(sender, e);
        }


        //================ SALARY =================
        private void btnPay_Click(object sender, EventArgs e)
        {
            if (!IsValidSalary()) return;

            try
            {
                con.Open();
                SqlCommand cmd = new SqlCommand(
                    "INSERT INTO SalaryPayments (WorkerId,SalaryAmount,AdvanceAmount,PayDate) VALUES (@i,@s,@a,@d)", con);

                cmd.Parameters.AddWithValue("@i", _enamecombo.SelectedValue);
                cmd.Parameters.AddWithValue("@s", decimal.Parse(_salary.Text));
                cmd.Parameters.AddWithValue("@a",
                string.IsNullOrWhiteSpace(_beforsalary.Text) ? 0 : decimal.Parse(_beforsalary.Text));
                cmd.Parameters.AddWithValue("@d", _date.Value.Date);

                cmd.ExecuteNonQuery();

                MessageBox.Show("معاش ثبت شد ✅");
               clearSalaryFields();
                LoadAllDataToGrid();

            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (Salary): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی: " + ex.Message);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        private void _receve_Click(object sender, EventArgs e)
        {
            btnPay_Click(sender, e);
        }

        void SearchWorker()
        {
            try
            {
                SqlDataAdapter da = new SqlDataAdapter(@"SELECT w.WorkerId AS [آی دی], w.WorkerName AS [نام], w.Phone AS [شماره], w.Address AS [آدرس], s.SalaryAmount AS [معاش], s.AdvanceAmount AS [پیشکی], s.PayDate AS [تاریخ] FROM Workers w LEFT JOIN SalaryPayments s ON w.WorkerId = s.WorkerId WHERE w.WorkerName LIKE @search OR w.Phone LIKE @search OR CAST(w.WorkerId AS NVARCHAR) LIKE @search ORDER BY s.PayDate DESC", con);
                da.SelectCommand.Parameters.AddWithValue("@search", "%" + _search.Text.Trim() + "%");
                DataTable dt = new DataTable();
                da.Fill(dt);
                _ClothedataGridView.DataSource = dt;
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس (Search): " + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطای عمومی (Search): " + ex.Message);
            }
        }
        private void _search_TextChanged(object sender, EventArgs e)
        {
            SearchWorker();
        }
        //================ CLEAR =================
        void clearFields()
        {
            _empname.Clear();
            _empnumber.Clear();
            _empaddres.Clear();
            selectedWorkerId = 0;
            buttonEnabledfalse();
        }

      

        void clearSalaryFields()
        {
            _salary.Clear();
            _beforsalary.Clear();
            _date.Value = DateTime.Now;
            _enamecombo.SelectedIndex = -1;
            buttonEnabledfalse();
        }
        private void _Clearsfild_Click(object sender, EventArgs e)
        {
            clearFields();
            clearSalaryFields();
        }

        private void buttonEnabledfalse()
        {
            _delete.Enabled = false;
            _update.Enabled = false;
        }
        private void buttonEnabledtrue()
        {
            _delete.Enabled = true;
            _update.Enabled = true;
        }
        public void cleartext()
        {
            _empname.PlaceholderText=string.Empty;
            _empnumber.PlaceholderText = string.Empty;
            _empaddres.PlaceholderText = string.Empty;
            _salary.PlaceholderText = string.Empty;
            _beforsalary.PlaceholderText = string.Empty;
           
        }

        private void Empolleys_Load(object sender, EventArgs e)
        {
            cleartext();
            IncrementId();
            LoadWorkers();
            LoadAllDataToGrid();
            buttonEnabledfalse();
        }

      
    }
}
