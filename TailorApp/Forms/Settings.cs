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

using Microsoft.VisualBasic;
using System.Runtime.ConstrainedExecution;


namespace TailorApp.Forms
{
    public partial class Settings : UserControl
    {
      
        private SqlConnection con;
        int selectedId = 0;
        string currentTable = "";
        private Form acitiveForm;
        public Settings()
        {
            InitializeComponent();
            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
            this.DoubleBuffered = true;
            LoadStyles();

        }

        // whitelist of allowed tables used by this form to avoid SQL injection via currentTable
        private static readonly HashSet<string> AllowedTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "YaqanStyles",
            "KafStyles",
            "AstinStyles",
            "DamanStyles",
            "DarazipatiStyle",
            "ZakhamtptiStyles",
            "SalayStyles",
            "ShaneStyles",
            "DhanAstinStyles",
            "ButtonStyles",
            "FPocketTypeStyles",
            "SPocketTypeStyles",
            "VShaneStyles",
            "VEkhnStyles",
            "VButtonStyles",
            "VPoketStyles",
            // add other known table names here if needed
        };

        private void openChildform(Form childform, object btsender)
        {
            if (childform == null) return;

            // Close and dispose previous active form safely
            if (acitiveForm != null && !acitiveForm.IsDisposed)
            {
                try
                {
                    acitiveForm.Close();
                    acitiveForm.Dispose();
                }
                catch
                {
                    // ignore any disposal errors
                }
                finally
                {
                    acitiveForm = null;
                }
            }

            // ActivaeButton(btsender);
            acitiveForm = childform;
            childform.TopLevel = false;
            childform.FormBorderStyle = FormBorderStyle.None;
            childform.Dock = DockStyle.Fill;

            if (this._ClothedataGridView != null)
            {
                this._ClothedataGridView.Controls.Clear(); // Clear old controls to avoid layout issues
                this._ClothedataGridView.Controls.Add(childform);
                this._ClothedataGridView.Tag = childform;
                childform.BringToFront();
                childform.Show();

                // force panel to refresh layout
                this._ClothedataGridView.Refresh();
            }
            else
            {
                // fallback: just show the child as standalone if panel missing
                childform.Show();
            }
        }
        //===============================================

        private void insertintoekhanstyle()
        {
            if (string.IsNullOrWhiteSpace(_search?.Text)) return;

            try
            {
                //using (var con = new SqlConnection())
                using (var com = new SqlCommand("INSERT INTO [dbo].[Ekhan]([ButtonStylename]) VALUES (@Name)", con))
                {
                    com.Parameters.AddWithValue("@Name", _search.Text);
                    con.Open();
                    com.ExecuteNonQuery();
                    con.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error inserting Ekhan style: " + ex.Message);
            }
        }


        private void Settings_Load(object sender, EventArgs e)
        {
            LoadStyles();
            buttonEnabledfalse();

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
        //Button Events
        private void _ekhan_Click(object sender, EventArgs e)
        {
            currentTable = "YaqanStyles";
            LoadStyles();
        }

        private void _kup_Click(object sender, EventArgs e)
        {
            currentTable = "KafStyles";
            LoadStyles();
        }

        private void _asten_Click(object sender, EventArgs e)
        {
            currentTable = "AstinStyles";
            LoadStyles();
        }

        private void _daman_Click(object sender, EventArgs e)
        {
            currentTable = "DamanStyles";
            LoadStyles();
        }

        private void _darzipaty_Click(object sender, EventArgs e)
        {
            currentTable = "DarazipatiStyle";
            LoadStyles();
        }

        private void _zkhamatepaty_Click(object sender, EventArgs e)
        {
            currentTable = "ZakhamtptiStyles";
            LoadStyles();
        }

        private void _salay_Click(object sender, EventArgs e)
        {
            //openChildform(new StylesForms.Salayistyles(), sender);
            currentTable = "SalayStyles";
            LoadStyles();
        }

        private void _shane_Click(object sender, EventArgs e)
        {
            currentTable = "ShaneStyles";
            LoadStyles();
        }

        private void _danhaten_Click(object sender, EventArgs e)
        {
            currentTable = "DhanAstinStyles";
            LoadStyles();
        }

        private void _jebrow_Click(object sender, EventArgs e)
        {
            currentTable = "FPocketTypeStyles";
            LoadStyles();
        }

        private void _jebbaghal_Click(object sender, EventArgs e)
        {
            currentTable = "SPocketTypeStyles";
            LoadStyles();
        }

        private void _button_Click(object sender, EventArgs e)
        {
            currentTable = "ButtonStyles";
            LoadStyles();
        }

        private void _vekhan_Click(object sender, EventArgs e)
        {
            currentTable = "VEkhnStyles";
            LoadStyles();
        }

        private void _vbutton_Click(object sender, EventArgs e)
        {
            currentTable = "VButtonStyles";
            LoadStyles();
        }

        private void _vjeb_Click(object sender, EventArgs e)
        {
            currentTable = "VPoketStyles";
            LoadStyles();
        }

        private void _vshane_Click(object sender, EventArgs e)
        {
            currentTable = "VShaneStyles";
            LoadStyles();
        }
        //Button Events

        //-------------------------------------------
        //=========================================
        //General Load Method

        private bool IsValidTableName(string table)
        {
            return !string.IsNullOrWhiteSpace(table) && AllowedTables.Contains(table);
        }

        public void LoadStyles()
        {
            if (!IsValidTableName(currentTable)) return;

            try
            {
                using (var da = new SqlDataAdapter(
                    $"SELECT Id, Name FROM {currentTable}", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _ClothedataGridView.DataSource = dt;

                    // =========================
                    // 🔹 Header Names (دري)
                    // =========================
                    _ClothedataGridView.Columns["Id"].HeaderText = "شماره";
                    _ClothedataGridView.Columns["Name"].HeaderText = "نام ستایل";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ خطا در بارگذاری ستایل‌ها:\n" + ex.Message);
            }
        }

        // DataGridView Click Event
        //Select Row from DataGridView

        private void dgvWorkers_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            var row = _ClothedataGridView.Rows[e.RowIndex];

            object GetValue(params string[] possibleNames)
            {
                // check column names on the grid first
                foreach (var name in possibleNames)
                {
                    if (string.IsNullOrEmpty(name)) continue;
                    if (_ClothedataGridView.Columns.Contains(name))
                    {
                        var v = row.Cells[name].Value;
                        if (v != null && v != DBNull.Value) return v;
                    }
                }

                // fallback to DataRowView if bound
                if (row.DataBoundItem is DataRowView drv)
                {
                    foreach (var name in possibleNames)
                    {
                        if (drv.Row.Table.Columns.Contains(name))
                        {
                            var v = drv.Row[name];
                            if (v != null && v != DBNull.Value) return v;
                        }
                    }
                }

                // final fallback to first cell value
                if (row.Cells.Count > 0)
                {
                    var v = row.Cells[0].Value;
                    if (v != null && v != DBNull.Value) return v;
                }

                return null;
            }

            var idVal = GetValue("Id", "Id", "اي ډي", "ID");
            if (idVal != null && int.TryParse(Convert.ToString(idVal), out int id))
                selectedId = id;
            else
                selectedId = 0;

            var nameVal = GetValue("Name", "نوم");
            _search.Text = nameVal?.ToString() ?? string.Empty;

            //var phoneVal = GetValue("Phone", "شمېره");
            //_empphone.Text = phoneVal?.ToString() ?? string.Empty;

            //var addressVal = GetValue("Address", "ادرس");
            //_empaddress.Text = addressVal?.ToString() ?? string.Empty;
        }

        private void _ClothedataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            dgvWorkers_CellClick(sender, e);
            buttonEnabledtrue();
        }

        //Insert Code

        private void btnInsert_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_search?.Text) || !IsValidTableName(currentTable))
                return;

            try
            {
                //using (var con = new SqlConnection())
                using (var cmd = new SqlCommand($"INSERT INTO {currentTable} (Name) VALUES (@Name)", con))
                {
                    cmd.Parameters.AddWithValue("@Name", _search.Text);
                    con.Open();
                    cmd.ExecuteNonQuery();
                    MessageBox.Show("ستایل ثبت شد ✅");
                    con.Close();
                }

                LoadStyles();
               ClearFields();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Insert failed: " + ex.Message);
            }
        }

        private void _addstyle_Click(object sender, EventArgs e)
        {
            btnInsert_Click(sender, e);
        }

        //Update Code

        private void btnUpdate_Click(object sender, EventArgs e)
        {
            if (selectedId == 0 || !IsValidTableName(currentTable))
                return;

            try
            {
                //using (var con = new SqlConnection())
                using (var cmd = new SqlCommand($"UPDATE {currentTable} SET Name=@Name WHERE Id=@Id", con))
                {
                    cmd.Parameters.AddWithValue("@Name", _search.Text);
                    cmd.Parameters.AddWithValue("@Id", selectedId);
                    con.Open();
                    cmd.ExecuteNonQuery();
                    MessageBox.Show("شد Update معلومات ✅");
                    LoadStyles();
                    con.Close();
                }

                LoadStyles();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Update failed: " + ex.Message);
            }
             ClearFields();
        }
        private void _update_Click(object sender, EventArgs e)
        {
            btnUpdate_Click(sender, e);
        }

        //Delete Code

        private void btnDelete_Click(object sender, EventArgs e)
        {
            if (selectedId == 0 || !IsValidTableName(currentTable))
                return;

            try
            {
                // using (var con = new SqlConnection())
                using (var cmd = new SqlCommand($"DELETE FROM {currentTable} WHERE Id=@Id", con))
                {
                    cmd.Parameters.AddWithValue("@Id", selectedId);
                    con.Open();
                    cmd.ExecuteNonQuery();
                    con.Close();
                }

                LoadStyles();
                ClearFields();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Delete failed: " + ex.Message);
            }
        }

        private void _delete_Click(object sender, EventArgs e)
        {
            btnDelete_Click(sender, e); 
        }

        //ValidationConstraints 
        bool IsValidWorker()
        {
            if (string.IsNullOrWhiteSpace(_search.Text))
            {
                MessageBox.Show("نام باید باشد");
                _search.Focus();
                return false;
            }
            //if (string.IsNullOrWhiteSpace(_empphone.Text))
            //{
            //    MessageBox.Show("شماره مه خالي کوه");
            //    _empphone.Focus();
            //    return false;
            //}
            //if (!long.TryParse(_empphone.Text, out _))
            //{
            //    MessageBox.Show("شماره باید عددي وي");
            //    return false;
            //}
            return true;
        }

        void ClearFields()
        {
            _search.Text = "";
            selectedId = 0;
        }


    }
}
