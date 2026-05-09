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
using System.Xml.Linq;

namespace TailorApp.Forms
{
    public partial class Stock : UserControl
    {
        private SqlConnection con;
        public Stock()
        {
            InitializeComponent();
            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
        }

        private void incrimentId()
        {
            try
            {
                if (con.State != ConnectionState.Open)
                    con.Open();

                using (SqlCommand com = con.CreateCommand())
                {
                    // qualify table with dbo to avoid schema resolution issues
                    com.CommandText = "SELECT ISNULL(MAX(ClothItemID),0)+1 FROM dbo.ClothItems";
                    object scalar = com.ExecuteScalar();
                    int WorkerId = Convert.ToInt32(scalar ?? 0);
                    _itemid.Text = WorkerId.ToString();
                }
            }
            catch (SqlException ex)
            {
                // Show a helpful message so the developer/user knows what's wrong
                MessageBox.Show("Database error while getting next CustomerID:\n" + ex.Message + "\nPlease verify the 'ClothItems' table exists in the TailorsDBs database and the connection string is correct.", "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        //-------------------------------------
        //AUTO CALCULATION(مجموعه مصرف)

        private void CalculateTotalCost()
        {
            if (decimal.TryParse(_totalMeters.Text, out decimal meters)
                && decimal.TryParse(_costofonemeter.Text, out decimal price)
                && decimal.TryParse(_numberoftan.Text, out decimal numberoftan)
                && decimal.TryParse(_metersoftan.Text, out decimal metersoftan)
                )
            {
                _Totalcost.Text = (meters * price).ToString();
                _totalMeters.Text = (numberoftan * metersoftan).ToString();
            }
        }
        private void CalculateTotalmeters()
        {
            if (
                decimal.TryParse(_numberoftan.Text, out decimal numberoftan)
                && decimal.TryParse(_metersoftan.Text, out decimal metersoftan)
                )
            {

                _totalMeters.Text = (numberoftan * metersoftan).ToString();
            }
        }

        // VALIDATION

        private bool ValidateInputs()
        {
            if (string.IsNullOrWhiteSpace(_itemname.Text))
            {
                MessageBox.Show("نام جنس ضروری است");
                return false;
            }
            if (!decimal.TryParse(_totalMeters.Text, out _))
            {
                MessageBox.Show("مجموعه مترها درست نیست");
                return false;
            }
            if (!decimal.TryParse(_costofonemeter.Text, out _))
            {
                MessageBox.Show("قیمت یک متر درست نیست");
                return false;
            }
            return true;
        }
        // INSERT(ثبت)

        private void btnSave_Click(object sender, EventArgs e)
        {
            if (!ValidateInputs())
                return;
            try
            {
                SqlCommand cmd = new SqlCommand(@"INSERT INTO ClothItems (ItemCode,ItemName,ItemColor,RollMeters,TotalMeters,BuyPricePerMeter,TotalCost,CreatedDate) VALUES (@c,@n,@color,@roll,@tm,@price,@total,@d)", con);
                cmd.Parameters.AddWithValue("@c", _numberoftan.Text);
                cmd.Parameters.AddWithValue("@n", _itemname.Text);
                cmd.Parameters.AddWithValue("@color", _itemcolor.Text);
              //  cmd.Parameters.AddWithValue("@roll", _metersoftan.Text);
              //  cmd.Parameters.AddWithValue("@tm", _totalMeters.Text);
              //  cmd.Parameters.AddWithValue("@price", _costofonemeter.Text);
              //  cmd.Parameters.AddWithValue("@total", _Totalcost.Text);
                cmd.Parameters.AddWithValue("@d", _date.Value);

                cmd.Parameters.AddWithValue("@roll", decimal.Parse(_metersoftan.Text));
                cmd.Parameters.AddWithValue("@tm", decimal.Parse(_totalMeters.Text));
                cmd.Parameters.AddWithValue("@price", decimal.Parse(_costofonemeter.Text));
                cmd.Parameters.AddWithValue("@total", decimal.Parse(_Totalcost.Text));

                con.Open(); cmd.ExecuteNonQuery();
                MessageBox.Show("جنس ثبت شد ✔");
                LoadGrid();
                ClearFields();
                incrimentId();
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطا:\n" + ex.Message);
            }
            finally
            {
                con.Close();
            }
        }
        private void _save_Click(object sender, EventArgs e)
        {
            btnSave_Click(sender, e);
        }
        //LOAD DATA GRID

        private void LoadGrid()
        {
            SqlDataAdapter da = new SqlDataAdapter(@"SELECT ClothItemID AS ایدی, ItemCode AS [نمبر تان], ItemName AS [نام جنس], ItemColor AS [رنگ جنس], RollMeters AS [مترهای یک تان], TotalMeters AS [مجموعه مترها], BuyPricePerMeter AS [قیمت یک متر], TotalCost AS [مجموعه مصرف], CreatedDate AS تاریخ FROM ClothItems", con);
            DataTable dt = new DataTable(); da.Fill(dt);
            _DgvStyles.DataSource = dt;
        }

        // TEXTBOX(SELECT)

        int itemId = 0;
        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {

            if (e.RowIndex < 0)
                return;
            try
            {
                DataGridViewRow r = _DgvStyles.Rows[e.RowIndex];

                // Safely read values from cells, guarding against DBNull
                object idVal = r.Cells["ایدی"].Value;
                itemId = (idVal == null || idVal == DBNull.Value) ? 0 : Convert.ToInt32(idVal);

                object numVal = r.Cells["نمبر تان"].Value;
                _numberoftan.Text = (numVal == null || numVal == DBNull.Value) ? string.Empty : numVal.ToString();

                object nameVal = r.Cells["نام جنس"].Value;
                _itemname.Text = (nameVal == null || nameVal == DBNull.Value) ? string.Empty : nameVal.ToString();

                object colorVal = r.Cells["رنگ جنس"].Value;
                _itemcolor.Text = (colorVal == null || colorVal == DBNull.Value) ? string.Empty : colorVal.ToString();

                object rollVal = r.Cells["مترهای یک تان"].Value;
                _metersoftan.Text = (rollVal == null || rollVal == DBNull.Value) ? string.Empty : rollVal.ToString();

                object totalMetersVal = r.Cells["مجموعه مترها"].Value;
                _totalMeters.Text = (totalMetersVal == null || totalMetersVal == DBNull.Value) ? string.Empty : totalMetersVal.ToString();

                object priceVal = r.Cells["قیمت یک متر"].Value;
                _costofonemeter.Text = (priceVal == null || priceVal == DBNull.Value) ? string.Empty : priceVal.ToString();

                object totalCostVal = r.Cells["مجموعه مصرف"].Value;
                _Totalcost.Text = (totalCostVal == null || totalCostVal == DBNull.Value) ? string.Empty : totalCostVal.ToString();

                // Date handling: if DBNull or null, set to Today (other forms in project use DateTime.Now as default)
                object dateVal = r.Cells["تاریخ"].Value;
                if (dateVal == null || dateVal == DBNull.Value)
                {
                    _date.Value = DateTime.Now;
                }
                else
                {
                    // Convert safely
                    _date.Value = Convert.ToDateTime(dateVal);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Row select Error: " + ex.Message);
            }
            buttonEnabledtrue();
        }
        private void _DgvStyles_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            dataGridView1_CellClick(sender, e);
        }


        // SEARCH(TextChanged)

        private void txtSearch_TextChanged(object sender, EventArgs e)
        {
            SqlDataAdapter da = new SqlDataAdapter(@"
                SELECT ClothItemID AS ایدی,
                       ItemCode AS [نمبر تان],
                       ItemName AS [نام جنس],
                       ItemColor AS [رنگ جنس],
                       RollMeters AS [مترهای یک تان],
                       TotalMeters AS [مجموعه مترها],
                       BuyPricePerMeter AS [قیمت یک متر],
                       TotalCost AS [مجموعه مصرف],
                       CreatedDate AS تاریخ
                FROM ClothItems
                WHERE ItemName LIKE @s OR ItemCode LIKE @s
            ", con);
            da.SelectCommand.Parameters.AddWithValue("@s", "%" + _search.Text + "%");
            DataTable dt = new DataTable();
            da.Fill(dt);
            _DgvStyles.DataSource = dt;
        }
        private void _search_TextChanged(object sender, EventArgs e)
        {
            txtSearch_TextChanged(sender, e);
        }


        //UPDATE(تغییرات)

        private void btnUpdate_Click(object sender, EventArgs e)
        {
            if (itemId == 0)
                return;
            try
            {
                SqlCommand cmd = new SqlCommand(@"UPDATE ClothItems SET ItemCode=@c, ItemName=@n, ItemColor=@color, RollMeters=@roll, TotalMeters=@tm, BuyPricePerMeter=@price, TotalCost=@total, CreatedDate=@d WHERE ClothItemID=@id", con);
                cmd.Parameters.AddWithValue("@id", itemId);
                cmd.Parameters.AddWithValue("@c", _numberoftan.Text);
                cmd.Parameters.AddWithValue("@n", _itemname.Text);

                cmd.Parameters.AddWithValue("@color", _itemcolor.Text);
                //cmd.Parameters.AddWithValue("@roll", _metersoftan.Text);
                //cmd.Parameters.AddWithValue("@tm", _totalMeters.Text);
                //cmd.Parameters.AddWithValue("@price", _costofonemeter.Text);

                cmd.Parameters.AddWithValue("@roll", decimal.Parse(_metersoftan.Text));
                cmd.Parameters.AddWithValue("@tm", decimal.Parse(_totalMeters.Text));
                cmd.Parameters.AddWithValue("@price", decimal.Parse(_costofonemeter.Text));
                cmd.Parameters.AddWithValue("@total", decimal.Parse(_Totalcost.Text));

               // cmd.Parameters.AddWithValue("@total", _Totalcost.Text);
                cmd.Parameters.AddWithValue("@d", _date.Value); con.Open();
                cmd.ExecuteNonQuery();
                MessageBox.Show("تغییرات ثبت شد ✔");
                LoadGrid();
                ClearFields();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            finally
            {
                con.Close();
            }
        }
        private void _update_Click(object sender, EventArgs e)
        {
            btnUpdate_Click(sender, e);
        }

        // DELETE(حذف)

        private void btnDelete_Click(object sender, EventArgs e)
        {
            if (itemId == 0)
                return;
            if (MessageBox.Show("آیا حذف شود؟", "تائید", MessageBoxButtons.YesNo) != DialogResult.Yes)
                return;

            try
            {
                if (con.State != ConnectionState.Open)
                    con.Open();

                // Check for dependent rows in Sales
                using (SqlCommand checkCmd = new SqlCommand("SELECT COUNT(1) FROM dbo.Sales WHERE ItemID=@id", con))
                {
                    checkCmd.Parameters.AddWithValue("@id", itemId);
                    int relatedCount = Convert.ToInt32(checkCmd.ExecuteScalar() ?? 0);
                    if (relatedCount > 0)
                    {
                        // Offer user a choice: cancel or delete related sales as well
                        var msg = $"این جنس در {relatedCount} فاکتور فروش استفاده شده است. مایل به حذف آنها همراه با این جنس هستید؟";
                        var dlg = MessageBox.Show(msg, "رکوردهای وابسته یافت شد", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);
                        if (dlg == DialogResult.Cancel)
                            return;
                        if (dlg == DialogResult.Yes)
                        {
                            // Delete dependent sales first inside a transaction
                            using (SqlTransaction tr = con.BeginTransaction())
                            {
                                try
                                {
                                    using (SqlCommand delSales = new SqlCommand("DELETE FROM dbo.Sales WHERE ItemID=@id", con, tr))
                                    {
                                        delSales.Parameters.AddWithValue("@id", itemId);
                                        delSales.ExecuteNonQuery();
                                    }

                                    using (SqlCommand delItem = new SqlCommand("DELETE FROM dbo.ClothItems WHERE ClothItemID=@id", con, tr))
                                    {
                                        delItem.Parameters.AddWithValue("@id", itemId);
                                        int rows = delItem.ExecuteNonQuery();
                                        if (rows == 0)
                                            throw new InvalidOperationException("رکورد برای حذف پیدا نشد.");
                                    }

                                    tr.Commit();
                                    MessageBox.Show("حذف همراه با رکوردهای فروش انجام شد.", "حذف موفق", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                                catch
                                {
                                    tr.Rollback();
                                    throw;
                                }
                            }
                        }
                        else
                        {
                            // User chose No: don't delete sales and don't delete item
                            MessageBox.Show("برای حذف این جنس ابتدا رکوردهای فروش مرتبط را حذف یا ویرایش کنید.", "حذف متوقف شد", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                    }
                    else
                    {
                        // No related sales — safe to delete
                        using (SqlCommand cmd = new SqlCommand("DELETE FROM dbo.ClothItems WHERE ClothItemID=@id", con))
                        {
                            cmd.Parameters.AddWithValue("@id", itemId);
                            int rows = cmd.ExecuteNonQuery();
                            if (rows > 0)
                            {
                                MessageBox.Show("حذف انجام شد ✔");
                            }
                            else
                            {
                                MessageBox.Show("رکوردی برای حذف پیدا نشد.");
                            }
                        }
                    }
                }

                LoadGrid();
                ClearFields();
            }
            catch (SqlException ex)
            {
                MessageBox.Show("خطای دیتابیس:\n" + ex.Message);
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطا:\n" + ex.Message);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        private void _delete_Click(object sender, EventArgs e)
        {
            btnDelete_Click(sender, e);
        }

        //CLEAR

        private void ClearFields()
        {
            _itemname.Clear();
            _itemid.Clear();
            _itemcolor.Clear();
            _costofonemeter.Clear();
            _Totalcost.Clear();
            _totalMeters.Clear();
            _numberoftan.Clear();
            _costofonemeter.Clear();
            _metersoftan.Clear();
            // _costofOnetan.Clear();

            itemId = 0;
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


        private void textBox5_TextChanged(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }
        private void crealrtext()
        {
            _numberoftan.PlaceholderText = string.Empty;

            _itemname.PlaceholderText = string.Empty;
            _itemid.PlaceholderText = string.Empty;
            _itemcolor.PlaceholderText = string.Empty;
            _costofonemeter.PlaceholderText = string.Empty;
            _Totalcost.PlaceholderText = string.Empty;  
            _totalMeters.PlaceholderText = string.Empty;
            _numberoftan.PlaceholderText = string.Empty ;
            _costofonemeter.PlaceholderText = string.Empty;
            _metersoftan.PlaceholderText = string.Empty;
        }

        private void Stock_Load(object sender, EventArgs e)
        {
            _DgvStyles.ColumnHeadersDefaultCellStyle.Font =
                           new Font("Segoe UI", 10, FontStyle.Bold);
            LoadGrid();
            incrimentId();
            buttonEnabledfalse();
          
            crealrtext();
        }

        private void _totalMeters_Click(object sender, EventArgs e)
        {
           // CalculateTotalCost();
        }

        private void _costofonemeter_Click(object sender, EventArgs e)
        {
           // CalculateTotalCost();
        }

        private void _numberoftan_Click(object sender, EventArgs e)
        {
           
        }

        private void _metersoftan_Click(object sender, EventArgs e)
        {
         
        }

        private void clears_Click(object sender, EventArgs e)
        {
            ClearFields();
        }

        private void _numberoftan_TextChanged(object sender, EventArgs e)
        {
            CalculateTotalmeters();
        }

        private void _metersoftan_TextChanged(object sender, EventArgs e)
        {
            CalculateTotalmeters();
        }

        private void _totalMeters_TextChanged(object sender, EventArgs e)
        {
            CalculateTotalCost();
        }

        private void _costofonemeter_TabStopChanged(object sender, EventArgs e)
        {
            //CalculateTotalCost();
        }

        private void _costofonemeter_TextChanged(object sender, EventArgs e)
        {
            CalculateTotalCost();
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void _search_Click(object sender, EventArgs e)
        {

        }
    }
}
