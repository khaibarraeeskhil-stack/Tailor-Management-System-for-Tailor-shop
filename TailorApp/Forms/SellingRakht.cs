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
    public partial class SellingRakht : UserControl
    {
        // before the form is constructed. Initialize in the constructor.
        private SqlConnection con;
        public SellingRakht()
        {
            InitializeComponent();

            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
        }

        private void incrimentId()
        {
            try
            {
                con.Open();
                SqlCommand com = new SqlCommand("SELECT ISNULL(MAX(CustomerID),0)+1 FROM dbo.CustomersForcloth", con);
                _cid.Text = com.ExecuteScalar().ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show("ID خطا:\n" + ex.Message);
            }
            finally
            {
                con.Close();
            }
        }


        // =====================================
        // ✅ LOAD ITEMS INTO COMBOBOX
        // =====================================

        // د ګودام ټول موجود اجناس ComboBox ته لود کوي
        private void LoadItems()
        {
            try
            {
                SqlDataAdapter da = new SqlDataAdapter(@"
            SELECT 
                ClothItemID,
                ItemName + N' - ' + ItemColor AS DisplayName
            FROM ClothItems
            WHERE TotalMeters > 0
        ", con);

                DataTable dt = new DataTable();
                da.Fill(dt);

                _Itemsname.DataSource = dt;
                _Itemsname.DisplayMember = "DisplayName"; // مثال: کتان - سور
                _Itemsname.ValueMember = "ClothItemID";       // اصلي ID
                _Itemsname.SelectedIndex = -1;
                con.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطا در لود اجناس:\n" + ex.Message);
            }
            con.Close();
        }
        // =====================================
        // ✅ ITEM SELECT → PRICE + STOCK
        // =====================================
        // د ComboBox انتخاب بدلون
        private void _Itemsnames_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_Itemsname.SelectedValue == null || _Itemsname.SelectedValue is DataRowView)
                return;

            try
            {
                using (SqlConnection connection = new SqlConnection(con.ConnectionString))
                {
                    connection.Open();

                    using (SqlCommand cmd = new SqlCommand(@"
                SELECT BuyPricePerMeter, TotalMeters
                FROM ClothItems
                WHERE ClothItemID = @id
            ", connection))
                    {
                        cmd.Parameters.Add("@id", SqlDbType.Int)
                                      .Value = Convert.ToInt32(_Itemsname.SelectedValue);

                        using (SqlDataReader dr = cmd.ExecuteReader())
                        {
                            if (dr.Read())
                            {
                                _itemCost.Text = dr["BuyPricePerMeter"].ToString();
                                _totalclothes.Text = dr["TotalMeters"].ToString();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("خطا در دریافت معلومات جنس:\n" + ex.Message);
            }
        }

        // =====================================
        // ✅ VALIDATION
        // =====================================
        private bool ValidateInputs()
        {
            if (string.IsNullOrWhiteSpace(_cid.Text))
            {
                MessageBox.Show("❌  نام مشتري ضروری است ");
                return false;
            }

            if (_Itemsname.SelectedIndex == -1)
            {
                MessageBox.Show("❌جنس انتخاب کن ");
                return false;
            }

            if (!decimal.TryParse(_Meters.Text, out decimal meters) || meters <= 0)
            {
                MessageBox.Show("❌اندازه متر ناسم است");
                return false;
            }

            if (!decimal.TryParse(_Saleprice.Text, out decimal price) || price <= 0)
            {
                MessageBox.Show("❌  قيمت پروش ناسم است ");
                return false;
            }

            if (!decimal.TryParse(_paied.Text, out decimal paid) || paid < 0)
            {
                MessageBox.Show("❌ پداخت ناسم است ");
                return false;
            }

            if (paid > Convert.ToDecimal(_total.Text))
            {
                MessageBox.Show("❌ پرداخت از جمله  زيات است");
                return false;
            }

            return true;
        }

        // =====================================
        // ✅ CHECK STOCK
        // =====================================
        private bool CheckStock(int itemId, decimal meters)
        {
            try
            {
                SqlCommand cmd = new SqlCommand(
                    "SELECT TotalMeters FROM ClothItems WHERE ClothItemID=@id", con);
                cmd.Parameters.AddWithValue("@id", itemId);

                con.Open();
                object result = cmd.ExecuteScalar();
                decimal available = Convert.ToDecimal(result);

                _totalclothes.Text = available.ToString();

                if (meters > available)
                {
                    MessageBox.Show($"❌سټاک کافي نیست \nموجوده متر: {available}");
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌  سټاک خطا:\n" + ex.Message);
                return false;
            }
            finally
            {
                con.Close();
            }
        }
        // =====================================
        // ✅ INSERT CUSTOMER (WITH TRANSACTION)
        // =====================================
        private int InsertCustomer(SqlTransaction tran)
        {
            SqlCommand cmd = new SqlCommand(
                @"INSERT INTO CustomersForcloth (Name,Address,Phone)
                  VALUES (@n,@a,@p);
                  SELECT SCOPE_IDENTITY()", con, tran);

            cmd.Parameters.AddWithValue("@n", _cname.Text);
            cmd.Parameters.AddWithValue("@a", _caddres.Text);
            cmd.Parameters.AddWithValue("@p", _cnumber.Text);

            return Convert.ToInt32(cmd.ExecuteScalar());
        }

        // =====================================
        // ✅ SAVE SALE (TRANSACTION SAFE)
        // =====================================

        // د خرڅ ثبت کول + د ګودام څخه متر کمول

        private void SaveSales()
        {
            if (!ValidateInputs()) return; SqlTransaction tran = null; try
            {
                con.Open();
                tran = con.BeginTransaction();
                // 1️⃣ Insert Customer
                SqlCommand custCmd = new SqlCommand(@" INSERT INTO CustomersForcloth (Name, Address, Phone) VALUES (@n, @a, @p); SELECT SCOPE_IDENTITY(); ", con, tran);
                custCmd.Parameters.AddWithValue("@n", _cname.Text);
                custCmd.Parameters.AddWithValue("@a", _caddres.Text);
                custCmd.Parameters.AddWithValue("@p", _cnumber.Text);
                int customerId = Convert.ToInt32(custCmd.ExecuteScalar());
                // 2️⃣ Check Stock
                SqlCommand stockCheck = new SqlCommand("SELECT TotalMeters FROM ClothItems WHERE ClothItemID=@id", con, tran);
                stockCheck.Parameters.AddWithValue("@id", _Itemsname.SelectedValue);
                decimal available = Convert.ToDecimal(stockCheck.ExecuteScalar());
                decimal sellMeters = Convert.ToDecimal(_Meters.Text);
                if (sellMeters > available)
                {
                    tran.Rollback();
                    MessageBox.Show("❌ سټاک کافي نشته");
                    return;
                }
                // 3️⃣ Insert Sale (✔ FK SAFE)
                SqlCommand saleCmd = new SqlCommand(@" INSERT INTO Sales (CustomerID, ItemID, Meters, PricePerMeter, TotalAmount, PaidAmount, RemainingAmount, SaleDate) VALUES (@c,@i,@m,@p,@t,@paid,@r,@d) ", con, tran);
                saleCmd.Parameters.AddWithValue("@c", customerId);
                saleCmd.Parameters.AddWithValue("@i", _Itemsname.SelectedValue);
                saleCmd.Parameters.AddWithValue("@m", sellMeters);
                saleCmd.Parameters.AddWithValue("@p", Convert.ToDecimal(_Saleprice.Text));
                saleCmd.Parameters.AddWithValue("@t", Convert.ToDecimal(_total.Text));
                saleCmd.Parameters.AddWithValue("@paid", Convert.ToDecimal(_paied.Text));
                saleCmd.Parameters.AddWithValue("@r", Convert.ToDecimal(_unpaid.Text));
                saleCmd.Parameters.AddWithValue("@d", DateTime.Now);
                saleCmd.ExecuteNonQuery();
                // 4️⃣ Update Stock
                SqlCommand updateStock = new SqlCommand(@" UPDATE ClothItems SET TotalMeters = TotalMeters - @m WHERE ClothItemID=@id ", con, tran);
                updateStock.Parameters.AddWithValue("@m", sellMeters);
                updateStock.Parameters.AddWithValue("@id", _Itemsname.SelectedValue);
                updateStock.ExecuteNonQuery();
                tran.Commit();
                MessageBox.Show("✅ خرڅ په بریالیتوب سره ثبت شو");
                con.Close();
                LoadGrid();
                ClearFields();
                incrimentId();
            }
            catch (Exception ex)
            {
                tran?.Rollback();
                MessageBox.Show("❌ Save خطا:\n" + ex.Message);
            }
            finally
            {
                con.Close();
            }
        }

        private void Save_Click(object sender, EventArgs e)
        {
            SaveSales();
        }
     

        // =====================================
        // ✅ LOAD GRID
        // =====================================

        // د خرڅ ټول معلومات Grid ته لود کوي
        private void LoadGrid()
        {
            using (SqlDataAdapter da = new SqlDataAdapter(@"
                SELECT s.SaleID AS نمبر,
                       c.Name AS مشتري,
                       c.Phone AS تيليفون,
                       i.ItemName AS جنس_نام,
                       i.ItemColor AS رنګ,
                       s.Meters AS متر,
                       s.PricePerMeter AS قيمت,
                       s.TotalAmount AS مجموعه,
                       s.PaidAmount AS پرداخت,
                       s.RemainingAmount AS باقي,
                       s.SaleDate AS تاريخ
                FROM Sales s
                INNER JOIN CustomersForcloth c ON s.CustomerID = c.CustomerID
                INNER JOIN ClothItems i ON s.ItemID = i.ClothItemID
                ORDER BY s.SaleID DESC", con))
            {
                DataTable dt = new DataTable();
                da.Fill(dt);
                _ClothedataGridView.DataSource = dt;
            }
        }

        // SELECT ROW → FIELDS(Edit لپاره)


        int selectedSaleId = 0;
        private void _ClothedataGridView_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = _ClothedataGridView.Rows[e.RowIndex];

                _cname.Text = row.Cells["مشتري"].Value.ToString();
                _cnumber.Text = row.Cells["تيليفون"].Value.ToString();
                _Meters.Text = row.Cells["متر"].Value.ToString();
                _Saleprice.Text = row.Cells["قيمت"].Value.ToString();
                _total.Text = row.Cells["مجموعه"].Value.ToString();
                _paied.Text = row.Cells["پرداخت"].Value.ToString();
                _unpaid.Text = row.Cells["باقي"].Value.ToString();

                // ComboBox set کول
                _Itemsname.Text = row.Cells["جنس_نام"].Value.ToString();
            }
            buttonEnabledtrue();
        }

        private void _ClothedataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            _ClothedataGridView_CellClick(sender, e);
        }

        //UPDATE(Transaction Safe)
        private void UpdateSale()
        {
            if (_ClothedataGridView.CurrentRow == null || _Itemsname.SelectedValue == null)
            {
                MessageBox.Show("❌ مهرباني وکړئ ریکارډ انتخاب کړئ");
                return;
            }

            SqlTransaction tran = null;

            try
            {
                con.Open();
                tran = con.BeginTransaction();

                int saleId = Convert.ToInt32(_ClothedataGridView.CurrentRow.Cells["نمبر"].Value);

                // 🔹 Get Old Data
                SqlCommand getIds = new SqlCommand(
                    "SELECT CustomerID, Meters, ItemID FROM Sales WHERE SaleID=@id",
                    con, tran);

                getIds.Parameters.Add("@id", SqlDbType.Int).Value = saleId;

                SqlDataReader dr = getIds.ExecuteReader();

                if (!dr.Read())
                {
                    dr.Close();
                    tran.Rollback();
                    return;
                }

                int customerId = Convert.ToInt32(dr["CustomerID"]);
                decimal oldMeters = Convert.ToDecimal(dr["Meters"]);
                int oldItemId = Convert.ToInt32(dr["ItemID"]);
                dr.Close();

                decimal newMeters = Convert.ToDecimal(_Meters.Text);
                int newItemId = Convert.ToInt32(_Itemsname.SelectedValue);

                // 🔹 Update Customer
                SqlCommand custUpdate = new SqlCommand(@"
            UPDATE CustomersForcloth
            SET Name=@n, Address=@a, Phone=@p
            WHERE CustomerID=@cid", con, tran);

                custUpdate.Parameters.Add("@n", SqlDbType.NVarChar).Value = _cname.Text;
                custUpdate.Parameters.Add("@a", SqlDbType.NVarChar).Value = _caddres.Text;
                custUpdate.Parameters.Add("@p", SqlDbType.NVarChar).Value = _cnumber.Text;
                custUpdate.Parameters.Add("@cid", SqlDbType.Int).Value = customerId;

                custUpdate.ExecuteNonQuery();

                // 🔹 Restore Old Stock
                SqlCommand restoreStock = new SqlCommand(
                    "UPDATE ClothItems SET TotalMeters = TotalMeters + @m WHERE ClothItemID=@id",
                    con, tran);

                restoreStock.Parameters.Add("@m", SqlDbType.Decimal).Value = oldMeters;
                restoreStock.Parameters.Add("@id", SqlDbType.Int).Value = oldItemId;
                restoreStock.ExecuteNonQuery();

                // 🔹 Deduct New Stock
                SqlCommand deductStock = new SqlCommand(
                    "UPDATE ClothItems SET TotalMeters = TotalMeters - @m WHERE ClothItemID=@id",
                    con, tran);

                deductStock.Parameters.Add("@m", SqlDbType.Decimal).Value = newMeters;
                deductStock.Parameters.Add("@id", SqlDbType.Int).Value = newItemId;
                deductStock.ExecuteNonQuery();

                // 🔹 Update Sale
                SqlCommand updateSale = new SqlCommand(@"
            UPDATE Sales SET
                ItemID=@item,
                Meters=@m,
                PricePerMeter=@p,
                TotalAmount=@t,
                PaidAmount=@paid,
                RemainingAmount=@r
            WHERE SaleID=@id", con, tran);

                updateSale.Parameters.Add("@item", SqlDbType.Int).Value = newItemId;
                updateSale.Parameters.Add("@m", SqlDbType.Decimal).Value = newMeters;
                updateSale.Parameters.Add("@p", SqlDbType.Decimal).Value = Convert.ToDecimal(_Saleprice.Text);
                updateSale.Parameters.Add("@t", SqlDbType.Decimal).Value = Convert.ToDecimal(_total.Text);
                updateSale.Parameters.Add("@paid", SqlDbType.Decimal).Value = Convert.ToDecimal(_paied.Text);
                updateSale.Parameters.Add("@r", SqlDbType.Decimal).Value = Convert.ToDecimal(_unpaid.Text);
                updateSale.Parameters.Add("@id", SqlDbType.Int).Value = saleId;

                updateSale.ExecuteNonQuery();

                tran.Commit();

                MessageBox.Show("✅ Sale او مشتری اصلاح شول");
                LoadGrid();
                ClearFields();
            }
            catch (Exception ex)
            {
                tran?.Rollback();
                MessageBox.Show("❌ Update خطا:\n" + ex.Message);
            }
            finally
            {
                con.Close();
            }
        }
        private void _update_Click_1(object sender, EventArgs e)
        {
            UpdateSale();
        }
        //DELETE(Stock هم واپس کېږي ✔)

        private void DeleteSale()
        {
            if (_ClothedataGridView.CurrentRow == null)
                return;

            SqlTransaction tran = null;

            try
            {
                con.Open();
                tran = con.BeginTransaction();

                int saleId = Convert.ToInt32(_ClothedataGridView.CurrentRow.Cells["نمبر"].Value);

                SqlCommand getCmd = new SqlCommand(
                    "SELECT CustomerID, Meters, ItemID FROM Sales WHERE SaleID=@id",
                    con, tran);

                getCmd.Parameters.Add("@id", SqlDbType.Int).Value = saleId;

                SqlDataReader dr = getCmd.ExecuteReader();

                if (!dr.Read())
                {
                    dr.Close();
                    tran.Rollback();
                    return;
                }

                int customerId = Convert.ToInt32(dr["CustomerID"]);
                decimal meters = Convert.ToDecimal(dr["Meters"]);
                int itemId = Convert.ToInt32(dr["ItemID"]);
                dr.Close();

                // Restore Stock
                SqlCommand restoreStock = new SqlCommand(
                    "UPDATE ClothItems SET TotalMeters = TotalMeters + @m WHERE ClothItemID=@id",
                    con, tran);

                restoreStock.Parameters.Add("@m", SqlDbType.Decimal).Value = meters;
                restoreStock.Parameters.Add("@id", SqlDbType.Int).Value = itemId;
                restoreStock.ExecuteNonQuery();

                // Delete Sale
                SqlCommand delSale = new SqlCommand(
                    "DELETE FROM Sales WHERE SaleID=@id",
                    con, tran);

                delSale.Parameters.Add("@id", SqlDbType.Int).Value = saleId;
                delSale.ExecuteNonQuery();

                tran.Commit();

                MessageBox.Show("🗑 Sale حذف شو");
                LoadGrid();
                ClearFields();
            }
            catch (Exception ex)
            {
                tran?.Rollback();
                MessageBox.Show("❌ Delete خطا:\n" + ex.Message);
            }
            finally
            {
                con.Close();
            }
        }
        private void _delete_Click_1(object sender, EventArgs e)
        {
            DeleteSale();
        }

        private void creartext()
        {
            _cname.PlaceholderText = "";
            _caddres.PlaceholderText = "";
            _cnumber.PlaceholderText = "";
            _Meters.PlaceholderText = "";
            _Saleprice.PlaceholderText = "";
            _total.PlaceholderText = "";
            _paied.PlaceholderText = "";
            _unpaid.PlaceholderText = "";
            _itemCost.PlaceholderText = "";
            _benefit.PlaceholderText = "";
            _totalclothes.PlaceholderText = "";
        }


        private void SellingRakht_Load(object sender, EventArgs e)
        {
            creartext();
            LoadItems();
            LoadGrid();
            ClearFields();
            incrimentId();
            buttonEnabledfalse();
        }


        private void CalculateAmounts()
        {
            if (decimal.TryParse(_Meters.Text, out decimal meters) &&
                decimal.TryParse(_Saleprice.Text, out decimal salePrice) &&
                decimal.TryParse(_itemCost.Text, out decimal buyPrice))
            {
                decimal total = meters * salePrice;
                decimal profit = (salePrice - buyPrice) * meters;

                _total.Text = total.ToString();
                _benefit.Text = profit.ToString();
            }
        }
        private void _paied_TextChanged(object sender, EventArgs e)
        {
            if (decimal.TryParse(_total.Text, out decimal total) &&
               decimal.TryParse(_paied.Text, out decimal paid))
            {
                _unpaid.Text = (total - paid).ToString();
            }
        }

        private void _Meters_TextChanged(object sender, EventArgs e)
        {
            CalculateAmounts();
        }
        private void _Saleprice_TextChanged(object sender, EventArgs e)
        {
            CalculateAmounts();
        }

        // =====================================
        // 🔹 TextBox: _rsearchbox

        private void _searchs_TextChanged(object sender, EventArgs e)
        {
            using (SqlDataAdapter da = new SqlDataAdapter(@"
                SELECT s.SaleID AS نمبر,
                       c.Name AS مشتري,
                       c.Phone AS تيليفون,
                       i.ItemName AS جنس_نام,
                       i.ItemColor AS رنګ,
                       s.Meters AS متر,
                       s.PricePerMeter AS قيمت,
                       s.TotalAmount AS مجموعه,
                       s.PaidAmount AS پرداخت,
                       s.RemainingAmount AS باقي,
                       s.SaleDate AS تاريخ
                FROM Sales s
                INNER JOIN CustomersForcloth c ON s.CustomerID = c.CustomerID
                INNER JOIN ClothItems i ON s.ItemID = i.ClothItemID
                WHERE c.Name LIKE @q 
                   OR c.Phone LIKE @q 
                   OR i.ItemName LIKE @q
                ORDER BY s.SaleID DESC", con))
            {
                da.SelectCommand.Parameters.AddWithValue("@q", "%" + _search.Text.Trim() + "%");

                DataTable dt = new DataTable();
                da.Fill(dt);
                _ClothedataGridView.DataSource = dt;
            }
        }
        private void _search_TextChanged(object sender, EventArgs e)
        {
            _searchs_TextChanged(sender, e);
        }

        // =====================================
        // ✅ CLEAR FORM
        // =====================================
        private void ClearFields()
        {
            _cname.Clear();
            _caddres.Clear();
            _cnumber.Clear();
            _Meters.Clear();
            _Saleprice.Clear();
            _total.Clear();
            _paied.Clear();
            _unpaid.Clear();
            _itemCost.Clear();
            _benefit.Clear();
            _totalclothes.Clear();
            _Itemsname.SelectedIndex = -1;
            LoadItems();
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

        private void _clear_Click(object sender, EventArgs e)
        {
            ClearFields();
        }

        private void _paied_Click(object sender, EventArgs e)
        {

        }

        private void _Itemsname_SelectedIndexChanged(object sender, EventArgs e)
        {
            _Itemsnames_SelectedIndexChanged(sender, e);
        }

        private void _search_Click(object sender, EventArgs e)
        {

        }
    }
}
