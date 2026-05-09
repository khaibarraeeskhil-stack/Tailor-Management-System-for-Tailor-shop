using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TailorApp.Forms
{
    public partial class UnpaidcustomerFormrakht : UserControl
    {
        // before the form is constructed. Initialize in the constructor.
        private SqlConnection con;

        int selectedSaleId = 0;
        public UnpaidcustomerFormrakht()
        {
            InitializeComponent();

            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
        }

        // =========================================
        // 🧹 CLEAR ALL TEXTBOXES
        // =========================================
        private void ClearFields()
        {
            _search.Clear();
            _total.Clear();
            _paied.Clear();
            _Receive.Clear();
            _unpaid.Clear();
          //  _customer.Clear();
            _cid.Clear();
        }
        // =========================================
        // 📊 LOAD UNPAID SALES INTO GRID
        // =========================================
        private void LoadGrid()
        {
            try
            {
                SqlDataAdapter da = new SqlDataAdapter(@"
                    SELECT 
                        s.SaleID,
                        c.CustomerID,
                        c.Name AS مشتري,
                        c.Phone AS نمبر,
                        i.ItemName AS جنس,
                        s.Meters AS متر,
                        s.PricePerMeter AS قيمت,
                        s.TotalAmount AS جمله,
                        s.PaidAmount AS پرداخت,
                        s.RemainingAmount AS باقي,
                        s.SaleDate AS تاريخ
                    FROM Sales s
                    JOIN CustomersForcloth c ON s.CustomerID = c.CustomerID
                    JOIN ClothItems i ON s.ItemID = i.ClothItemID
                    WHERE s.RemainingAmount > 0
                ", con);

                DataTable dt = new DataTable();
                da.Fill(dt);
                _DgvStyles.DataSource = dt;
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Grid Load Error:\n" + ex.Message);
            }
        }
        // =========================================
        // 🖱 GRID ROW CLICK → FILL TEXTBOXES
        // =========================================
        private void _DgvStyles_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex < 0) return;

                DataGridViewRow row = _DgvStyles.Rows[e.RowIndex];

                // ✅ مهم: SaleID ذخیره کوو
                selectedSaleId = Convert.ToInt32(row.Cells["SaleID"].Value);

              //  _customer.Text = row.Cells["مشتري"].Value.ToString();
                _total.Text = row.Cells["جمله"].Value.ToString();
                _paied.Text = row.Cells["پرداخت"].Value.ToString();
                _unpaid.Text = row.Cells["باقي"].Value.ToString();
                _cid.Text = row.Cells["CustomerID"].Value.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Cell Click Error:\n" + ex.Message);
            }
        }
        private void _DgvStyles_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            _DgvStyles_CellClick(sender, e);
        }

        // =========================================
        // 🔍 SEARCH (Name / Phone / Item)
        // =========================================
        private void _searchbox_TextChanged(object sender, EventArgs e)
        {
            try
            {
                SqlDataAdapter da = new SqlDataAdapter(@"
                    SELECT 
                        s.SaleID,
                        c.CustomerID,
                        c.Name AS مشتري,
                        c.Phone AS نمبر,
                        i.ItemName AS جنس,
                        s.Meters AS متر,
                        s.PricePerMeter AS قيمت,
                        s.TotalAmount AS جمله,
                        s.PaidAmount AS پرداخت,
                        s.RemainingAmount AS باقي,
                        s.SaleDate AS تاريخ
                    FROM Sales s
                    JOIN CustomersForcloth c ON s.CustomerID = c.CustomerID
                    JOIN ClothItems i ON s.ItemID = i.ClothItemID
                    WHERE c.Name LIKE @q 
                       OR c.Phone LIKE @q 
                       OR i.ItemName LIKE @q
                ", con);

                da.SelectCommand.Parameters.AddWithValue("@q", "%" + _search.Text + "%");

                DataTable dt = new DataTable();
                da.Fill(dt);
                _DgvStyles.DataSource = dt;
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Search Error:\n" + ex.Message);
            }
        }

        private void _search_TextChanged(object sender, EventArgs e)
        {
            _searchbox_TextChanged(sender, e);
        }

        // =========================================
        // 💰 RECEIVE TEXT CHANGE → CALCULATE REMAINING
        // =========================================
        private void _Receive_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(_Receive.Text)) return;

                decimal total = Convert.ToDecimal(_total.Text);
                decimal paid = Convert.ToDecimal(_paied.Text);
                decimal receive = Convert.ToDecimal(_Receive.Text);

                decimal newPaid = paid + receive;
                decimal remaining = total - newPaid;

                if (remaining < 0)
                {
                    MessageBox.Show("❌ د داخل شوې پیسې اندازه زیاته ده");
                    _Receive.Text = "0";
                    return;
                }

                _unpaid.Text = remaining.ToString();
            }
            catch
            {
                // Ignore invalid typing
            }
        }
        private void _Receive_TextChanged_1(object sender, EventArgs e)
        {
            _Receive_TextChanged(sender, e);
        }

        // =========================================
        // 💾 SAVE / RECEIVE PAYMENT
        // =========================================
        private void btnReceive_Click(object sender, EventArgs e)
        {
            try
            {
                if (selectedSaleId == 0)
                {
                    MessageBox.Show("❌ مهرباني وکړئ يو رکارد انتخاب کړئ");
                    return;
                }

                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @"
                        UPDATE Sales
                        SET PaidAmount = @Paid,
                            RemainingAmount = @Remaining
                        WHERE SaleID = @SaleID";

                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        decimal newPaid =
                            Convert.ToDecimal(_paied.Text) +
                            Convert.ToDecimal(_Receive.Text);

                        cmd.Parameters.AddWithValue("@Paid", newPaid);
                        cmd.Parameters.AddWithValue("@Remaining",
                            Convert.ToDecimal(_unpaid.Text));
                        cmd.Parameters.AddWithValue("@SaleID", selectedSaleId);

                        conn.Open();
                        cmd.ExecuteNonQuery();
                    }
                }

                MessageBox.Show("✅ پرداخت موفقانه ثبت شو");

                LoadGrid();
                ClearFields();
                selectedSaleId = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Update Error:\n" + ex.Message);
            }
        }
        private void _update_Click(object sender, EventArgs e)
        {
            btnReceive_Click(sender, e);
        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        public void creartext()
        {
            _cid.PlaceholderText = "";
            _total.PlaceholderText = "";
            _paied.PlaceholderText = "";
            _Receive.PlaceholderText = "";
            _unpaid.PlaceholderText = "";
        }
        private void UnpaidcustomerFormcloth_Load(object sender, EventArgs e)
        {
            LoadGrid();
            ClearFields();
            creartext();
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

      
    }
}
