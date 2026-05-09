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
    public partial class Unpaidcoustomerfromcloths : UserControl
    {
        private SqlConnection con;

        int selectedSaleId = 0;
        public Unpaidcoustomerfromcloths()
        {
            InitializeComponent();

            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
        }
        private void clearbtn()
        {
            _search.Clear();
            _total.Clear();
            _paied.Clear();
            _Receive.Clear();
            _unpaid.Clear();
        }
        //دا Method په خپل Form کې اضافه کړه:
        private void LoadAllDataToGrid()
        {
            try
            {
                _DgvStyles.AutoGenerateColumns = true;
                // Create a new SqlConnection using the existing connection string so the adapter has a valid connection
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @"SELECT 
                     c.CustomerID      AS N'شماره مشتری',
                     c.Name            AS N'نام مشتری',
                     c.Phone           AS N'شماره تماس',
                     c.Address         AS N'آدرس',

                      o.WorkerId        AS N'شماره خیاط',
                      o.Quantity        AS N'تعداد',
                      o.ClothType       AS N'نوع پارچه',
                      o.PricePerPiece   AS N'قیمت فی عدد',
                      o.Clothprice      AS N'قیمت پارچه',
                      o.TotalPrice      AS N'قیمت مجموعی',
                      o.PaidAmount      AS N'مبلغ پرداخت شده',
                      o.RemainingAmount AS N'باقی مانده',
                      o.EntryDate       AS N'تاریخ ثبت',
                      o.DeliveryDate    AS N'تاریخ تحویل',
                      o.Status          AS N'وضعیت'

                     FROM Customers c
                     LEFT JOIN Orders o ON c.CustomerID = o.CustomerID
                     LEFT JOIN Measurements m ON o.OrderID = m.OrderID
                     LEFT JOIN Styles s ON o.OrderID = s.OrderID
                     LEFT JOIN Workers w ON o.WorkerId = w.WorkerId
                     WHERE  o.RemainingAmount >0
                     ORDER BY c.CustomerID DESC";
                    // string query = @" SELECT c.CustomerID, c.Name, c.Phone, c.Address, m.Qad, m.Asteen, m.Shana, m.Ekhn, m.Baghal, m.Daman, m.chahti, m.QadTamaban, m.Pajha, m.Qol, m.Bartamban, m.tumbanpoket, s.Ekhan, s.Cofe, s.Asteen AS StyleAsteen, s.DahanAsteen, s.Shana AS StyleShana, s.DamanType, s.SidePocketType, s.FrontPocketType, s.ButtonStyle, s.SalayType, s.darzipaty, s.zkhamtpatyType, s.Notes, o.WorkerId, o.Quantity, o.ClothType, o.PricePerPiece, o.Clothprice, o.TotalPrice, o.PaidAmount, o.RemainingAmount, o.EntryDate, o.DeliveryDate, o.Status FROM Customers c LEFT JOIN Measurements m ON c.CustomerID = m.CustomerID LEFT JOIN Styles s ON c.CustomerID = s.CustomerID LEFT JOIN Orders o ON c.CustomerID = o.CustomerID ORDER BY c.CustomerID DESC";
                    using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
                    {
                        // increase command timeout to avoid short timeouts on slow servers
                        if (da.SelectCommand != null)
                            da.SelectCommand.CommandTimeout = 60;

                        DataTable dt = new DataTable();
                        da.Fill(dt);
                        _DgvStyles.DataSource = dt;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Grid Load Error: " + ex.Message);
            }
        
        }

        // DataGridView Row Select Event

        private void _DgvStyles_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex >= 0)
                {
                    DataGridViewRow row = _DgvStyles.Rows[e.RowIndex];
                    _cid.Text = row.Cells["شماره مشتری"].Value?.ToString();
                    _total.Text = row.Cells["قیمت مجموعی"].Value?.ToString();
                    _paied.Text = row.Cells["مبلغ پرداخت شده"].Value?.ToString();
                    _unpaid.Text = row.Cells["باقی مانده"].Value?.ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Row Select Error: " + ex.Message);
            }
        }
        private void _DgvStyles_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            _DgvStyles_CellClick(sender, e);
        }

        //--------------------------------------
        //Search Method(Validation + Exception Handling)

        private void SearchAllData(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText))
            {
                LoadAllDataToGrid();
                return;
            }

            if (searchText.Length > 50)
            {
                MessageBox.Show("متن زیاد است", "اخطار",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    if (string.IsNullOrEmpty(conn.ConnectionString))
                    {
                        MessageBox.Show("Database connection نیست");
                        return;
                    }

                    string query = @"
            SELECT
                c.CustomerID      AS N'شماره مشتری',
                c.Name            AS N'نام مشتری',
                c.Phone           AS N'شماره تماس',
                c.Address         AS N'آدرس',

                o.WorkerId        AS N'شماره خیاط',
                o.Quantity        AS N'تعداد',
                o.ClothType       AS N'نوع پارچه',
                o.PricePerPiece   AS N'قیمت فی عدد',
                o.Clothprice      AS N'قیمت پارچه',
                o.TotalPrice      AS N'قیمت مجموعی',
                o.PaidAmount      AS N'مبلغ پرداخت شده',
                o.RemainingAmount AS N'باقی مانده',
                o.EntryDate       AS N'تاریخ ثبت',
                o.DeliveryDate    AS N'تاریخ تحویل',
                o.Status          AS N'وضعیت'

            FROM Orders o
            LEFT JOIN Customers c ON o.CustomerID = c.CustomerID
            LEFT JOIN Measurements m ON o.OrderID = m.OrderID
            LEFT JOIN Styles s ON o.OrderID = s.OrderID

            WHERE 
                o.ClothType = N'لباس'
                AND (
                    c.Name LIKE '%' + @search + '%'
                    OR c.Phone LIKE '%' + @search + '%'
                    OR CAST(c.CustomerID AS NVARCHAR) LIKE '%' + @search + '%'
                    OR o.Status LIKE '%' + @search + '%'
                )

            ORDER BY o.OrderID DESC";

                    using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
                    {
                        da.SelectCommand.Parameters.Add("@search", SqlDbType.NVarChar, 50)
                            .Value = searchText.Trim();

                        DataTable dt = new DataTable();
                        da.Fill(dt);

                        if (dt.Rows.Count == 0)
                        {
                            _DgvStyles.DataSource = null;
                            return;
                        }

                        _DgvStyles.AutoGenerateColumns = true;
                        _DgvStyles.DataSource = dt;
                    }
                }
                //m.Qad             AS N'قد',
                //m.Asteen          AS N'آستین',
                //m.Shana           AS N'شانه',
                //m.Ekhn            AS N'یخن',
                //m.Baghal          AS N'بغل',
                //m.Daman           AS N'دامن',
                //m.chahti          AS N'چاتی',
                //m.QadTamaban      AS N'قد تنبان',
                //m.Pajha           AS N'پاچه',
                //m.Qol             AS N'قول',
                //m.Bartamban       AS N'بر تنبان',
                //m.tumbanpoket     AS N'جیب تنبان',

                //s.Ekhan           AS N'نوع یخن',
                //s.Cofe            AS N'کوف',
                //s.Asteen          AS N'نوع آستین',
                //s.DahanAsteen     AS N'دهن آستین',
                //s.Shana           AS N'شانه (استایل)',
                //s.DamanType       AS N'نوع دامن',
                //s.SidePocketType  AS N'جیب بغل',
                //s.FrontPocketType AS N'جیب پیش',
                //s.ButtonStyle     AS N'نوع دکمه',
                //s.SalayType       AS N'نوع سلای',
                //s.darzipaty       AS N'درز پتی',
                //s.zkhamtpatyType  AS N'خم پتی',
                //s.Notes           AS N'یادداشت',
            }
            catch (Exception ex)
            {
                MessageBox.Show("Search Error:\n" + ex.Message);
            }
        }
        private void _search_TextChanged(object sender, EventArgs e)
        {

            SearchAllData(_search.Text);
        }

        private static string NormalizeDigits(string input)
        {

            if (string.IsNullOrEmpty(input)) return input;
            var sb = new StringBuilder(input.Length);
            foreach (char c in input)
            {
                if (c >= '\u06F0' && c <= '\u06F9') // Persian
                    sb.Append((char)('0' + (c - '\u06F0')));
                else if (c >= '\u0660' && c <= '\u0669') // Arabic-Indic
                    sb.Append((char)('0' + (c - '\u0660')));
                else
                    sb.Append(c);
            }
            return sb.ToString();
        }

        // Receive TextBox(باقي حساب کول)

        private void txtReceive_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(_Receive.Text))
                    return;
                decimal total = Convert.ToDecimal(_total.Text);
                decimal paid = Convert.ToDecimal(_paied.Text);
                decimal receive = Convert.ToDecimal(_Receive.Text);
                decimal newPaid = paid + receive;
                decimal remaining = total - newPaid;
                if (remaining < 0)
                {
                    MessageBox.Show("❌ مقداره پول داخلې شده زبات است");
                    _Receive.Text = "0";
                    return;
                }
                _unpaid.Text = remaining.ToString();
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌  Error: " + ex.Message);
            }

        }
        //Button(Orders Table Update)

        private void btnReceive_Click(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @"UPDATE Orders SET PaidAmount = @Paid, RemainingAmount = @Remaining WHERE CustomerID = @CustomerID";
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        decimal paid = Convert.ToDecimal(_paied.Text) + Convert.ToDecimal(_Receive.Text);
                        cmd.Parameters.AddWithValue("@Paid", paid);
                        cmd.Parameters.AddWithValue("@Remaining", Convert.ToDecimal(_unpaid.Text));
                        cmd.Parameters.AddWithValue("@CustomerID", _cid.Text);
                        conn.Open();
                        cmd.ExecuteNonQuery();
                    }
                }
                MessageBox.Show("✅پرداخت وصول شد");
                LoadAllDataToGrid(); // Grid Refresh
                clearbtn();
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Update Error: " + ex.Message);
            }
        }
        private void _update_Click(object sender, EventArgs e)
        {
            btnReceive_Click(sender, e);
        }
        public void creartext()
        {
            _cid.PlaceholderText = "";
            _total.PlaceholderText = "";
            _paied.PlaceholderText = "";
            _Receive.PlaceholderText = "";
            _unpaid.PlaceholderText = "";
        }




        private void Unpaidcoustomerfromcloths_Load(object sender, EventArgs e)
        {
            creartext();
            LoadAllDataToGrid();
        }

        private void _Receive_TextChanged(object sender, EventArgs e)
        {
            txtReceive_TextChanged(sender, e);
        }

        private void _clear_Click(object sender, EventArgs e)
        {
            clearbtn();
        }
    }
}
