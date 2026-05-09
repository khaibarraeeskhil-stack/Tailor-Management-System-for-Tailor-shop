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
    public partial class ClohtStatus : UserControl
    {
        private SqlConnection con;
        public ClohtStatus()
        {
            InitializeComponent();
            this.DoubleBuffered = true;
            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
        }

        // Load Pending Orders(Status = Pending)

        private void LoadPendingOrders()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @"
        SELECT 
            o.OrderID,
            c.Name AS CustomerName,
            c.Phone,
            
            o.ClothType,
            o.TotalPrice,
            o.PaidAmount,
            o.RemainingAmount,
            o.DeliveryDate,

            w.WorkerName AS WorkerName
        FROM Orders o
        INNER JOIN Customers c ON o.CustomerID = c.CustomerID
        JOIN Workers w ON o.WorkerId = w.WorkerId
        WHERE o.Status = 'Pending'
        ORDER BY o.OrderID DESC";

                    SqlDataAdapter da = new SqlDataAdapter(query, conn);
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _pandingdataGridView.DataSource = dt;

                    // =========================
                    // 🔹 Header Names (دري)
                    // =========================
                    _pandingdataGridView.Columns["OrderID"].HeaderText = "شماره سفارش";
                    _pandingdataGridView.Columns["CustomerName"].HeaderText = "نام مشتری";
                    _pandingdataGridView.Columns["Phone"].HeaderText = "شماره تماس";
                    _pandingdataGridView.Columns["ClothType"].HeaderText = "نوع پارچه";
                    _pandingdataGridView.Columns["WorkerName"].HeaderText = "نام کارگر";
                    _pandingdataGridView.Columns["TotalPrice"].HeaderText = "قیمت مجموعی";
                    _pandingdataGridView.Columns["PaidAmount"].HeaderText = "پرداخت شده";
                    _pandingdataGridView.Columns["RemainingAmount"].HeaderText = "باقی مانده";
                    _pandingdataGridView.Columns["DeliveryDate"].HeaderText = "تاریخ تحویل";

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Error loading data:\n" + ex.Message);
            }
        }

         // Load Ready Orders → (_DgvRedy)

        private void LoadReadyOrders()
        {
            using (SqlConnection conn = new SqlConnection(con.ConnectionString))
            {
                string query = @"
        SELECT 
            o.OrderID,
            c.Name AS CustomerName,
            c.Phone,
            o.ClothType,
            o.TotalPrice,
            o.PaidAmount,
            o.RemainingAmount,
            o.DeliveryDate,
            w.WorkerName AS WorkerName
        FROM Orders o
        INNER JOIN Customers c ON o.CustomerID = c.CustomerID
        JOIN Workers w ON o.WorkerId = w.WorkerId
        WHERE o.Status = 'Ready'
        ORDER BY o.OrderID DESC";

                SqlDataAdapter da = new SqlDataAdapter(query, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                _readydataGridView.DataSource = dt;

                // =========================
                // 🔹 Header Names (دري)
                // =========================
                _readydataGridView.Columns["OrderID"].HeaderText = "شماره سفارش";
                _readydataGridView.Columns["CustomerName"].HeaderText = "نام مشتری";
                _readydataGridView.Columns["Phone"].HeaderText = "شماره تماس";
                _readydataGridView.Columns["ClothType"].HeaderText = "نوع پارچه";
                _readydataGridView.Columns["WorkerName"].HeaderText = "نام کارگر";
                _readydataGridView.Columns["TotalPrice"].HeaderText = "قیمت مجموعی";
                _readydataGridView.Columns["PaidAmount"].HeaderText = "پرداخت شده";
                _readydataGridView.Columns["RemainingAmount"].HeaderText = "باقی مانده";
                _readydataGridView.Columns["DeliveryDate"].HeaderText = "تاریخ تحویل";
            }
        }
        private void _DgvPending_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = _pandingdataGridView.Rows[e.RowIndex];
                _Tid.Text = row.Cells["OrderID"].Value.ToString();
            }
        }

        private void _pandingdataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            _DgvPending_CellClick(sender, e);
        }

        private void btnTransfer_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_Tid.Text))
            {
                MessageBox.Show("مهرباني وکړئ يو ریکارډ انتخاب کړئ");
                return;
            }
            int orderId = Convert.ToInt32(_Tid.Text);
            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    conn.Open();
                    // ⿡ Update Status in Database
                    string updateQuery = @" UPDATE Orders SET Status = 'Ready' WHERE OrderID = @OrderID";
                    using (SqlCommand cmd = new SqlCommand(updateQuery, conn))
                    {
                        cmd.Parameters.AddWithValue("@OrderID", orderId);
                        cmd.ExecuteNonQuery();
                    }
                }
                // ⿢ Reload both grids
                LoadPendingOrders();
                //Pending Grid
                LoadReadyOrders();
                // Ready Gri(_DgvStyle)
                _Tid.Clear();
                MessageBox.Show("انتقال په بریالیتوب سره ترسره شو ✅");
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Transfer Error: " + ex.Message);
            }
        }

        private void _delete_Click(object sender, EventArgs e)
        {
            btnTransfer_Click(sender, e);
        }

        //-----------------------------------
        //Pending Search Method(Status = Pending)

        private void SearchPending(string searchText)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @" SELECT o.OrderID, c.Name, c.Phone, o.ClothType, o.TotalPrice, o.PaidAmount, o.RemainingAmount, o.DeliveryDate FROM Orders o INNER JOIN Customers c ON o.CustomerID = c.CustomerID WHERE o.Status = 'Pending' AND ( c.Name LIKE @search + '%' OR c.Phone LIKE @search + '%' OR CAST(o.OrderID AS NVARCHAR) LIKE @search + '%' OR o.ClothType LIKE @search + '%' ) ORDER BY o.OrderID DESC";
                    using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
                    {
                        da.SelectCommand.Parameters.AddWithValue("@search", searchText);
                        DataTable dt = new DataTable();
                        da.Fill(dt);
                        _pandingdataGridView.DataSource = dt;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Pending Search Error: " + ex.Message);
            }
        }
        private void _searchpainding_TextChanged(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_searchpainding.Text))
                LoadPendingOrders();
            else SearchPending(_searchpainding.Text.Trim());
        }

        private void SearchReady(string searchText)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @" SELECT o.OrderID, c.Name, c.Phone, o.ClothType, o.TotalPrice, o.PaidAmount, o.RemainingAmount, o.DeliveryDate FROM Orders o INNER JOIN Customers c ON o.CustomerID = c.CustomerID WHERE o.Status = 'Ready' AND ( c.Name LIKE @search + '%' OR c.Phone LIKE @search + '%' OR CAST(o.OrderID AS NVARCHAR) LIKE @search + '%' OR o.ClothType LIKE @search + '%' ) ORDER BY o.OrderID DESC";
                    using (
                        SqlDataAdapter da = new SqlDataAdapter(query, conn))
                    {
                        da.SelectCommand.Parameters.AddWithValue("@search", searchText);
                        DataTable dt = new DataTable(); da.Fill(dt);
                        _readydataGridView.DataSource = dt;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Ready Search Error: " + ex.Message);
            }
        }

        private void _searchready_TextChanged(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_searchready.Text))
                LoadReadyOrders();
            else
                SearchReady(_searchready.Text.Trim());
        }

        private void ClohtStatus_Load(object sender, EventArgs e)
        {
            LoadReadyOrders();
            LoadPendingOrders();
        }
    }
}
