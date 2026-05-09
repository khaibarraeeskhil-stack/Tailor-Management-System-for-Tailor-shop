using SiticoneNetFrameworkUI;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Runtime.Remoting.Metadata.W3cXsd2001;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using TailorApp.Reports;

namespace TailorApp.Forms
{
    public partial class CustomerGoth : UserControl
    {

        private SqlConnection con;
        public CustomerGoth()
        {
            InitializeComponent();
            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
            this.DoubleBuffered = true;
        }

        //-------------------------------------
        private void incrimentId()
        {
            try
            {
                if (con.State != ConnectionState.Open)
                    con.Open();

                using (SqlCommand com = con.CreateCommand())
                {
                    // qualify table with dbo to avoid schema resolution issues
                    com.CommandText = "SELECT ISNULL(MAX(CustomerID),0)+1 FROM dbo.Customers";
                    object scalar = com.ExecuteScalar();
                    int WorkerId = Convert.ToInt32(scalar ?? 0);
                    _cid.Text = WorkerId.ToString();
                }
            }
            catch (SqlException ex)
            {
                // Show a helpful message so the developer/user knows what's wrong
                MessageBox.Show("Database error while getting next CustomerID:\n" + ex.Message + "\nPlease verify the 'Customers' table exists in the TailorDB database and the connection string is correct.", "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (con.State == ConnectionState.Open)
                    con.Close();
            }
        }
        //-----------------------------------------------
        //Load Method د DataGridView لپاره

        //دا Method په خپل Form کې اضافه کړه:
        // Load All Data Into DataGridView 
        // ===============================
        private void LoadAllDataToGrid()
        {
            try
            {
                using (SqlConnection con = new SqlConnection(this.con.ConnectionString))
                {
                    string query = @"
            SELECT 
                c.CustomerID,
                c.Name AS CustomerName,
                c.Phone,
                c.Address,

                o.OrderID,
                o.Quantity,
                o.ClothType,
                o.PricePerPiece,
                o.Clothprice,
                o.TotalPrice,
                o.PaidAmount,
                o.RemainingAmount,
                o.EntryDate,
                o.DeliveryDate,

                m.Qad,
                m.Ekhane,
                m.Shana,
                m.Baghal,
                m.Kamer,
                m.Surin,

                s.Shana AS StyleShana,
                s.Ekhan,
                s.PocketType,
                s.ButtonStyle,
                s.Notes,

                w.WorkerName AS WorkerName

            FROM Orders o
            LEFT JOIN Customers c ON o.CustomerID = c.CustomerID
            LEFT JOIN MeasurementsVest m ON o.OrderID = m.OrderID
            LEFT JOIN StylesVest s ON o.OrderID = s.OrderID
            LEFT JOIN Workers w ON o.WorkerId = w.WorkerId

            WHERE o.ClothType = N'واسکت'
            ORDER BY o.OrderID DESC";

                    using (SqlDataAdapter da = new SqlDataAdapter(query, con))
                    {
                        DataTable dt = new DataTable();
                        da.Fill(dt);

                        _ClothedataGridView.DataSource = dt;

                        if (_ClothedataGridView.Columns.Count == 0)
                            return;

                        // ===== Customer =====
                        _ClothedataGridView.Columns["CustomerID"].HeaderText = "شماره مشتری";
                        _ClothedataGridView.Columns["CustomerName"].HeaderText = "نام مشتری";
                        _ClothedataGridView.Columns["Phone"].HeaderText = "شماره تماس";
                        _ClothedataGridView.Columns["Address"].HeaderText = "آدرس";

                        // ===== Order =====
                        _ClothedataGridView.Columns["OrderID"].HeaderText = "شماره سفارش";
                        _ClothedataGridView.Columns["Quantity"].HeaderText = "تعداد";
                        _ClothedataGridView.Columns["ClothType"].HeaderText = "نوع پارچه";
                        _ClothedataGridView.Columns["PricePerPiece"].HeaderText = "قیمت فی عدد";
                        _ClothedataGridView.Columns["Clothprice"].HeaderText = "قیمت پارچه";
                        _ClothedataGridView.Columns["TotalPrice"].HeaderText = "قیمت مجموعی";
                        _ClothedataGridView.Columns["PaidAmount"].HeaderText = "پرداخت شده";
                        _ClothedataGridView.Columns["RemainingAmount"].HeaderText = "باقی مانده";
                        _ClothedataGridView.Columns["EntryDate"].HeaderText = "تاریخ ثبت";
                        _ClothedataGridView.Columns["DeliveryDate"].HeaderText = "تاریخ تحویل";

                        // ===== Measurements =====
                        _ClothedataGridView.Columns["Qad"].HeaderText = "قد";
                        _ClothedataGridView.Columns["Ekhane"].HeaderText = "یخن";
                        _ClothedataGridView.Columns["Shana"].HeaderText = "شانه";
                        _ClothedataGridView.Columns["Baghal"].HeaderText = "بغل";
                        _ClothedataGridView.Columns["Kamer"].HeaderText = "کمر";
                        _ClothedataGridView.Columns["Surin"].HeaderText = "سورین";

                        // ===== Styles =====
                        _ClothedataGridView.Columns["StyleShana"].HeaderText = "مدل شانه";
                        _ClothedataGridView.Columns["Ekhan"].HeaderText = "نوع یخن";
                        _ClothedataGridView.Columns["PocketType"].HeaderText = "نوع پاکت";
                        _ClothedataGridView.Columns["ButtonStyle"].HeaderText = "مدل دکمه";
                        _ClothedataGridView.Columns["Notes"].HeaderText = "نوت";

                        // ===== Worker =====
                        _ClothedataGridView.Columns["WorkerName"].HeaderText = "نام کارگر";
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Error loading data:\n" + ex.Message);
            }
        } 

        private void _dataGridView_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return; DataGridViewRow row = _ClothedataGridView.Rows[e.RowIndex];

            // helper to safely get cell value if column exists
            string GetCell(string name)
            {
                if (_ClothedataGridView.Columns.Contains(name))
                {
                    var v = row.Cells[name].Value;
                    return v?.ToString() ?? string.Empty;
                }
                return string.Empty;
            }
          //  buttonenbledtrue();

            // Customer
            _cid.Text = GetCell("CustomerID");
            // prefer alias CustomerName but fallback to Name if search used a different query
            var custName = GetCell("CustomerName");
            if (string.IsNullOrEmpty(custName)) custName = GetCell("Name");
            _cname.Text = custName;
            _cnumber.Text = GetCell("Phone");
            _caddres.Text = GetCell("Address");
            // Measurements
            _qade.Text = GetCell("Qad");
            _ekhan.Text = GetCell("Ekhane");
            _shane.Text = GetCell("Shana");
            _baghal.Text = GetCell("Baghal");
            _kamer.Text = GetCell("Kamer");
            _sureen.Text = GetCell("Surin");
            // Style
            _sekhan.Text = GetCell("Ekhan");
            _sjeb.Text = GetCell("PocketType");
            _sbutton.Text = GetCell("ButtonStyle");
            _note.Text = GetCell("Notes");
            // ===== Orders Table =====

            //  _empname.Text = row.Cells["WorkerId"].Value?.ToString();
            _clothamunt.Text = row.Cells["Quantity"].Value?.ToString();
            _clothtype.Text = row.Cells["ClothType"].Value?.ToString();
            _price.Text = row.Cells["PricePerPiece"].Value?.ToString();
            _rakhat.Text = row.Cells["Clothprice"].Value?.ToString();
            _totalpaid.Text = row.Cells["TotalPrice"].Value?.ToString();
            _paided.Text = row.Cells["PaidAmount"].Value?.ToString();
            _uppaid.Text = row.Cells["RemainingAmount"].Value?.ToString();
            //_clcunpaidtotal.Text = row.Cells["RemainingAmount"].Value?.ToString();
            if (DateTime.TryParse(row.Cells["EntryDate"].Value?.ToString(), out DateTime od))
                _comdate.Value = od;
            if (DateTime.TryParse(row.Cells["DeliveryDate"].Value?.ToString(), out DateTime dd))
                _outdate.Value = dd;
            // Set the ID from the selected row so update/delete know which record to act on
            _cid.Text = row.Cells["CustomerID"].Value?.ToString();
            _emplley.Text = GetCell("WorkerName");
             buttonenbledtrue();

        }
        private void _ClothedataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            _dataGridView_CellClick(sender, e);
        }

        //------------------------------------
        //filling Style to combobox

        void shaneStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.VShaneStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sshane.DisplayMember = "Name"; // ښکارې نوم
                    _sshane.ValueMember = "Id"; // اصلي ID
                    _sshane.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Ekhan styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        void EkhanStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.VEkhnStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sekhan.DisplayMember = "Name"; // ښکارې نوم
                    _sekhan.ValueMember = "Id"; // اصلي ID
                    _sekhan.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Ekhan styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        void pokettylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.VPoketStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sjeb.DisplayMember = "Name"; // ښکارې نوم
                    _sjeb.ValueMember = "Id"; // اصلي ID
                    _sjeb.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Ekhan styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        void Buttonylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.VButtonStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sbutton.DisplayMember = "Name"; // ښکارې نوم
                    _sbutton.ValueMember = "Id"; // اصلي ID
                    _sbutton.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Ekhan styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        // دا میتود ComboBox ته کارګر نومونه راولي
        void LoadWorkers()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT WorkerId, WorkerName FROM dbo.Workers", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _emplley.DisplayMember = "WorkerName"; // ښکارې نوم
                    _emplley.ValueMember = "WorkerId"; // اصلي ID
                    _emplley.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading workers:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        void Clothtypes()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT ClothTypeID, TypeName FROM dbo.ClothTypes where TypeName=N'واسکت'", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _clothtype.DisplayMember = "TypeName"; // ښکارې نوم
                    _clothtype.ValueMember = "ClothTypeID"; // اصلي ID
                    _clothtype.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading cloth types:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void cleartext()
        {

            _cname.PlaceholderText = string.Empty;  
            _cnumber.PlaceholderText = string.Empty;
            _caddres.PlaceholderText = string.Empty;
            //----------------------
            _qade.PlaceholderText = string.Empty;
            _ekhan.PlaceholderText = string.Empty;
            _shane.PlaceholderText = string.Empty;

            _baghal.PlaceholderText = string.Empty;
            _kamer.PlaceholderText = string.Empty;
             _sureen.PlaceholderText = string.Empty;
            _clothamunt.PlaceholderText = string.Empty;
            // _clothtype.SelectedIndex = -1;
            _price.PlaceholderText = string.Empty;
            _rakhat.PlaceholderText = string.Empty;
            _totalpaid.PlaceholderText = string.Empty;
            _paided.PlaceholderText = string.Empty;
            _uppaid.PlaceholderText = string.Empty;
            _cname.PlaceholderText = string.Empty;
            _cnumber.PlaceholderText = string.Empty;
            _caddres.PlaceholderText = string.Empty;



        }
        private void CustomerGoth_Load(object sender, EventArgs e)
        {
            _ClothedataGridView.ColumnHeadersDefaultCellStyle.Font =
                           new Font("Segoe UI", 10, FontStyle.Bold);
            LoadAllDataToGrid();
            incrimentId();
            loadingStyles();
            buttonenbledfalse();
            cleartext();
        }
        private void loadingStyles()
        {
            LoadWorkers();
            Clothtypes();
            Buttonylefill();
            shaneStylefill();
            EkhanStylefill();
            pokettylefill();
        }
        private void clearform()
        {
            _cname.Clear();
            _cnumber.Clear();
            _caddres.Clear();
            //----------------------
            _qade.Clear();
            _ekhan.Clear();
            _shane.Clear();

            _baghal.Clear();
            _kamer.Clear();
            _sureen.Clear();


            // _Tubanpoket.Clear();
            //----------------------

            _sjeb.SelectedIndex = -1;
            _sbutton.SelectedIndex = -1;
            _sshane.SelectedIndex = -1;
            _sekhan.SelectedIndex = -1;
            _note.Text = "";
            // _clcunpaidtotal.Clear();
            //----------------------
            _emplley.SelectedIndex = -1;
            _clothamunt.Clear();
            _clothtype.SelectedIndex = -1;
            _price.Clear();
            _rakhat.Clear();
            _totalpaid.Clear();
            _paided.Clear();
            _uppaid.Clear();
            _comdate.Value = DateTime.Now;
            _outdate.Value = DateTime.Now;
            // loadingafter();
            buttonenbledfalse();
        }
        private void siticoneButton1_Click(object sender, EventArgs e)
        {
            clearform();
        }
        private void buttonenbledfalse()
        {
            _delete.Enabled = false;
            _update.Enabled = false;
        }
        private void buttonenbledtrue()
        {
            _delete.Enabled = true;
            _update.Enabled = true;
        }


        //-----------------------------
        // Validation Method

        // Helper: Convert Persian/Arabic-Indic digits to ASCII digits
        // This makes parsing robust when users paste or type Pashto/Farsi digits.
        private static string NormalizeDigits(string input)
        {
            if (string.IsNullOrEmpty(input))
                return input;

            var sb = new StringBuilder(input.Length);
            foreach (char c in input)
            {
                // Persian (U+06F0 - U+06F9)
                if (c >= '\u06F0' && c <= '\u06F9')
                {
                    sb.Append((char)('0' + (c - '\u06F0')));
                }
                // Arabic-Indic (U+0660 - U+0669) — cover both variants
                else if (c >= '\u0660' && c <= '\u0669')
                {
                    sb.Append((char)('0' + (c - '\u0660')));
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        // Try-parse helpers that first normalize digits and use invariant culture.
        private static bool TryParseNormalizedInt(string input, out int value)
        {
            value = 0;
            if (string.IsNullOrWhiteSpace(input))
                return false;
            string s = NormalizeDigits(input).Trim();
            return int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        private static bool TryParseNormalizedDecimal(string input, out decimal value)
        {
            value = 0m;
            if (string.IsNullOrWhiteSpace(input))
                return false;
            string s = NormalizeDigits(input).Trim();
            // Allow decimal separator according to InvariantCulture (dot). If users use comma, consider replacing comma with dot
            s = s.Replace(',', '.');
            return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
        }

        private static bool TryParseNormalizedDouble(string input, out double value)
        {
            value = 0d;
            if (string.IsNullOrWhiteSpace(input))
                return false;
            string s = NormalizeDigits(input).Trim();
            s = s.Replace(',', '.');
            return double.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
        }

        private bool ValidateForm()
        {
            if (string.IsNullOrWhiteSpace(_cid.Text))
            {
                MessageBox.Show("شناسهٔ مشتری الزامي است");
                _cid.Focus();
                return false;
            }

            if (string.IsNullOrWhiteSpace(_cname.Text))
            {
                MessageBox.Show("نام مشتری الزامي است");
                _cname.Focus();
                return false;
            }

            if (string.IsNullOrWhiteSpace(_cnumber.Text))
            {
                MessageBox.Show("شمارهٔ تماس الزامي است");
                _cnumber.Focus();
                return false;
            }

            // ===== Employee ComboBox =====
            if (_emplley.SelectedIndex == -1 || _emplley.SelectedValue == null)
            {
                MessageBox.Show("لطفاً نام کارگر را از فهرست انتخاب نمایید");
                _emplley.Focus();
                return false;
            }

            // ===== Cloth Type ComboBox =====
            if (_clothtype.SelectedIndex == -1 || _clothtype.SelectedValue == null)
            {
                MessageBox.Show("لطفاً نوع لباس را از فهرست انتخاب نمایید");
                _clothtype.Focus();
                return false;
            }

            // ===== Numeric validations =====
            if (!TryParseNormalizedInt(_clothamunt.Text, out _))
            {
                MessageBox.Show("مقدار لباس باید عدد باشد");
                _clothamunt.Focus();
                return false;
            }

            if (!TryParseNormalizedDecimal(_price.Text, out _))
            {
                MessageBox.Show("قیمت لباس باید عدد باشد");
                _price.Focus();
                return false;
            }

            if (!TryParseNormalizedDecimal(_totalpaid.Text, out _))
            {
                MessageBox.Show("قیمت مجموعی باید عدد باشد");
                _totalpaid.Focus();
                return false;
            }

            if (!TryParseNormalizedDecimal(_paided.Text, out _))
            {
                MessageBox.Show("مبلغ پرداخت‌شده باید عدد باشد");
                _paided.Focus();
                return false;
            }

            // ===== Date validation =====
            if (_outdate.Value.Date < _outdate.Value.Date)
            {
                MessageBox.Show("تاریخ تحویل نباید قبل از تاریخ دریافت باشد");
                _outdate.Focus();
                return false;
            }

            return true;
        }

        //==============================================
        // Insert Customer Method(مشتری Table)

        private int InsertCustomer(SqlConnection con, SqlTransaction tran)
        {
            try
            {
                // Insert and return the generated identity value using SCOPE_IDENTITY
                string query = @"INSERT INTO [dbo].[Customers]([Name],[Phone],[Address]) VALUES (@Name, @Phone, @Address); SELECT CAST(SCOPE_IDENTITY() AS int);";
                using (SqlCommand cmd = new SqlCommand(query, con, tran))
                {
                    cmd.Parameters.AddWithValue("@Name", _cname.Text ?? string.Empty);
                    // Normalize phone digits before sending to DB so Persian/Arabic numerals are converted to ASCII digits
                    cmd.Parameters.AddWithValue("@Phone", NormalizeDigits(_cnumber.Text ?? string.Empty));
                    cmd.Parameters.AddWithValue("@Address", _caddres.Text ?? string.Empty);
                    object result = cmd.ExecuteScalar();
                    if (result != null && int.TryParse(result.ToString(), out int newId))
                        return newId;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Customer Inserton");
            }
            return 0;
        }
        //----------------------------------------------------------
        // (قد اندام Table)
        private void InsertBodySizeByOrder(SqlConnection con, SqlTransaction tran, int orderId)
        {
            string query = @"INSERT INTO MeasurementsVest
    (OrderID,Qad,Ekhane,Shana,Baghal,Kamer,Surin)
    VALUES (@OID,@Qad,@Ekhane,@Shana,@Baghal,@Kamer,@Surin)";

            using (SqlCommand cmd = new SqlCommand(query, con, tran))
            {
                cmd.Parameters.AddWithValue("@OID", orderId);
                cmd.Parameters.AddWithValue("@Qad", NormalizeDigits(_qade.Text));
                cmd.Parameters.AddWithValue("@Ekhane", NormalizeDigits(_ekhan.Text));
                cmd.Parameters.AddWithValue("@Shana", NormalizeDigits(_shane.Text));
                cmd.Parameters.AddWithValue("@Baghal", NormalizeDigits(_baghal.Text));
                cmd.Parameters.AddWithValue("@Kamer", NormalizeDigits(_kamer.Text));
                cmd.Parameters.AddWithValue("@Surin", NormalizeDigits(_sureen.Text));

                cmd.ExecuteNonQuery();
            }
        }
        //-------------------------------------------
        // Insert Styles Method(سټایل Table)

        private void InsertStyleByOrder(SqlConnection con, SqlTransaction tran, int orderId)
        {
            string query = @"INSERT INTO StylesVest
    (OrderID,Shana,Ekhan,PocketType,ButtonStyle,Notes)
    VALUES (@OID,@Shana,@Ekhan,@PT,@BTN,@Notes)";

            using (SqlCommand cmd = new SqlCommand(query, con, tran))
            {
                cmd.Parameters.AddWithValue("@OID", orderId);
                cmd.Parameters.AddWithValue("@Shana", _sshane.Text);
                cmd.Parameters.AddWithValue("@Ekhan", _sekhan.Text);
                cmd.Parameters.AddWithValue("@PT", _sjeb.Text);
                cmd.Parameters.AddWithValue("@BTN", _sbutton.Text);
                cmd.Parameters.AddWithValue("@Notes", _note.Text);

                cmd.ExecuteNonQuery();
            }
        }
        //---------------------------------------------
        //Insert Accounts Method(حساب Table)

        private void InsertAccount(SqlConnection con, SqlTransaction tran, int customerId)
        {
            try
            {
                string query = @"INSERT INTO [dbo].[Orders]
           ([CustomerID],[WorkerId],[Quantity],[ClothType],[PricePerPiece],[Clothprice],[TotalPrice],[PaidAmount],[RemainingAmount],[EntryDate],[DeliveryDate],[Status])
            VALUES (@CID,@Wid,@Qty,@clothType,@Price,@clothprice,@TotalPrice,@Paid,@unpaid,@OrderDate,@DeliveryDate,@status)";
                using (SqlCommand cmd = new SqlCommand(query, con, tran))
                {
                    cmd.Parameters.AddWithValue("@CID", customerId);
                    cmd.CommandTimeout = 120;

                    // Prefer using SelectedValue for FK references if available
                    object widVal = null;
                    if (_emplley != null)
                    {
                        if (_emplley.SelectedValue != null && _emplley.SelectedValue != DBNull.Value)
                            widVal = _emplley.SelectedValue;
                        else if (!string.IsNullOrWhiteSpace(_emplley.Text))
                            widVal = _emplley.Text;
                    }
                    if (widVal == null)
                        widVal = DBNull.Value;
                    cmd.Parameters.AddWithValue("@Wid", widVal);

                    // Parse numeric fields using normalization helpers to avoid exceptions due to Persian digits
                    if (!TryParseNormalizedInt(NormalizeDigits(_clothamunt?.Text ?? string.Empty), out int qty))
                        qty = 0;
                    cmd.Parameters.AddWithValue("@Qty", qty);

                    cmd.Parameters.AddWithValue("@clothType", _clothtype?.Text ?? string.Empty);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_price?.Text ?? string.Empty), out decimal pricePer))
                        pricePer = 0m;
                    cmd.Parameters.AddWithValue("@Price", pricePer);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_rakhat?.Text ?? string.Empty), out decimal clothprice))
                        clothprice = 0m;
                    cmd.Parameters.AddWithValue("@clothprice", clothprice);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_totalpaid?.Text ?? string.Empty), out decimal total))
                        total = 0m;
                    cmd.Parameters.AddWithValue("@TotalPrice", total);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_paided?.Text ?? string.Empty), out decimal paid))
                        paid = 0m;
                    cmd.Parameters.AddWithValue("@Paid", paid);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_uppaid?.Text ?? string.Empty), out decimal unpaid))
                        unpaid = 0m;
                    cmd.Parameters.AddWithValue("@unpaid", unpaid);

                    cmd.Parameters.AddWithValue("@OrderDate", _comdate.Value);
                    cmd.Parameters.AddWithValue("@DeliveryDate", _outdate.Value);
                    // if there's no specific status control, default to Pending
                    cmd.Parameters.AddWithValue("@status", "Pending");

                    cmd.ExecuteNonQuery();
                    // Do not refresh grid or clear form from inside the transaction/connection used for inserts.
                    // Refreshing UI should happen after transaction commit to avoid blocking/timeout issues.
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in orders Inserton");
            }
        }
        private int InsertOrder(SqlConnection con, SqlTransaction tran, int customerId)
        {
            string query = @"
    INSERT INTO Orders
    (CustomerID,WorkerId,Quantity,ClothType,
    PricePerPiece,Clothprice,TotalPrice,
    PaidAmount,RemainingAmount,
    EntryDate,DeliveryDate,Status)

    VALUES
    (@CID,@Wid,@Qty,@Cloth,@Price,@ClothPrice,
    @Total,@Paid,@Remain,@Entry,@Delivery,@Status);

    SELECT CAST(SCOPE_IDENTITY() AS INT);
    ";

            using (SqlCommand cmd = new SqlCommand(query, con, tran))
            {
                cmd.Parameters.AddWithValue("@CID", customerId);

                cmd.Parameters.AddWithValue("@Wid",
                    _emplley.SelectedValue ?? (object)DBNull.Value);

                cmd.Parameters.AddWithValue("@Qty",
                    TryParseNormalizedInt(_clothamunt.Text, out int qty) ? qty : 0);

                cmd.Parameters.AddWithValue("@Cloth",
                    _clothtype.Text ?? "");

                cmd.Parameters.AddWithValue("@Price",
                    TryParseNormalizedDecimal(_price.Text, out decimal price) ? price : 0);

                cmd.Parameters.AddWithValue("@ClothPrice",
                    TryParseNormalizedDecimal(_rakhat.Text, out decimal cloth) ? cloth : 0);

                cmd.Parameters.AddWithValue("@Total",
                    TryParseNormalizedDecimal(_totalpaid.Text, out decimal total) ? total : 0);

                cmd.Parameters.AddWithValue("@Paid",
                    TryParseNormalizedDecimal(_paided.Text, out decimal paid) ? paid : 0);

                cmd.Parameters.AddWithValue("@Remain",
                    TryParseNormalizedDecimal(_uppaid.Text, out decimal remain) ? remain : 0);

                cmd.Parameters.AddWithValue("@Entry", _comdate.Value);
                cmd.Parameters.AddWithValue("@Delivery", _outdate.Value);
                cmd.Parameters.AddWithValue("@Status", "Pending");

                object result = cmd.ExecuteScalar();

                return result != null ? Convert.ToInt32(result) : 0;
            }
        }
        //-----------------------------------------------------
        // Button Click Event(اصلي Call کوډ)
        private void _Savebtn_Click_1(object sender, EventArgs e)
        {
            try
            {
                if (!ValidateForm())
                    return;

                using (SqlConnection localCon = new SqlConnection(con.ConnectionString))
                {
                    localCon.Open();

                    using (SqlTransaction tran = localCon.BeginTransaction())
                    {
                        try
                        {
                            // ✅ Step 1 — Insert Customer
                            int customerId = InsertCustomer(localCon, tran);

                            if (customerId <= 0)
                                throw new Exception("Customer insert failed");

                            // ✅ Step 2 — Insert Order (Main Table ⭐⭐⭐)
                            int orderId = InsertOrder(localCon, tran, customerId);

                            if (orderId <= 0)
                                throw new Exception("Order insert failed");

                            // ✅ Step 3 — Insert Measurements (Using OrderID)
                            InsertBodySizeByOrder(localCon, tran, orderId);

                            // ✅ Step 4 — Insert Styles (Using OrderID)
                            InsertStyleByOrder(localCon, tran, orderId);

                            tran.Commit();

                            MessageBox.Show("✅ معلومات ثبت شد!");
                            // 👇 Report فورم خلاص کړه
                            Reportvestload rpt = new Reportvestload(orderId);
                            rpt.ShowDialog();   // که غواړې parent form بند شي نو Show()

                            LoadAllDataToGrid();
                            clearform();
                            incrimentId();
                        }
                        catch (Exception exInner)
                        {
                            try { tran.Rollback(); } catch { }

                            MessageBox.Show(
                                "❌ خطا:\n" + exInner.Message,
                                "Error",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Database Error:\n" + ex.Message);
            }
        }

        private void _save_Click(object sender, EventArgs e)
        {
            _Savebtn_Click_1(sender, e);
        }

        // Update Button Code

        private void _Updatebtn_Click(object sender, EventArgs e)
        {
            if (!ValidateForm())
                return;

            if (string.IsNullOrWhiteSpace(_cid.Text))
            {
                MessageBox.Show("یک ریکارد را انتخاب کن");
                return;
            }

            try
            {
                using (SqlConnection con = new SqlConnection(this.con.ConnectionString))
                {
                    con.Open();

                    using (SqlTransaction tran = con.BeginTransaction())
                    {
                        try
                        {
                            int customerId = Convert.ToInt32(_cid.Text);

                            // ===== Get Latest OrderID =====
                            int orderId = 0;

                            using (SqlCommand cmd = new SqlCommand(
                                "SELECT TOP 1 OrderID FROM Orders WHERE CustomerID=@CID ORDER BY OrderID DESC",
                                con, tran))
                            {
                                cmd.Parameters.AddWithValue("@CID", customerId);
                                object res = cmd.ExecuteScalar();
                                if (res != null)
                                    orderId = Convert.ToInt32(res);
                            }

                            // ================= Customers =================
                            using (SqlCommand cmd = new SqlCommand(@"
                        UPDATE Customers 
                        SET Name=@Name,
                            Phone=@Phone,
                            Address=@Address
                        WHERE CustomerID=@CID", con, tran))
                            {
                                cmd.Parameters.AddWithValue("@CID", customerId);
                                cmd.Parameters.AddWithValue("@Name", _cname.Text ?? "");
                                cmd.Parameters.AddWithValue("@Phone", NormalizeDigits(_cnumber.Text ?? ""));
                                cmd.Parameters.AddWithValue("@Address", _caddres.Text ?? "");

                                cmd.ExecuteNonQuery();
                            }

                            // ================= MeasurementsVest =================
                            using (SqlCommand cmd = new SqlCommand(@"
                        UPDATE MeasurementsVest
                        SET Qad=@Qad,
                            Shana=@Shana,
                            Ekhane=@Ekhane,
                            Baghal=@Baghal,
                            Kamer=@Kamer,
                            Surin=@Surin
                        WHERE OrderID=@OID", con, tran))
                            {
                                cmd.Parameters.AddWithValue("@OID", orderId);
                                cmd.Parameters.AddWithValue("@Qad", NormalizeDigits(_qade.Text));
                                cmd.Parameters.AddWithValue("@Shana", NormalizeDigits(_shane.Text));
                                cmd.Parameters.AddWithValue("@Ekhane", NormalizeDigits(_ekhan.Text));
                                cmd.Parameters.AddWithValue("@Baghal", NormalizeDigits(_baghal.Text));
                                cmd.Parameters.AddWithValue("@Kamer", NormalizeDigits(_kamer.Text));
                                cmd.Parameters.AddWithValue("@Surin", NormalizeDigits(_sureen.Text));

                                cmd.ExecuteNonQuery();
                            }

                            // ================= StylesVest =================
                            using (SqlCommand cmd = new SqlCommand(@"
                        UPDATE StylesVest
                        SET Shana=@Shana,
                            Ekhan=@Ekhan,
                            PocketType=@Pocket,
                            ButtonStyle=@Button
                        WHERE OrderID=@OID", con, tran))
                            {
                                cmd.Parameters.AddWithValue("@OID", orderId);
                                cmd.Parameters.AddWithValue("@Shana", NormalizeDigits(_shane.Text));
                                cmd.Parameters.AddWithValue("@Ekhan", _sekhan.Text);
                                cmd.Parameters.AddWithValue("@Pocket", _sjeb.Text);
                                cmd.Parameters.AddWithValue("@Button", _sbutton.Text);

                                cmd.ExecuteNonQuery();
                            }

                            // ================= Orders =================
                            using (SqlCommand cmd = new SqlCommand(@"
                        UPDATE Orders
                        SET WorkerId=@Wid,
                            Quantity=@Qty,
                            ClothType=@Cloth,
                            PricePerPiece=@Price,
                            Clothprice=@ClothPrice,
                            TotalPrice=@Total,
                            PaidAmount=@Paid,
                            RemainingAmount=@Remain,
                            EntryDate=@EntryDate,
                            DeliveryDate=@DeliveryDate
                        WHERE OrderID=@OID", con, tran))
                            {
                                cmd.Parameters.AddWithValue("@OID", orderId);
                                cmd.Parameters.AddWithValue("@Wid", _emplley.SelectedValue ?? (object)DBNull.Value);

                                int qty = int.TryParse(NormalizeDigits(_clothamunt.Text), out int q) ? q : 0;
                                decimal price = decimal.TryParse(NormalizeDigits(_price.Text), out decimal p) ? p : 0;
                                decimal total = decimal.TryParse(NormalizeDigits(_totalpaid.Text), out decimal t) ? t : 0;
                                decimal paid = decimal.TryParse(NormalizeDigits(_paided.Text), out decimal pd) ? pd : 0;
                                decimal clothprice = decimal.TryParse(NormalizeDigits(_rakhat.Text), out decimal cp) ? cp : 0;
                                decimal remain = decimal.TryParse(NormalizeDigits(_uppaid.Text), out decimal r) ? r : 0;

                                cmd.Parameters.AddWithValue("@Qty", qty);
                                cmd.Parameters.AddWithValue("@Cloth", _clothtype.Text);
                                cmd.Parameters.AddWithValue("@Price", price);
                                cmd.Parameters.AddWithValue("@ClothPrice", clothprice);
                                cmd.Parameters.AddWithValue("@Total", total);
                                cmd.Parameters.AddWithValue("@Paid", paid);
                                cmd.Parameters.AddWithValue("@Remain", remain);
                                cmd.Parameters.AddWithValue("@EntryDate", _comdate.Value);
                                cmd.Parameters.AddWithValue("@DeliveryDate", _outdate.Value);

                                cmd.ExecuteNonQuery();
                            }

                            tran.Commit();

                            MessageBox.Show("معلومات تازه شد ✅");

                            LoadAllDataToGrid();
                            clearform();
                        }
                        catch (Exception ex)
                        {
                            tran.Rollback();
                            MessageBox.Show("Update Error ❌\n" + ex.Message);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Database Error:\n" + ex.Message);
            }
        }

        private void _update_Click(object sender, EventArgs e)
        {
            _Updatebtn_Click(sender, e);
        }



        // Delete Button Code

        private void _Deletebtn_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_cid.Text))
                return;
            if (MessageBox.Show(
               "آ؟\nمطمین استین مشتری حذف شود!",
               "تایید",
               MessageBoxButtons.YesNo,
               MessageBoxIcon.Warning) != DialogResult.Yes)
            {
                return;
            }

            try
            {
                using (SqlConnection con = new SqlConnection(this.con.ConnectionString))
                {
                    con.Open(); string query = "DELETE FROM Customers WHERE CustomerID=@CID";
                    using (SqlCommand cmd = new SqlCommand(query, con))
                    {
                        cmd.Parameters.AddWithValue("@CID", _cid.Text);
                        cmd.ExecuteNonQuery();
                    }
                    MessageBox.Show("✅ مشتری حذف شد!");
                    LoadAllDataToGrid(); clearform();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Delete Error:\n" + ex.Message);
            }
        }

        private void _delete_Click_1(object sender, EventArgs e)
        {
            _Deletebtn_Click(sender, e);
        }

        //Searching

        private void _txtSearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection con = new SqlConnection(this.con.ConnectionString))
                {
                    string query = @"
            SELECT 
                c.CustomerID,
                c.Name AS CustomerName,
                c.Phone,
                c.Address,

                m.Qad,
                m.Ekhane,
                m.Shana,
                m.Baghal,
                m.Kamer,
                m.Surin,

                s.Shana AS StyleShana,
                s.Ekhan,
                s.PocketType,
                s.ButtonStyle,
                s.Notes,

                o.OrderID,
                o.Quantity,
                o.ClothType,
                o.PricePerPiece,
                o.TotalPrice,
                o.Clothprice,
                o.PaidAmount,
                o.RemainingAmount,
                o.EntryDate,
                o.DeliveryDate,

                w. WorkerName AS WorkerName

            FROM Customers c
            LEFT JOIN Orders o ON c.CustomerID = o.CustomerID
            LEFT JOIN MeasurementsVest m ON o.OrderID = m.OrderID
            LEFT JOIN StylesVest s ON o.OrderID = s.OrderID
            LEFT JOIN Workers w ON o.WorkerId = w.WorkerId

            WHERE 
                
            o.ClothType = N'کورتی'
                AND (
                    c.Name LIKE @search
                    OR c.Phone LIKE @search
                    OR CAST(c.CustomerID AS NVARCHAR) LIKE @search
                )
               

            ORDER BY o.OrderID DESC";

                    using (SqlDataAdapter da = new SqlDataAdapter(query, con))
                    {
                        da.SelectCommand.Parameters.AddWithValue("@search", _search.Text.Trim() + "%");

                        DataTable dt = new DataTable();
                        da.Fill(dt);

                        _ClothedataGridView.DataSource = dt;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Search Error:\n" + ex.Message);
            }
        }

        private void _search_TextChanged(object sender, EventArgs e)
        {
            _txtSearch_TextChanged(sender, e);
        }


        //--------------------------------------------
        // (تعداد × قيمت + رخت)

        private void CalculateJumla()
        {
            try
            {
                int tedad = string.IsNullOrEmpty(_clothamunt.Text)
                    ? 0 : Convert.ToInt32(_clothamunt.Text);
                decimal qemat = string.IsNullOrEmpty(_price.Text)
                    ? 0 : Convert.ToDecimal(_price.Text);
                decimal rakht = string.IsNullOrEmpty(_rakhat.Text)
                    ? 0 : Convert.ToDecimal(_rakhat.Text);
                decimal jumla = (tedad * qemat) + rakht;
                _totalpaid.Text = jumla.ToString();
            }
            catch
            {
                _totalpaid.Text = "0";
            }
        }

        private void _clothamunt_TextChanged(object sender, EventArgs e)
        {
            CalculateJumla();
        }

        private void _price_TextChanged(object sender, EventArgs e)
        {
            CalculateJumla();
        }

        private void _rakhat_TextChanged(object sender, EventArgs e)
        {
            CalculateJumla();
        }
        



        // (جمله - وصول)
        private void txtWasool_TextChanged(object sender, EventArgs e)
        {
            try
            {
                decimal jumla = string.IsNullOrEmpty(_totalpaid.Text)
                    ? 0 : Convert.ToDecimal(_totalpaid.Text);
                decimal wasool = string.IsNullOrEmpty(_paided.Text)
                    ? 0 : Convert.ToDecimal(_paided.Text);
                decimal baqaya = jumla - wasool;
                _uppaid.Text = baqaya.ToString();
            }
            catch
            {
                _uppaid.Text = "0";
            }
        }

    
        private void _paided_TextChanged(object sender, EventArgs e)
        {
            txtWasool_TextChanged(sender, e);
        }


        private void _clothamunt_Click(object sender, EventArgs e)
        {

        }

        private void _price_Click(object sender, EventArgs e)
        {
           // CalculateJumla();
        }

        private void _rakhat_Click(object sender, EventArgs e)
        {
            //CalculateJumla();
        }

        private void _paided_Click(object sender, EventArgs e)
        {

        }


    }
}
