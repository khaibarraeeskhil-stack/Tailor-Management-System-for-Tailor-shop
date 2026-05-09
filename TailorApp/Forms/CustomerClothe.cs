using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Windows.Forms;
using MaterialSkin.Controls; // MaterialSkin
using MetroFramework.Forms; // Metro
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using TailorApp.Reports;

using System.Data.SqlClient; // Added for SqlConnection
namespace TailorApp.Forms
{
    public partial class CustomerClothe : UserControl
    {
        private SqlConnection con;
        public CustomerClothe()
        {
            InitializeComponent();
            // initialize connection here to avoid early SqlClient type init
            con = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=TailorsDBs;Integrated Security=True;Encrypt=False");
            this.DoubleBuffered = true;
        }

        //===================================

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

        //------------------------------------
        //AnchorStyles filling section
        void EkhanStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.YaqanStyles", con))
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
        //------------------------------------------------------
        void cofeStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.KafStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _skup.DisplayMember = "Name"; // ښکارې نوم
                    _skup.ValueMember = "Id"; // اصلي ID
                    _skup.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Coffe styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void AstenStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.AstinStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sasten.DisplayMember = "Name"; // ښکارې نوم
                    _sasten.ValueMember = "Id"; // اصلي ID
                    _sasten.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Asten styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void DahnAstenStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.DhanAstinStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sdhanasten.DisplayMember = "Name"; // ښکارې نوم
                    _sdhanasten.ValueMember = "Id"; // اصلي ID
                    _sdhanasten.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading DhanAsten styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void DamanStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.DamanStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sdaman.DisplayMember = "Name"; // ښکارې نوم
                    _sdaman.ValueMember = "Id"; // اصلي ID
                    _sdaman.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Daman styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void frontpoketStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.FPocketTypeStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _jebrow.DisplayMember = "Name"; // ښکارې نوم
                    _jebrow.ValueMember = "Id"; // اصلي ID
                    _jebrow.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Front pocket styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void SidepoketStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.SPocketTypeStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sjebbaghal.DisplayMember = "Name"; // ښکارې نوم
                    _sjebbaghal.ValueMember = "Id"; // اصلي ID
                    _sjebbaghal.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Side pocket styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void DarazipatiStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.DarazipatiStyle", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sdarazipaty.DisplayMember = "Name"; // ښکارې نوم
                    _sdarazipaty.ValueMember = "Id"; // اصلي ID
                    _sdarazipaty.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Darazipati styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void ZakhametpatiStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.ZakhamtptiStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _sbrpatiy.DisplayMember = "Name"; // ښکارې نوم
                    _sbrpatiy.ValueMember = "Id"; // اصلي ID
                    _sbrpatiy.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Zakhametpati styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void buttonStylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.ButtonStyles", con))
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
                MessageBox.Show("Database error while loading Button styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void Salaytylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.SalayStyles", con))
                {
                    DataTable dt = new DataTable();
                    da.Fill(dt);
                    _ssalay.DisplayMember = "Name"; // ښکارې نوم
                    _ssalay.ValueMember = "Id"; // اصلي ID
                    _ssalay.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Salay styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        //------------------------------------------------------
        void Shaneytylefill()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [Id], [Name] FROM dbo.ShaneStyles", con))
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
                MessageBox.Show("Database error while loading Shane styles:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT ClothTypeID, TypeName FROM dbo.ClothTypes where TypeName=N'لباس'", con))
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
        void Tumbanpoket()
        {
            try
            {
                using (SqlDataAdapter da = new SqlDataAdapter("SELECT [TID]\r\n,[TName]\r\n  FROM [dbo].[Tubanpoket]", con))
                {
                    DataTable dt = new DataTable();

                    da.Fill(dt);

                    _jebtumban.DisplayMember = "TName"; // ښکارې نوم
                    _jebtumban.ValueMember = "TID"; // اصلي ID
                    _jebtumban.DataSource = dt;
                }
            }
            catch (SqlException ex)
            {
                MessageBox.Show("Database error while loading Tubanpoket:\n" + ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //----------------------------------
        //===================================
        private void cleartext()
        {
            _cname.PlaceholderText = string.Empty;
            _cnumber.PlaceholderText = string.Empty;
            _caddres.PlaceholderText = string.Empty;
            //----------------------
            _qade.PlaceholderText = string.Empty;
            _aseten.PlaceholderText = string.Empty;
            _shane.PlaceholderText = string.Empty;
            _ekhan.PlaceholderText = string.Empty;
            _chatiy.PlaceholderText = string.Empty;
            _baghal.PlaceholderText = string.Empty;
            _daman.PlaceholderText = string.Empty;
            _qadetumban.PlaceholderText = string.Empty;
            _pache.PlaceholderText = string.Empty;
            _qule.PlaceholderText = string.Empty;
            _brtuban.PlaceholderText = string.Empty;
            // _jebtumban.SelectedIndex = -1;

           
            _clothamunt.PlaceholderText = string.Empty;
           // _clothtype.SelectedIndex = -1;
            _price.PlaceholderText = string.Empty;
            _rakhat.PlaceholderText = string.Empty;
            _total.PlaceholderText = string.Empty;
            _paied.PlaceholderText = string.Empty;
            _unpaid.PlaceholderText = string.Empty;
          
        }

        private void CustomerClothe_Load(object sender, EventArgs e)
        {
            _ClothedataGridView.ColumnHeadersDefaultCellStyle.Font =
                           new Font("Segoe UI", 10, FontStyle.Bold);
            _ClothedataGridView.EnableHeadersVisualStyles = false;
            //Style loadig
            EkhanStylefill();
            Salaytylefill();
            buttonStylefill();
            ZakhametpatiStylefill();
            DarazipatiStylefill();
            SidepoketStylefill();
            frontpoketStylefill();
            DamanStylefill();
            DahnAstenStylefill();
            AstenStylefill();
            cofeStylefill();
            Shaneytylefill();
            Tumbanpoket();

            incrimentId();

            LoadWorkers();
            Clothtypes();

            LoadAllDataToGrid();
            buttonenbledfalse();
            clearform();
            cleartext();
        }
        //--------------------------------
        //Load Method د DataGridView لپاره

        //دا Method په خپل Form کې اضافه کړه:
        private void LoadAllDataToGrid()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                    string query = @"
SELECT 
    c.CustomerID,
    c.Name,
    c.Phone,
    c.Address,

    m.Qad,
    m.Asteen,
    m.Shana,
    m.Ekhn,
    m.Baghal,
    m.Daman,
    m.chahti,
    m.QadTamaban,
    m.Pajha,
    m.Qol,
    m.Bartamban,
    m.tumbanpoket,

    s.Ekhan,
    s.Cofe,
    s.Asteen AS StyleAsteen,
    s.DahanAsteen,
    s.Shana AS StyleShana,
    s.DamanType,
    s.SidePocketType,
    s.FrontPocketType,
    s.ButtonStyle,
    s.SalayType,
    s.darzipaty,
    s.zkhamtpatyType,
    s.Notes,

    w.WorkerName,
    o.Quantity,
    o.ClothType,
    o.PricePerPiece,
    o.Clothprice,
    o.TotalPrice,
    o.PaidAmount,
    o.RemainingAmount,
    o.EntryDate,
    o.DeliveryDate,
    o.Status

FROM Customers c
LEFT JOIN Orders o ON c.CustomerID = o.CustomerID
LEFT JOIN Measurements m ON o.OrderID = m.OrderID
LEFT JOIN Styles s ON o.OrderID = s.OrderID
LEFT JOIN Workers w ON o.WorkerId = w.WorkerId

WHERE o.ClothType = N'لباس'

ORDER BY c.CustomerID DESC";

                    using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
                    {
                        da.SelectCommand.CommandTimeout = 60;

                        DataTable dt = new DataTable();
                        da.Fill(dt);
                        _ClothedataGridView.DataSource = dt;

                        // ============================
                        //   Column Header نومونه (دري)
                        // ============================

                        _ClothedataGridView.Columns["CustomerID"].HeaderText = "شماره مشتری";
                        _ClothedataGridView.Columns["Name"].HeaderText = "نام مشتری";
                        _ClothedataGridView.Columns["Phone"].HeaderText = "شماره تماس";
                        _ClothedataGridView.Columns["Address"].HeaderText = "آدرس";

                        // Measurements
                        _ClothedataGridView.Columns["Qad"].HeaderText = "قد";
                        _ClothedataGridView.Columns["Asteen"].HeaderText = "آستین";
                        _ClothedataGridView.Columns["Shana"].HeaderText = "شانه";
                        _ClothedataGridView.Columns["Ekhn"].HeaderText = "یخن";
                        _ClothedataGridView.Columns["Baghal"].HeaderText = "بغل";
                        _ClothedataGridView.Columns["Daman"].HeaderText = "دامن";
                        _ClothedataGridView.Columns["chahti"].HeaderText = "چاتی";
                        _ClothedataGridView.Columns["QadTamaban"].HeaderText = "قد تنبان";
                        _ClothedataGridView.Columns["Pajha"].HeaderText = "پاچه";
                        _ClothedataGridView.Columns["Qol"].HeaderText = "قول";
                        _ClothedataGridView.Columns["Bartamban"].HeaderText = "بر تنبان";
                        _ClothedataGridView.Columns["tumbanpoket"].HeaderText = "پاکت تنبان";

                        // Styles
                        _ClothedataGridView.Columns["Ekhan"].HeaderText = "نوع یخن";
                        _ClothedataGridView.Columns["Cofe"].HeaderText = "کوف";
                        _ClothedataGridView.Columns["StyleAsteen"].HeaderText = "مدل آستین";
                        _ClothedataGridView.Columns["DahanAsteen"].HeaderText = "دهان آستین";
                        _ClothedataGridView.Columns["StyleShana"].HeaderText = "مدل شانه";
                        _ClothedataGridView.Columns["DamanType"].HeaderText = "نوع دامن";
                        _ClothedataGridView.Columns["SidePocketType"].HeaderText = "پاکت بغل";
                        _ClothedataGridView.Columns["FrontPocketType"].HeaderText = "پاکت جلو";
                        _ClothedataGridView.Columns["ButtonStyle"].HeaderText = "مدل دکمه";
                        _ClothedataGridView.Columns["SalayType"].HeaderText = "نوع سلای";
                        _ClothedataGridView.Columns["darzipaty"].HeaderText = "درزی پاتی";
                        _ClothedataGridView.Columns["zkhamtpatyType"].HeaderText = "زخم پاتی";
                        _ClothedataGridView.Columns["Shana"].HeaderText = "شانه";
                        _ClothedataGridView.Columns["Notes"].HeaderText = "یادداشت";

                        // Orders
                        _ClothedataGridView.Columns["WorkerName"].HeaderText = "نام کارگر";
                        // _DgvStyles.Columns["WorkerId"].HeaderText = "کارگر";
                        _ClothedataGridView.Columns["Quantity"].HeaderText = "تعداد";
                        _ClothedataGridView.Columns["ClothType"].HeaderText = "نوع پارچه";
                        _ClothedataGridView.Columns["PricePerPiece"].HeaderText = "قیمت فی عدد";
                        _ClothedataGridView.Columns["Clothprice"].HeaderText = "قیمت پارچه";
                        _ClothedataGridView.Columns["TotalPrice"].HeaderText = "قیمت مجموعی";
                        _ClothedataGridView.Columns["PaidAmount"].HeaderText = "مبلغ پرداخت شده";
                        _ClothedataGridView.Columns["RemainingAmount"].HeaderText = "باقی مانده";
                        _ClothedataGridView.Columns["EntryDate"].HeaderText = "تاریخ ثبت";
                        _ClothedataGridView.Columns["DeliveryDate"].HeaderText = "تاریخ تحویل";
                        _ClothedataGridView.Columns["Status"].HeaderText = "حالت";
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Grid Load Error: " + ex.Message);
            }
        }

        //---------------------------------
        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex < 0) return; DataGridViewRow row = _ClothedataGridView.Rows[e.RowIndex];
                string GetCell(string name)
                {
                    if (_ClothedataGridView.Columns.Contains(name))
                    {
                        var v = row.Cells[name].Value;
                        return v?.ToString() ?? string.Empty;
                    }
                    return string.Empty;
                }
                // ===== Customers Table =====
                // _cusID.Text = row.Cells["CustomerID"].Value?.ToString();
                _cname.Text = row.Cells["Name"].Value?.ToString();
                _cnumber.Text = row.Cells["Phone"].Value?.ToString();
                _caddres.Text = row.Cells["Address"].Value?.ToString();
                // ===== Measurements Table =====
                _qade.Text = row.Cells["Qad"].Value?.ToString();
                _qadetumban.Text = row.Cells["QadTamaban"].Value?.ToString();
                _aseten.Text = row.Cells["Asteen"].Value?.ToString();
                _shane.Text = row.Cells["Shana"].Value?.ToString();
                _ekhan.Text = row.Cells["Ekhn"].Value?.ToString();
                _baghal.Text = row.Cells["Baghal"].Value?.ToString();
                _daman.Text = row.Cells["Daman"].Value?.ToString();
                _chatiy.Text = row.Cells["chahti"].Value?.ToString();
                _pache.Text = row.Cells["Pajha"].Value?.ToString();
                _qule.Text = row.Cells["Qol"].Value?.ToString();
                _brtuban.Text = row.Cells["Bartamban"].Value?.ToString();
                _jebtumban.Text = row.Cells["tumbanpoket"].Value?.ToString();
                // ===== Styles Table =====
                _sekhan.Text = row.Cells["Ekhan"].Value?.ToString();
                _skup.Text = row.Cells["Cofe"].Value?.ToString();
                _sasten.Text = row.Cells["StyleAsteen"].Value?.ToString();
                _sdhanasten.Text = row.Cells["DahanAsteen"].Value?.ToString();
                _sdaman.Text = row.Cells["DamanType"].Value?.ToString();
                _sjebbaghal.Text = row.Cells["SidePocketType"].Value?.ToString();
                _jebrow.Text = row.Cells["FrontPocketType"].Value?.ToString();
                _sbutton.Text = row.Cells["ButtonStyle"].Value?.ToString();
                _ssalay.Text = row.Cells["SalayType"].Value?.ToString();
                _sdarazipaty.Text = row.Cells["darzipaty"].Value?.ToString();
                _sbrpatiy.Text = row.Cells["zkhamtpatyType"].Value?.ToString();
                _sshane.Text = row.Cells["Shana"].Value?.ToString();
                _note.Text = row.Cells["Notes"].Value?.ToString();
                // ===== Orders Table =====

                //  _empname.Text = row.Cells["WorkerId"].Value?.ToString();
                _clothamunt.Text = row.Cells["Quantity"].Value?.ToString();
                _clothtype.Text = row.Cells["ClothType"].Value?.ToString();
                _price.Text = row.Cells["PricePerPiece"].Value?.ToString();
                _rakhat.Text = row.Cells["Clothprice"].Value?.ToString();
                _total.Text = row.Cells["TotalPrice"].Value?.ToString();
                _paied.Text = row.Cells["PaidAmount"].Value?.ToString();
                _unpaid.Text = row.Cells["RemainingAmount"].Value?.ToString();
                //_clcunpaidtotal.Text = row.Cells["RemainingAmount"].Value?.ToString();
                if (DateTime.TryParse(row.Cells["EntryDate"].Value?.ToString(), out DateTime od))
                    _comdate.Value = od;
                if (DateTime.TryParse(row.Cells["DeliveryDate"].Value?.ToString(), out DateTime dd))
                    _outdate.Value = dd;
                // Set the ID from the selected row so update/delete know which record to act on
                _cid.Text = row.Cells["CustomerID"].Value?.ToString();
                _emplley.Text = GetCell("WorkerName");
               // buttonenbledtrue();
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Row Select Error: " + ex.Message);
            }
        }
        private void _ClothedataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            dataGridView1_CellClick(sender,e);
            buttonenbledtrue();
        }
        //--------------------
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

            if (!TryParseNormalizedDecimal(_total.Text, out _))
            {
                MessageBox.Show("قیمت مجموعی باید عدد باشد");
                _total.Focus();
                return false;
            }

            if (!TryParseNormalizedDecimal(_paied.Text, out _))
            {
                MessageBox.Show("مبلغ پرداخت‌شده باید عدد باشد");
                _paied.Focus();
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

        //--------------------------------------------------------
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

        private void InsertBodySize(SqlConnection con, SqlTransaction tran, int orderId)
        {
            try
            {
                string query = @"INSERT INTO [dbo].[Measurements]
       ([OrderID],[Qad],[Asteen],[Shana],[Ekhn],[Baghal],[Daman],[chahti],
        [QadTamaban],[Pajha],[Qol],[Bartamban],[tumbanpoket])
       VALUES 
       (@OID,@Qad,@Asteen,@Shana,@Ekhan,@Baghal,@Daman,@chhati,
        @qadTamban,@pajha,@qol,@Bartamban,@tumbanpoket)";

                using (SqlCommand cmd = new SqlCommand(query, con, tran))
                {
                    cmd.Parameters.AddWithValue("@OID", orderId);

                    cmd.Parameters.AddWithValue("@Qad", NormalizeDigits(_qade?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@Asteen", NormalizeDigits(_aseten?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@Shana", NormalizeDigits(_shane?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@Ekhan", NormalizeDigits(_ekhan?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@Baghal", NormalizeDigits(_baghal?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@Daman", NormalizeDigits(_daman?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@chhati", NormalizeDigits(_chatiy?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@qadTamban", NormalizeDigits(_qadetumban?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@pajha", NormalizeDigits(_pache?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@qol", NormalizeDigits(_qule?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@Bartamban", NormalizeDigits(_brtuban?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@tumbanpoket", NormalizeDigits(_jebtumban?.Text ?? ""));

                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Measurements Insert Error:\n" + ex.Message);
            }
        }
        

        //-------------------------------------------
        // Insert Styles Method(سټایل Table)

        private void InsertStyle(SqlConnection con, SqlTransaction tran, int orderId)
        {
            try
            {
                string query = @"INSERT INTO [dbo].[Styles]
       ([OrderID],[Ekhan],[Cofe],[Asteen],[DahanAsteen],[Shana],
        [DamanType],[SidePocketType],[FrontPocketType],
        [ButtonStyle],[SalayType],[darzipaty],[zkhamtpatyType],[Notes])
       VALUES 
       (@OID,@Ekhan,@cofe,@Asten,@Dasten,@shana,
        @DamanType,@SPT,@FPT,@ButtonS,@SalayT,@DarPT,@ZkhPT,@Notes)";

                using (SqlCommand cmd = new SqlCommand(query, con, tran))
                {
                    cmd.Parameters.AddWithValue("@OID", orderId);

                    cmd.Parameters.AddWithValue("@Ekhan", _sekhan?.Text ?? "");
                    cmd.Parameters.AddWithValue("@cofe", _skup?.Text ?? "");
                    cmd.Parameters.AddWithValue("@Asten", _sasten?.Text ?? "");
                    cmd.Parameters.AddWithValue("@Dasten", _sdhanasten?.Text ?? "");
                    cmd.Parameters.AddWithValue("@shana", NormalizeDigits(_sshane?.Text ?? ""));
                    cmd.Parameters.AddWithValue("@DamanType", _sdaman?.Text ?? "");
                    cmd.Parameters.AddWithValue("@SPT", _sjebbaghal?.Text ?? "");
                    cmd.Parameters.AddWithValue("@FPT", _jebrow?.Text ?? "");
                    cmd.Parameters.AddWithValue("@ButtonS", _sbutton?.Text ?? "");
                    cmd.Parameters.AddWithValue("@SalayT", _ssalay?.Text ?? "");
                    cmd.Parameters.AddWithValue("@DarPT", _sdarazipaty?.Text ?? "");
                    cmd.Parameters.AddWithValue("@ZkhPT", _sbrpatiy?.Text ?? "");
                    cmd.Parameters.AddWithValue("@Notes", _note?.Text ?? "");

                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Styles Insert Error:\n" + ex.Message);
            }
        }

        //---------------------------------------------
        //Insert Accounts Method(حساب Table)


        private int InsertAccount(SqlConnection con, SqlTransaction tran, int customerId)
        {
            try
            {
                string query = @"INSERT INTO [dbo].[Orders]
       ([CustomerID],[WorkerId],[Quantity],[ClothType],[PricePerPiece],
        [Clothprice],[TotalPrice],[PaidAmount],[RemainingAmount],
        [EntryDate],[DeliveryDate],[Status])
        VALUES (@CID,@Wid,@Qty,@clothType,@Price,@clothprice,
        @TotalPrice,@Paid,@unpaid,@OrderDate,@DeliveryDate,@status);
        SELECT CAST(SCOPE_IDENTITY() AS int);";

                using (SqlCommand cmd = new SqlCommand(query, con, tran))
                {
                    cmd.CommandTimeout = 120;

                    cmd.Parameters.AddWithValue("@CID", customerId);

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

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_total?.Text ?? string.Empty), out decimal total))
                        total = 0m;
                    cmd.Parameters.AddWithValue("@TotalPrice", total);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_paied?.Text ?? string.Empty), out decimal paid))
                        paid = 0m;
                    cmd.Parameters.AddWithValue("@Paid", paid);

                    if (!TryParseNormalizedDecimal(NormalizeDigits(_unpaid?.Text ?? string.Empty), out decimal unpaid))
                        unpaid = 0m;
                    cmd.Parameters.AddWithValue("@unpaid", unpaid);

                    cmd.Parameters.AddWithValue("@OrderDate", _comdate.Value);
                    cmd.Parameters.AddWithValue("@DeliveryDate", _outdate.Value);
                    cmd.Parameters.AddWithValue("@status", "Pending");

                    // 👇 VERY IMPORTANT - RETURN NEW ORDER ID
                    object result = cmd.ExecuteScalar();

                    if (result != null && int.TryParse(result.ToString(), out int newOrderId))
                        return newOrderId;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Order Insert: " + ex.Message);
            }

            return 0;

        }

        // Button Click Event(اصلي Call کوډ)
        private void _Savebtn_Click(object sender, EventArgs e)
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
                            // 1️⃣ Insert Customer
                            int newCustomerId = InsertCustomer(localCon, tran);

                            if (newCustomerId <= 0)
                                throw new Exception("Customer insert failed.");

                            // 2️⃣ Insert Order FIRST
                            int newOrderId = InsertAccount(localCon, tran, newCustomerId);

                            if (newOrderId <= 0)
                                throw new Exception("Order insert failed.");

                            // 3️⃣ Insert Measurements with OrderID
                            InsertBodySize(localCon, tran, newOrderId);

                            // 4️⃣ Insert Styles with OrderID
                            InsertStyle(localCon, tran, newOrderId);

                            tran.Commit();

                            MessageBox.Show("✅ معلومات ثبت شد!");

                            // 👇 Report فورم خلاص کړه
                            ReportClothload rpt = new ReportClothload(newOrderId);
                            rpt.ShowDialog();   // که غواړې parent form بند شي نو Show()

                            LoadAllDataToGrid();
                            clearform();
                            incrimentId();
                        }
                        catch (Exception exInner)
                        {
                            try { tran.Rollback(); } catch { }

                            MessageBox.Show("❌ خطا:\n" + exInner.Message,
                                "Transaction Error",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Unexpected error:\n" + ex.Message,
                    "System Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }
        private void _save_Click(object sender, EventArgs e)
        {
            _Savebtn_Click(sender, e);
        }


        //------------------------------------
        //update
        private void _update_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(_cid.Text))
                {
                    MessageBox.Show("حتمی است ID");
                    _cid.Focus();
                    return;
                }

                if (!int.TryParse(NormalizeDigits(_cid.Text.Trim()), out int customerId))
                {
                    MessageBox.Show("نامعتبر مشتری ID");
                    return;
                }

                if (!ValidateForm())
                    return;

                using (SqlConnection localCon = new SqlConnection(con.ConnectionString))
                {
                    localCon.Open();

                    using (SqlTransaction tran = localCon.BeginTransaction())
                    {
                        try
                        {
                            // 1️⃣ Update Customer
                            using (SqlCommand cmd = new SqlCommand(
                                @"UPDATE Customers 
                          SET Name=@Name, Phone=@Phone, Address=@Address 
                          WHERE CustomerID=@CID", localCon, tran))
                            {
                                cmd.Parameters.AddWithValue("@CID", customerId);
                                cmd.Parameters.AddWithValue("@Name", _cname.Text ?? "");
                                cmd.Parameters.AddWithValue("@Phone", NormalizeDigits(_cnumber.Text ?? ""));
                                cmd.Parameters.AddWithValue("@Address", _caddres.Text ?? "");
                                cmd.ExecuteNonQuery();
                            }

                            // 2️⃣ Get Latest OrderID
                            int orderId = 0;

                            using (SqlCommand cmd = new SqlCommand(
                                "SELECT TOP 1 OrderID FROM Orders WHERE CustomerID=@CID ORDER BY OrderID DESC",
                                localCon, tran))
                            {
                                cmd.Parameters.AddWithValue("@CID", customerId);
                                object result = cmd.ExecuteScalar();

                                if (result != null)
                                    orderId = Convert.ToInt32(result);
                            }

                            // 3️⃣ If no order → create new one
                            if (orderId == 0)
                            {
                                orderId = InsertAccount(localCon, tran, customerId);
                            }
                            else
                            {
                                // 4️⃣ Update Order
                                using (SqlCommand cmd = new SqlCommand(
                                    @"UPDATE Orders SET 
                                WorkerId=@Wid,
                                Quantity=@Qty,
                                ClothType=@ClothType,
                                PricePerPiece=@Price,
                                Clothprice=@ClothPrice,
                                TotalPrice=@Total,
                                PaidAmount=@Paid,
                                RemainingAmount=@Remain,
                                EntryDate=@Entry,
                                DeliveryDate=@Delivery,
                                Status=@Status
                              WHERE OrderID=@OID", localCon, tran))
                                {
                                    cmd.Parameters.AddWithValue("@OID", orderId);
                                    cmd.Parameters.AddWithValue("@Wid", _emplley.SelectedValue ?? (object)DBNull.Value);
                                    cmd.Parameters.AddWithValue("@Qty", int.TryParse(_clothamunt.Text, out int q) ? q : 0);
                                    cmd.Parameters.AddWithValue("@ClothType", _clothtype.Text ?? "");
                                    cmd.Parameters.AddWithValue("@Price", decimal.TryParse(_price.Text, out decimal p) ? p : 0);
                                    cmd.Parameters.AddWithValue("@ClothPrice", decimal.TryParse(_rakhat.Text, out decimal cp) ? cp : 0);
                                    cmd.Parameters.AddWithValue("@Total", decimal.TryParse(_total.Text, out decimal t) ? t : 0);
                                    cmd.Parameters.AddWithValue("@Paid", decimal.TryParse(_paied.Text, out decimal pd) ? pd : 0);
                                    cmd.Parameters.AddWithValue("@Remain", decimal.TryParse(_unpaid.Text, out decimal rm) ? rm : 0);
                                    cmd.Parameters.AddWithValue("@Entry", _comdate.Value);
                                    cmd.Parameters.AddWithValue("@Delivery", _outdate.Value);
                                    cmd.Parameters.AddWithValue("@Status", "Pending");

                                    cmd.ExecuteNonQuery();
                                }
                            }

                            // 5️⃣ Update or Insert Measurements
                            using (SqlCommand cmd = new SqlCommand(
                                @"UPDATE Measurements SET 
                            Qad=@Qad,
                            Asteen=@Asteen,
                            Shana=@Shana,
                            Ekhn=@Ekhn,
                            Baghal=@Baghal,
                            Daman=@Daman,
                            chahti=@Chhati,
                            QadTamaban=@QadT,
                            Pajha=@Pajha,
                            Qol=@Qol,
                            Bartamban=@BarT,
                            tumbanpoket=@Tumban
                          WHERE OrderID=@OID", localCon, tran))
                            {
                                cmd.Parameters.AddWithValue("@OID", orderId);
                                cmd.Parameters.AddWithValue("@Qad", NormalizeDigits(_qade.Text));
                                cmd.Parameters.AddWithValue("@Asteen", NormalizeDigits(_aseten.Text));
                                cmd.Parameters.AddWithValue("@Shana", NormalizeDigits(_shane.Text));
                                cmd.Parameters.AddWithValue("@Ekhn", NormalizeDigits(_ekhan.Text));
                                cmd.Parameters.AddWithValue("@Baghal", NormalizeDigits(_baghal.Text));
                                cmd.Parameters.AddWithValue("@Daman", NormalizeDigits(_daman.Text));
                                cmd.Parameters.AddWithValue("@Chhati", NormalizeDigits(_chatiy.Text));
                                cmd.Parameters.AddWithValue("@QadT", NormalizeDigits(_qadetumban.Text));
                                cmd.Parameters.AddWithValue("@Pajha", NormalizeDigits(_pache.Text));
                                cmd.Parameters.AddWithValue("@Qol", NormalizeDigits(_qule.Text));
                                cmd.Parameters.AddWithValue("@BarT", NormalizeDigits(_brtuban.Text));
                                cmd.Parameters.AddWithValue("@Tumban", NormalizeDigits(_jebtumban.Text));

                                if (cmd.ExecuteNonQuery() == 0)
                                    InsertBodySize(localCon, tran, orderId);
                            }

                            // 6️⃣ Update or Insert Styles
                            using (SqlCommand cmd = new SqlCommand(
                                @"UPDATE Styles SET 
                            Ekhan=@Ekhan,
                            Cofe=@Cofe,
                            Asteen=@Asteen,
                            DahanAsteen=@Dahan,
                            Shana=@Shana,
                            DamanType=@DamanType,
                            SidePocketType=@SPT,
                            FrontPocketType=@FPT,
                            ButtonStyle=@Button,
                            SalayType=@Salay,
                            darzipaty=@Darzi,
                            zkhamtpatyType=@Zkh,
                            Notes=@Notes
                          WHERE OrderID=@OID", localCon, tran))
                            {
                                cmd.Parameters.AddWithValue("@OID", orderId);
                                cmd.Parameters.AddWithValue("@Ekhan", _sekhan.Text);
                                cmd.Parameters.AddWithValue("@Cofe", _skup.Text);
                                cmd.Parameters.AddWithValue("@Asteen", _sasten.Text);
                                cmd.Parameters.AddWithValue("@Dahan", _sdhanasten.Text);
                                cmd.Parameters.AddWithValue("@Shana", _sshane.Text);
                                cmd.Parameters.AddWithValue("@DamanType", _sdaman.Text);
                                cmd.Parameters.AddWithValue("@SPT", _sjebbaghal.Text);
                                cmd.Parameters.AddWithValue("@FPT", _jebrow.Text);
                                cmd.Parameters.AddWithValue("@Button", _sbutton.Text);
                                cmd.Parameters.AddWithValue("@Salay", _ssalay.Text);
                                cmd.Parameters.AddWithValue("@Darzi", _sdarazipaty.Text);
                                cmd.Parameters.AddWithValue("@Zkh", _sbrpatiy.Text);
                                cmd.Parameters.AddWithValue("@Notes", _note.Text);

                                if (cmd.ExecuteNonQuery() == 0)
                                    InsertStyle(localCon, tran, orderId);
                            }

                            tran.Commit();

                            MessageBox.Show("✅ معلومات تازه شد!");
                            LoadAllDataToGrid();
                            clearform();
                        }
                        catch (Exception exInner)
                        {
                            try { tran.Rollback(); } catch { }
                            MessageBox.Show("❌ Update Error: " + exInner.Message);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("System Error: " + ex.Message);
            }
        }
        //private void PrintReceipt(int orderId)
        //{
        //    try
        //    {
        //        ReportDocument rpt = new ReportDocument();
        //        rpt.Load(Application.StartupPath + @"\Reportviewcloth.rpt");

        //        rpt.SetParameterValue("OrderID", orderId);

        //        Rportbill viewer = new Rportbill();
        //        viewer.LoadReport(rpt, true);
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("Report Error: " + ex.Message);
        //    }
        //}
        private void _update_Click_1(object sender, EventArgs e)
        {
           
        }
        private void siticoneButton2_Click(object sender, EventArgs e)
        {
            _update_Click(sender, e);
        }

       
        private void _deletes_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_cid.Text))
            {
                MessageBox.Show("ID ضروری است");
                _cid.Focus();
                return;
            }

            if (!int.TryParse(NormalizeDigits(_cid.Text.Trim()), out int customerId))
            {
                MessageBox.Show("❌ نامعتبر مشتری ID");
                _cid.Focus();
                return;
            }

            if (MessageBox.Show(
                "آیا مطمین استین مشتری حذف شود؟",
                "تایید",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            try
            {
                using (SqlConnection localCon = new SqlConnection(con.ConnectionString))
                {
                    localCon.Open();

                    using (SqlCommand cmd = new SqlCommand(
                        "DELETE FROM dbo.Customers WHERE CustomerID = @CID",
                        localCon))
                    {
                        cmd.Parameters.Add("@CID", SqlDbType.Int).Value = customerId;

                        int affectedRows = cmd.ExecuteNonQuery();

                        if (affectedRows == 0)
                        {
                            MessageBox.Show("❌ مشتری پیدا نشد.");
                            return;
                        }
                    }
                }

                MessageBox.Show("✅ مشتری با تمام معلومات حذف شد!");

                clearform();
                LoadAllDataToGrid();
            }
            catch (Exception ex)
            {
                MessageBox.Show("❌ Delete Error:\n" + ex.Message);
            }
        }
        private void _delete_Click(object sender, EventArgs e)
        {
            
        }
        private void siticoneButton3_Click(object sender, EventArgs e)
        {
            _deletes_Click(sender, e);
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
                _total.Text = jumla.ToString();
            }
            catch
            {
                _total.Text = "0";
            }
        }
        private void _clothamunt_TextChanged_1(object sender, EventArgs e)
        {
            CalculateJumla();
        }

        private void _price_TextChanged_1(object sender, EventArgs e)
        {
            CalculateJumla();
        }

        private void _rakhat_TextChanged_1(object sender, EventArgs e)
        {
            CalculateJumla();
        }



        // (جمله - وصول)
        private void txtWasool_TextChanged(object sender, EventArgs e)
        {
            try
            {
                decimal jumla = string.IsNullOrEmpty(_total.Text)
                    ? 0 : Convert.ToDecimal(_total.Text);
                decimal wasool = string.IsNullOrEmpty(_paied.Text)
                    ? 0 : Convert.ToDecimal(_paied.Text);
                decimal baqaya = jumla - wasool;
                _unpaid.Text = baqaya.ToString();
            }
            catch
            {
                _unpaid.Text = "0";
            }
        }
       

        private void _paided_TextChanged_1(object sender, EventArgs e)
        {
            txtWasool_TextChanged(sender, e);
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

        //--------------------------------------
        //Search Method(Validation + Exception Handling)

        private void SearchAllData(string searchText)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(searchText))
                {
                    LoadAllDataToGrid();
                    return;
                }

                using (SqlConnection conn = new SqlConnection(con.ConnectionString))
                {
                string query = @"
            SELECT 
    c.CustomerID,
    c.Name,
    c.Phone,
    c.Address,

    m.Qad,
    m.Asteen,
    m.Shana,
    m.Ekhn,
    m.Baghal,
    m.Daman,
    m.chahti,
    m.QadTamaban,
    m.Pajha,
    m.Qol,
    m.Bartamban,
    m.tumbanpoket,

    s.Ekhan,
    s.Cofe,
    s.Asteen AS StyleAsteen,
    s.DahanAsteen,
    s.Shana AS StyleShana,
    s.DamanType,
    s.SidePocketType,
    s.FrontPocketType,
    s.ButtonStyle,
    s.SalayType,
    s.darzipaty,
    s.zkhamtpatyType,
    s.Notes,

    w.WorkerName,
    o.Quantity,
    o.ClothType,
    o.PricePerPiece,
    o.Clothprice,
    o.TotalPrice,
    o.PaidAmount,
    o.RemainingAmount,
    o.EntryDate,
    o.DeliveryDate,
    o.Status

FROM Customers c
LEFT JOIN Orders o ON c.CustomerID = o.CustomerID
LEFT JOIN Measurements m ON o.OrderID = m.ORDERID
LEFT JOIN Styles s ON o.ORDERID = s.ORDERID
LEFT JOIN Workers w ON o.WorkerId = w.WorkerId

WHERE o.ClothType = N'لباس'
AND (
    c.Name LIKE @search
    OR c.Phone LIKE @search
    OR CAST(c.CustomerID AS NVARCHAR) LIKE @search
)

ORDER BY o.OrderID DESC";

                    using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
                    {
                        da.SelectCommand.Parameters.Add("@search", SqlDbType.NVarChar, 50)
                            .Value = "%" + searchText.Trim() + "%";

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
        private void _serch_TextChanged(object sender, EventArgs e)
        {
           // SearchAllData(_search.Text);
        }
        private void _search_TextChanged(object sender, EventArgs e)
        {
            SearchAllData(_search.Text);
        }
        private void _search_Click(object sender, EventArgs e)
        {
           
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void clearform()
        {
            _cname.Clear();
            _cnumber.Clear();
            _caddres.Clear();
            //----------------------
            _qade.Clear();
            _aseten.Clear();
            _shane.Clear();
            _ekhan.Clear();
            _chatiy.Clear();
            _baghal.Clear();
            _daman.Clear();
            _qadetumban.Clear();
            _pache.Clear();
            _qule.Clear();
            _brtuban.Clear();
            _jebtumban.SelectedIndex = -1;

            // _Tubanpoket.Clear();
            //----------------------
            _sekhan.SelectedIndex = -1;
            _skup.SelectedIndex = -1;
            _sasten.SelectedIndex = -1;
            _sdhanasten.SelectedIndex = -1;
            _sdaman.SelectedIndex = -1;
            _jebrow.SelectedIndex = -1;
            _sjebbaghal.SelectedIndex = -1;
            _sbutton.SelectedIndex = -1;
            _ssalay.SelectedIndex = -1;
            _sdarazipaty.SelectedIndex = -1;
            _sbrpatiy.SelectedIndex = -1;
            _sshane.SelectedIndex = -1;
            _note.Clear();
           // _clcunpaidtotal.Clear();
            //----------------------
            _emplley.SelectedIndex = -1;
            _clothamunt.Clear();
            _clothtype.SelectedIndex = -1;
            _price.Clear();
            _rakhat.Clear();
            _total.Clear();
            _paied.Clear();
            _unpaid.Clear();
            _comdate.Value = DateTime.Now;
            _outdate.Value = DateTime.Now;
           // loadingafter();
            buttonenbledfalse();
        }
        private void loadingafter()
        {
            //Style loadig
            EkhanStylefill();
            Salaytylefill();
            buttonStylefill();
            ZakhametpatiStylefill();
            DarazipatiStylefill();
            SidepoketStylefill();
            frontpoketStylefill();
            DamanStylefill();
            DahnAstenStylefill();
            AstenStylefill();
            cofeStylefill();
            Shaneytylefill();
            Tumbanpoket();
            //---------------------------
            LoadWorkers();
            Clothtypes();
        }

        private void _clear_Click(object sender, EventArgs e)
        {
           
        }

        private void siticoneButton1_Click(object sender, EventArgs e)
        {
            clearform();
        }

      

        //---------------------------------------

        private void _clothamunt_TextChanged(object sender, EventArgs e)
        {
            //CalculateJumla();
        }

        private void _price_TextChanged(object sender, EventArgs e)
        {
            //CalculateJumla();
        }

        private void _rakhat_TextChanged(object sender, EventArgs e)
        {
           // CalculateJumla();
        }
        private void _rakhat_TabStopChanged(object sender, EventArgs e)
        {

        }

        private void _paided_TextChanged(object sender, EventArgs e)
        {
           // txtWasool_TextChanged(sender, e);
        }


        //--------------------------------
    }
}
