using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using System;
using System.Windows.Forms;

namespace TailorApp
{
    public partial class Rportbill : Form
    {
        int _orderId;
        private ReportDocument rpt;
        public Rportbill()
        {
            InitializeComponent();
           // _orderId = orderId;
        }
        public Rportbill(int orderId)
        {
            InitializeComponent();
            _orderId = orderId;
        }

        // دا method به د بل Form څخه call کېږي
        private void Rportbill_Loade(object sender, EventArgs e)
        {
           
        }
        private void crystalReportViewer1_Load(object sender, EventArgs e)
        {

        }

        private void Rportbill_Load(object sender, EventArgs e)
        {
            try
            {
                if (rpt != null)
                {
                    rpt.Close();
                    rpt.Dispose();
                }

                rpt = new ReportDocument();

                string path = @"D:\test\TailorApp\TailorApp\Forms\Receipt.rpt";
                rpt.Load(path);

                // 👇 دا مهمه برخه ده
                rpt.SetParameterValue("OrderID", _orderId);

                crystalReportViewer1.ReportSource = null;  // reset
                crystalReportViewer1.ReportSource = rpt;
                crystalReportViewer1.Refresh();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        private void Rportbill_FormClosed(object sender, FormClosedEventArgs e)
        {
            if (rpt != null)
            {
                rpt.Close();
                rpt.Dispose();
            }
        }
    }
}



