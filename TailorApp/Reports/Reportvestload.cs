using CrystalDecisions.CrystalReports.Engine;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using CrystalDecisions.Shared;

using System.Drawing.Printing;
using System.IO;

namespace TailorApp.Reports
{
    public partial class Reportvestload : Form
    {
        private int _orderId;
        private ReportDocument rpt;
        public Reportvestload(int orderId)
        {
            InitializeComponent();
           _orderId = orderId;
        }

        private void Reportvestload_Load(object sender, EventArgs e)
        {
            LoadReport();
        }
        private void LoadReport()
        {
            try
            {
                if (rpt != null)
                {
                    rpt.Close();
                    rpt.Dispose();
                }

                rpt = new ReportDocument();

                string path = Path.Combine(Application.StartupPath, "Reports\\VestReport1.rpt");

                if (!File.Exists(path))
                {
                    MessageBox.Show("Report not found!");
                    return;
                }

                rpt.Load(path);

                // ✅ Database Login Set
                ConnectionInfo ci = new ConnectionInfo();
                ci.ServerName = @".\SQLEXPRESS";
                ci.DatabaseName = "TailorsDBs";
                ci.IntegratedSecurity = true;

                foreach (Table table in rpt.Database.Tables)
                {
                    TableLogOnInfo logInfo = table.LogOnInfo;
                    logInfo.ConnectionInfo = ci;
                    table.ApplyLogOnInfo(logInfo);
                }

                // ✅ Parameter
                rpt.SetParameterValue("OrderID", _orderId);

                crystalReportViewer1.ReportSource = rpt;
                crystalReportViewer1.Refresh();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void btnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                if (rpt != null)
                {
                    rpt.PrintOptions.PrinterName = new PrinterSettings().PrinterName;
                    rpt.PrintToPrinter(1, false, 0, 0);
                    MessageBox.Show("🖨 Successfully Printed");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Print Error: " + ex.Message);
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
