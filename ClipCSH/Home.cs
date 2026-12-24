using System;
using System.IO;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Configuration;

namespace ClipCSH
{
    public partial class Home : Form
    {
        public Home()
        {
            InitializeComponent();
        }

        private void button2_MouseMove(object sender, MouseEventArgs e)
        {
            button2.BackgroundImage = Properties.Resources.GP_Light_Blue;
        }

        private void button2_MouseLeave(object sender, EventArgs e)
        {
            button2.BackgroundImage = Properties.Resources.GP_Blue;
        }

        private void button1_MouseMove(object sender, MouseEventArgs e)
        {
            button1.BackgroundImage = Properties.Resources.GP_Light_Blue;
        }

        private void button1_MouseLeave(object sender, EventArgs e)
        {
            button1.BackgroundImage = Properties.Resources.GP_Blue;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            new ClipReference().ShowDialog();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            new Form1().ShowDialog();
        }

        public void WriteLogs()
        {
            string logPath = @"\\ukhqits001\Public\Electrical Test\Clip Generator\Application Files\ClipCSH_1_0_0_0\SystemConfig.syslog";

            string host = Environment.MachineName;
            string user = Environment.UserName;
            string date = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

            string identifier = host + "," + user;   // Unique pair
            string logEntry = identifier + "  " + date +
                              "\n------------------------------------------------------";

            try
            {
                // If file exists, check if Host+User already logged
                if (File.Exists(logPath))
                {
                    string[] lines = File.ReadAllLines(logPath);

                    foreach (string line in lines)
                    {
                        if (line.StartsWith(identifier))
                        {
                            // Already logged → skip writing
                            return;
                        }
                    }
                }

                // First time → write entry
                using (StreamWriter sw = new StreamWriter(logPath, true))
                {
                    sw.WriteLine(logEntry);
                }
            }
            catch
            {
                // Optional: ignore errors
            }
        }
        private const string TOOL_VERSION = "4.0.2";
        private void Home_Load(object sender, EventArgs e)
        {
            this.Text = "Home // SEWS-E // Central Test Engineering // Clip Generator DEMO - V"+TOOL_VERSION;
            try
            {
                LogRepository logRepo =
                new LogRepository();

                logRepo.WriteAccessLog(
                "Clip Generator",
                TOOL_VERSION);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            
            // Optional: keep old file logging if still needed
            WriteLogs();

            // KILL-DATE-V1: the demo lock moved from 31/12/2026 to 15/02/2027.
            DateTime targetDate = new DateTime(2027, 2, 15);

            // Use UTC for consistency across machines
            DateTime currentDate = DateTime.UtcNow;

            if (currentDate > targetDate)
            {
                MessageBox.Show(
                    "Application is not working for this moment .. Please contact the Administrator\n\n" +
                    "youssef.essalmany@sews-e.com\n" +
                    "SEWS-ECentralElectricalTestEngineers@sgcci.onmicrosoft.com");

                Application.Exit();
            }
        }
    }
}
