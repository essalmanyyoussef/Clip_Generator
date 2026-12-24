using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

namespace ClipCSH
{
    internal static class Program
    {

        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            //Application.Run(new Form1());
            // ERROR-REPORT-V1: every unhandled error goes through one place.
            System.Windows.Forms.Application.SetUnhandledExceptionMode(
             System.Windows.Forms.UnhandledExceptionMode.CatchException);

            System.Windows.Forms.Application.ThreadException +=
             delegate(object sender, System.Threading.ThreadExceptionEventArgs e)
            {
             ErrorReporter.Show(null, e.Exception);
            };

            System.AppDomain.CurrentDomain.UnhandledException +=
             delegate(object sender, System.UnhandledExceptionEventArgs e)
            {
             ErrorReporter.Show(null, e.ExceptionObject as System.Exception);
            };

            Application.Run(new Home());
        }

    }
}
