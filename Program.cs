using System;
using System.Windows.Forms;
using OfficeOpenXml;

namespace SLAESolver
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }
    }
}