using System;
using System.Windows.Forms;

namespace inventory_printer   // if your project uses a different namespace, change it here AND in Form1.cs
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }
    }
}
