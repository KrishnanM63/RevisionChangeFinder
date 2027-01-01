using System;
using System.Windows.Forms;
using RevisionChangeFinder.Application;
using RevisionChangeFinder.Infrastructure;
using RevisionChangeFinder.Presentation;

namespace RevisionChangeFinder
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            System.Windows.Forms.Application.EnableVisualStyles();
            System.Windows.Forms.Application.SetCompatibleTextRenderingDefault(false);

            var service = new CompareService(new ExcelSheetReader());
            System.Windows.Forms.Application.Run(new MainForm(service));
        }
    }
}