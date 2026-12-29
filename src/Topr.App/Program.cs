using System;
using System.Threading;
using System.Windows.Forms;

namespace Topr.App
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            Application.ThreadException += delegate (object sender, ThreadExceptionEventArgs e)
            {
                ShowFatal(e.Exception);
            };

            AppDomain.CurrentDomain.UnhandledException += delegate (object sender, UnhandledExceptionEventArgs e)
            {
                ShowFatal(e.ExceptionObject as Exception);
            };

            Application.Run(new MainForm());
        }

        private static void ShowFatal(Exception ex)
        {
            string text = ex == null ? "неизвестная ошибка" : ex.GetType().Name + ": " + ex.Message;
            try
            {
                MessageBox.Show(
                    "Приложение остановило операцию, чтобы не испортить данные." + Environment.NewLine + Environment.NewLine +
                    text + Environment.NewLine + Environment.NewLine +
                    "Исходные файлы не изменялись. Сообщите текст разработчику.",
                    "ТОПР — пилот", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception)
            {
                // Nothing else can be done here.
            }
        }
    }
}
