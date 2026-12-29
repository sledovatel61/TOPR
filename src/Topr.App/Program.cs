using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Topr.Core;

namespace Topr.App
{
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        private static void Main(string[] args)
        {
            // Without this the window is bitmap-scaled on monitors above 100%, and the fixed 800x600 layout
            // would not match what the user sees. Must be called before any window is created.
            try
            {
                SetProcessDPIAware();
            }
            catch (Exception)
            {
                // Older systems or restricted sandboxes: the program still runs, only the scaling is softer.
            }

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

            // The everyday screen. The detailed one (MainForm) opens from its «Разобрать проблему» link.
            Application.Run(new SimpleForm(QuickArgs.Parse(args)));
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
