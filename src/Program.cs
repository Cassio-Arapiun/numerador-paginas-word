using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace NumeradorWord
{
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        private static void Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) =>
            {
                MessageBox.Show(
                    "Ocorreu um erro inesperado:\n\n" + e.Exception.Message,
                    "Numerador de Páginas Word",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            };

            try
            {
                string initialFile = (args != null && args.Length > 0) ? args[0] : null;
                RunWithSplash(initialFile);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Erro ao iniciar o Numerador de Páginas Word:\n\n" + ex.Message,
                    "Erro ao Iniciar",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private static void RunWithSplash(string initialFile)
        {
            var splash = new SplashForm();
            splash.Show();
            Application.DoEvents();

            splash.SetProgress(0.35f, "Verificando Microsoft Word...");
            Application.DoEvents();
            bool hasWord = WordComService.IsWordInstalled();

            splash.SetProgress(0.75f, hasWord ? "Carregando interface..." : "Carregando modo OpenXML...");
            Application.DoEvents();

            var mainForm = new MainForm(initialFile);
            splash.SetProgress(1.0f, "Pronto!");
            Application.DoEvents();

            // Close splash cleanly right after MainForm finishes painting
            var closeTimer = new Timer { Interval = 320 };
            closeTimer.Tick += (s, e) =>
            {
                closeTimer.Stop();
                closeTimer.Dispose();
                if (!splash.IsDisposed)
                {
                    splash.Close();
                    splash.Dispose();
                }
            };
            mainForm.Shown += (s, e) => closeTimer.Start();

            Application.Run(mainForm);
        }
    }
}
