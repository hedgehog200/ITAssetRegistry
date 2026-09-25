using System;
using System.IO;
using System.Windows.Forms;

namespace ItAssetRegistry;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        Application.SetHighDpiMode(HighDpiMode.SystemAware);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        Application.ThreadException += (_, args) =>
            ShowUnexpectedError(args.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, args) =>
            ShowUnexpectedError(args.ExceptionObject as Exception);

        try
        {
            Application.Run(new MainForm());
        }
        catch (Exception ex)
        {
            ShowUnexpectedError(ex);
        }
    }

    private static void ShowUnexpectedError(Exception? exception)
    {
        var message = exception?.Message ?? "Неизвестная ошибка.";
        MessageBox.Show(
            message,
            "IT Asset Registry — ошибка",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error);
    }
}
