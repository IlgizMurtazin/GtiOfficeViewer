using Microsoft.Extensions.Configuration;

namespace GtiOfficeViewer;

internal static class Program
{
    public static IConfiguration Configuration { get; private set; } = null!;

    [STAThread]
    static void Main()
    {
        // Глобальный обработчик необработанных исключений WinForms
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) =>
            MessageBox.Show(
                $"Неожиданная ошибка:\n{e.Exception.Message}",
                "GTI Viewer — ошибка",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);

        AppDomain.CurrentDomain.UnhandledException += (_, e) =>
        {
            var msg = (e.ExceptionObject as Exception)?.Message ?? e.ExceptionObject.ToString();
            MessageBox.Show(
                $"Критическая ошибка:\n{msg}",
                "GTI Viewer — критическая ошибка",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        };

        // Читаем конфиг из appsettings.json рядом с exe
        Configuration = new ConfigurationBuilder()
            .SetBasePath(AppContext.BaseDirectory)
            .AddJsonFile("appsettings.json", optional: false, reloadOnChange: false)
            .Build();

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm());
    }
}
