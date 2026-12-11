using System.Windows;

namespace FasooDRM_Unlocker
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            if (e.Args.Any(a => a.Equals("--auto", StringComparison.OrdinalIgnoreCase)
                             || a.Equals("/auto", StringComparison.OrdinalIgnoreCase)))
            {
                Shutdown(AutoRunner.Run(e.Args));
                return;
            }

            var window = new MainWindow();
            MainWindow = window;
            window.Show();
        }
    }
}
