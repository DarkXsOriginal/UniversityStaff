using System.Windows;
using QuestPDF.Infrastructure;

namespace UniversityStaff
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);
            QuestPDF.Settings.License = LicenseType.Community;
            new LoginWindow().Show();
        }
    }
}