using System;
using System.Windows;

namespace UniversityStaff
{
    public partial class LoginWindow : Window
    {
        private readonly DatabaseService _db = new();

        public LoginWindow()
        {
            InitializeComponent();
        }

        private void BtnLogin_Click(object sender, RoutedEventArgs e)
        {
            string login = txtLogin.Text.Trim();
            string password = txtPassword.Password.Trim();

            if (login.Length == 0 || password.Length == 0)
            {
                ShowError("Введите логин и пароль");
                return;
            }

            try
            {
                string? role = _db.CheckUser(login, password);
                if (role != null)
                {
                    UserSession.Role = role;
                    UserSession.Username = login;
                    MainWindow main = new MainWindow(role);
                    main.Show();
                    Close();
                }
                else
                {
                    ShowError("Неверный логин или пароль");
                }
            }
            catch (Exception ex)
            {
                ShowError("Ошибка подключения к БД: " + ex.Message);
            }
        }

        private void ShowError(string message)
        {
            txtError.Text = message;
            txtError.Visibility = Visibility.Visible;
        }
    }

    public static class UserSession
    {
        public static string Username { get; set; } = "";
        public static string Role { get; set; } = "";
    }
}