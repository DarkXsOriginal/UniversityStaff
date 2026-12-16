using System;
using System.Collections.Generic;
using System.Text;

using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Input;

namespace UniversityStaff
{
    public class RelayCommand : ICommand
    {
        private readonly Action<object?> _execute;
        public RelayCommand(Action<object?> execute) { _execute = execute; }
        public bool CanExecute(object? p) => true;
        public void Execute(object? p) => _execute(p);
        public event EventHandler? CanExecuteChanged { add { } remove { } }
    }

    public class MainViewModel : INotifyPropertyChanged
    {
        private readonly DatabaseService _db = new();

        public ObservableCollection<Dictionary<string, object?>> Employees { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Phones { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Departments { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Employments { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Qualifications { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Disciplines { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Profiles { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Workloads { get; } = new();
        public ObservableCollection<Dictionary<string, object?>> Reports { get; } = new();

        private void Fill(ObservableCollection<Dictionary<string, object?>> target,
                          System.Collections.Generic.List<Dictionary<string, object?>> data)
        {
            target.Clear();
            foreach (var row in data) target.Add(row);
        }

        public void ReloadAll()
        {
            try
            {
                Fill(Employees, _db.GetEmployees());
                Fill(Phones, _db.GetPhones());
                Fill(Departments, _db.GetDepartments());
                Fill(Employments, _db.GetEmployments());
                Fill(Qualifications, _db.GetQualifications());
                Fill(Disciplines, _db.GetDisciplines());
                Fill(Profiles, _db.GetProfiles());
                Fill(Workloads, _db.GetWorkloads());
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка загрузки: " + ex.Message);
            }
        }

        public event PropertyChangedEventHandler? PropertyChanged;
        protected void OnPropertyChanged([CallerMemberName] string? name = null)
            => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
}