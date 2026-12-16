using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using ClosedXML.Excel;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace UniversityStaff
{
    public partial class MainWindow : Window
    {
        private readonly DatabaseService _db = new();
        private readonly string _exportPath = @"D:\курсик";
        private readonly string _userRole;

        public MainWindow(string role)
        {
            InitializeComponent();
            _userRole = role;
            ApplyRoleBasedAccess();
            Loaded += (_, _) => ReloadAll();
            if (!Directory.Exists(_exportPath)) Directory.CreateDirectory(_exportPath);
        }

        private void ApplyRoleBasedAccess()
        {
            if (_userRole == "student")
            {
                foreach (TabItem tab in MainTabControl.Items.OfType<TabItem>())
                    if (tab.Header?.ToString() != "Отчеты") tab.Visibility = Visibility.Collapsed;

                var reportsTab = MainTabControl.Items.OfType<TabItem>()
                    .FirstOrDefault(t => t.Header?.ToString() == "Отчеты");
                if (reportsTab != null) MainTabControl.SelectedItem = reportsTab;

                Title = "Сотрудники ВУЗа — Студент (только отчеты)";
            }
            else if (_userRole == "employee")
            {
                foreach (TabItem tab in MainTabControl.Items.OfType<TabItem>())
                    if (tab.Header?.ToString() == "Дисциплины" || tab.Header?.ToString() == "Профили")
                        tab.Visibility = Visibility.Collapsed;

                Title = "Сотрудники ВУЗа — Сотрудник";
            }
            else
            {
                string roleName = _userRole switch
                {
                    "admin" => "Администратор",
                    "head" => "Начальник отдела кадров",
                    "prorector" => "Проректор",
                    _ => _userRole
                };
                Title = $"Сотрудники ВУЗа — {roleName} ({UserSession.Username})";
            }
        }

        private void ShowSnack(string message, bool isError = false)
        {
            MessageBox.Show(message, isError ? "Ошибка" : "Информация",
                MessageBoxButton.OK, isError ? MessageBoxImage.Warning : MessageBoxImage.Information);
        }

        private void ReloadAll()
        {
            try
            {
                var employeesTable = _db.ConvertToDataTable(_db.GetEmployees());
                dgvEmployees.ItemsSource = employeesTable.DefaultView;
                cmbPhoneEmployee.ItemsSource = employeesTable.DefaultView;
                cmbEmploymentEmployee.ItemsSource = employeesTable.DefaultView;
                cmbQualificationEmployee.ItemsSource = employeesTable.DefaultView;
                cmbWorkloadEmployee.ItemsSource = employeesTable.DefaultView;

                dgvPhones.ItemsSource = _db.ConvertToDataTable(_db.GetPhones()).DefaultView;

                var departmentsTable = _db.ConvertToDataTable(_db.GetDepartments());
                dgvDepartments.ItemsSource = departmentsTable.DefaultView;
                cmbEmploymentDepartment.ItemsSource = departmentsTable.DefaultView;

                dgvEmployments.ItemsSource = _db.ConvertToDataTable(_db.GetEmployments()).DefaultView;
                dgvQualifications.ItemsSource = _db.ConvertToDataTable(_db.GetQualifications()).DefaultView;

                var disciplinesTable = _db.ConvertToDataTable(_db.GetDisciplines());
                dgvDisciplines.ItemsSource = disciplinesTable.DefaultView;
                cmbCurriculumDiscipline.ItemsSource = disciplinesTable.DefaultView;

                var profilesTable = _db.ConvertToDataTable(_db.GetProfiles());
                dgvProfiles.ItemsSource = profilesTable.DefaultView;
                cmbCurriculumProfile.ItemsSource = profilesTable.DefaultView;

                var curriculums = _db.GetCurriculums();
                dgvCurriculums.ItemsSource = _db.ConvertToDataTable(curriculums).DefaultView;

                var cList = new List<object>();
                foreach (var c in curriculums)
                {
                    cList.Add(new
                    {
                        ID = c["ID"] ?? 0,
                        DisplayText = $"{c["Дисциплина"]} ({c["Профиль"]})"
                    });
                }
                cmbWorkloadCurriculum.ItemsSource = cList;

                dgvWorkloads.ItemsSource = _db.ConvertToDataTable(_db.GetWorkloads()).DefaultView;

                if (cmbDepartmentType.Items.Count > 0 && cmbDepartmentType.SelectedIndex == -1) cmbDepartmentType.SelectedIndex = 0;
                if (cmbCycle.Items.Count > 0 && cmbCycle.SelectedIndex == -1) cmbCycle.SelectedIndex = 0;
                if (cmbLessonType.Items.Count > 0 && cmbLessonType.SelectedIndex == -1) cmbLessonType.SelectedIndex = 0;
                if (cmbPhoneType.Items.Count > 0 && cmbPhoneType.SelectedIndex == -1) cmbPhoneType.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                ShowSnack("Ошибка загрузки данных: " + ex.Message, true);
            }
        }

        private void ApplyFilter(DataGrid grid, TextBox searchBox, string[] columnsToSearch)
        {
            if (grid.ItemsSource is not DataView view) return;

            string searchText = searchBox.Text.Trim();
            if (string.IsNullOrEmpty(searchText))
            {
                view.RowFilter = "";
                return;
            }

            var sb = new StringBuilder();
            foreach (char c in searchText)
            {
                if (c == '\'') sb.Append("''");
                else if (c == '[' || c == ']' || c == '%' || c == '*') sb.Append('[').Append(c).Append(']');
                else sb.Append(c);
            }
            string escaped = sb.ToString();

            var conditions = columnsToSearch
                .Select(col => $"Convert([{col}], 'System.String') LIKE '%{escaped}%'")
                .ToList();

            try
            {
                view.RowFilter = string.Join(" OR ", conditions);
            }
            catch (Exception ex)
            {
                ShowSnack("Ошибка фильтра: " + ex.Message, true);
            }
        }

        private void ResetFilter(DataGrid grid, TextBox searchBox)
        {
            searchBox.Clear();
            if (grid.ItemsSource is DataView view) view.RowFilter = "";
        }

        private void BtnSearchEmployees_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvEmployees, txtSearchFIO, new[] { "Фамилия", "Имя", "Отчество" });
        private void BtnResetEmployees_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvEmployees, txtSearchFIO);
        private void BtnSearchPhones_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvPhones, txtSearchPhone, new[] { "Сотрудник", "Тип", "Номер" });
        private void BtnResetPhones_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvPhones, txtSearchPhone);
        private void BtnSearchDepts_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvDepartments, txtSearchDept, new[] { "Название", "Тип", "Телефон" });
        private void BtnResetDepts_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvDepartments, txtSearchDept);
        private void BtnSearchEmployments_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvEmployments, txtSearchEmployment, new[] { "Сотрудник", "Подразделение", "Должность", "Ставка" });
        private void BtnResetEmployments_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvEmployments, txtSearchEmployment);
        private void BtnSearchQualifications_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvQualifications, txtSearchQualification, new[] { "Сотрудник", "Степень", "Звание", "Документ" });
        private void BtnResetQualifications_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvQualifications, txtSearchQualification);
        private void BtnSearchDisciplines_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvDisciplines, txtSearchDiscipline, new[] { "Название", "Цикл" });
        private void BtnResetDisciplines_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvDisciplines, txtSearchDiscipline);
        private void BtnSearchProfiles_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvProfiles, txtSearchProfile, new[] { "Название", "Код" });
        private void BtnResetProfiles_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvProfiles, txtSearchProfile);
        private void BtnSearchCurriculums_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvCurriculums, txtSearchCurriculum, new[] { "Дисциплина", "Профиль", "Часы" });
        private void BtnResetCurriculums_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvCurriculums, txtSearchCurriculum);
        private void BtnSearchWorkloads_Click(object sender, RoutedEventArgs e) => ApplyFilter(dgvWorkloads, txtSearchWorkload, new[] { "Преподаватель", "Дисциплина", "Программа", "Вид занятий", "Часы" });
        private void BtnResetWorkloads_Click(object sender, RoutedEventArgs e) => ResetFilter(dgvWorkloads, txtSearchWorkload);

        private void Phone_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            if (!char.IsDigit(e.Text[0]) || (sender is TextBox tb && tb.Text.Length >= 10)) e.Handled = true;
        }

        private void Phone_Pasting(object sender, DataObjectPastingEventArgs e)
        {
            if (!e.DataObject.GetDataPresent(typeof(string))) { e.CancelCommand(); return; }
            string text = (string)e.DataObject.GetData(typeof(string));
            if (!Regex.IsMatch(text, @"^\d+$")) { e.CancelCommand(); return; }
            if (text.Length > 10) e.DataObject.SetData(typeof(string), text.Substring(0, 10));
        }

        private bool ValidatePhone(string digits)
        {
            if (string.IsNullOrWhiteSpace(digits) || !Regex.IsMatch(digits, @"^\d{10}$"))
            {
                ShowSnack("Введите ровно 10 цифр (после +7)", true);
                return false;
            }
            return true;
        }

        private void DgvEmployees_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (dgvEmployees.SelectedItem is DataRowView row)
            {
                txtSurname.Text = row["Фамилия"]?.ToString() ?? "";
                txtName.Text = row["Имя"]?.ToString() ?? "";
                txtPatronymic.Text = row["Отчество"]?.ToString() ?? "";
                txtSpecialty.Text = row["Специальность"]?.ToString() ?? "";
                txtQualification.Text = row["Квалификация"]?.ToString() ?? "";
                txtExperience.Text = row["Общий стаж"]?.ToString() ?? "0";
                if (row["Дата рождения"] is DateTime date) dtpBirthDate.SelectedDate = date;
            }
        }

        private void ClearEmployeeFields()
        {
            txtSurname.Clear(); txtName.Clear(); txtPatronymic.Clear();
            txtSpecialty.Clear(); txtQualification.Clear(); txtExperience.Clear();
            dtpBirthDate.SelectedDate = null;
        }

        private void BtnAddEmployee_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtSurname.Text) || string.IsNullOrWhiteSpace(txtName.Text))
                {
                    ShowSnack("Заполните Фамилию и Имя", true);
                    return;
                }
                _db.AddEmployee(txtSurname.Text.Trim(), txtName.Text.Trim(), txtPatronymic.Text.Trim(),
                    dtpBirthDate.SelectedDate ?? DateTime.Now, txtSpecialty.Text.Trim(),
                    txtQualification.Text.Trim(), int.TryParse(txtExperience.Text, out var exp) ? exp : 0);
                ReloadAll();
                ClearEmployeeFields();
                ShowSnack("Сотрудник добавлен");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnUpdateEmployee_Click(object sender, RoutedEventArgs e)
        {
            if (dgvEmployees.SelectedItem is not DataRowView row)
            {
                ShowSnack("Выберите сотрудника в таблице", true);
                return;
            }
            try
            {
                _db.UpdateEmployee(Convert.ToInt32(row["ID"]!), txtSurname.Text.Trim(), txtName.Text.Trim(),
                    txtPatronymic.Text.Trim(), int.TryParse(txtExperience.Text, out var exp) ? exp : 0);
                ReloadAll();
                ShowSnack("Данные обновлены");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteEmployee_Click(object sender, RoutedEventArgs e)
        {
            if (dgvEmployees.SelectedItem is not DataRowView row)
            {
                ShowSnack("Выберите сотрудника в таблице", true);
                return;
            }
            if (MessageBox.Show("Удалить сотрудника?", "Подтверждение", MessageBoxButton.YesNo) != MessageBoxResult.Yes) return;
            try
            {
                _db.DeleteEmployee(Convert.ToInt32(row["ID"]!));
                ReloadAll();
                ShowSnack("Сотрудник удалён");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddPhone_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!ValidatePhone(txtPhoneNumber.Text.Trim())) return;
                if (cmbPhoneEmployee.SelectedValue == null) { ShowSnack("Выберите сотрудника", true); return; }

                int empId = Convert.ToInt32(cmbPhoneEmployee.SelectedValue!);
                string type = (cmbPhoneType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Сотовый";
                string fullPhone = "+7" + txtPhoneNumber.Text.Trim();

                _db.AddPhone(empId, type, fullPhone);
                txtPhoneNumber.Clear();
                ReloadAll();
                ShowSnack($"Телефон {fullPhone} добавлен");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeletePhone_Click(object sender, RoutedEventArgs e)
        {
            if (dgvPhones.SelectedItem is not DataRowView row) { ShowSnack("Выберите телефон в таблице", true); return; }
            try { _db.DeletePhone(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddDepartment_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string phone = txtDepartmentPhone.Text.Trim();
                if (!string.IsNullOrEmpty(phone) && !ValidatePhone(phone)) return;
                if (string.IsNullOrWhiteSpace(txtDepartmentName.Text)) { ShowSnack("Введите название", true); return; }

                string type = (cmbDepartmentType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Кафедра";
                string? fullPhone = string.IsNullOrEmpty(phone) ? null : "+7" + phone;

                _db.AddDepartment(txtDepartmentName.Text.Trim(), type, fullPhone, null);
                ReloadAll();
                txtDepartmentName.Clear();
                txtDepartmentPhone.Clear();
                ShowSnack("Подразделение добавлено");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteDepartment_Click(object sender, RoutedEventArgs e)
        {
            if (dgvDepartments.SelectedItem is not DataRowView row) { ShowSnack("Выберите подразделение в таблице", true); return; }
            try { _db.DeleteDepartment(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddEmployment_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (cmbEmploymentEmployee.SelectedValue == null || cmbEmploymentDepartment.SelectedValue == null)
                {
                    ShowSnack("Выберите сотрудника и подразделение", true);
                    return;
                }
                string position = (cmbPosition.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? cmbPosition.Text.Trim();
                if (string.IsNullOrWhiteSpace(position)) { ShowSnack("Выберите или введите должность", true); return; }

                if (!decimal.TryParse(txtRate.Text.Trim().Replace(',', '.'), NumberStyles.Number, CultureInfo.InvariantCulture, out var rate)
                    || rate <= 0m || rate > 1.5m)
                {
                    ShowSnack("Ставка должна быть числом от 0.1 до 1.5", true);
                    return;
                }

                _db.AddEmployment(Convert.ToInt32(cmbEmploymentEmployee.SelectedValue!),
                    Convert.ToInt32(cmbEmploymentDepartment.SelectedValue!), position, rate);
                ReloadAll();
                cmbPosition.SelectedIndex = -1;
                ShowSnack("Запись о трудоустройстве добавлена");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteEmployment_Click(object sender, RoutedEventArgs e)
        {
            if (dgvEmployments.SelectedItem is not DataRowView row) { ShowSnack("Выберите запись в таблице", true); return; }
            try { _db.DeleteEmployment(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddQualification_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (cmbQualificationEmployee.SelectedValue == null) { ShowSnack("Выберите сотрудника", true); return; }

                string title = ((cmbTitle.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? cmbTitle.Text).Trim();
                string degree = txtDegree.Text.Trim();
                string document = txtDocument.Text.Trim();

                _db.AddQualification(Convert.ToInt32(cmbQualificationEmployee.SelectedValue!),
                    string.IsNullOrWhiteSpace(degree) ? null : degree,
                    string.IsNullOrWhiteSpace(title) ? null : title,
                    string.IsNullOrWhiteSpace(document) ? null : document);
                ReloadAll();
                txtDegree.Clear(); cmbTitle.SelectedIndex = 0; txtDocument.Clear();
                ShowSnack("Квалификация добавлена");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteQualification_Click(object sender, RoutedEventArgs e)
        {
            if (dgvQualifications.SelectedItem is not DataRowView row) { ShowSnack("Выберите запись в таблице", true); return; }
            try { _db.DeleteQualification(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddDiscipline_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtDisciplineName.Text)) { ShowSnack("Введите название дисциплины", true); return; }
                string cycle = (cmbCycle.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Профессиональный";
                _db.AddDiscipline(txtDisciplineName.Text.Trim(), cycle);
                ReloadAll();
                txtDisciplineName.Clear();
                ShowSnack("Дисциплина добавлена");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteDiscipline_Click(object sender, RoutedEventArgs e)
        {
            if (dgvDisciplines.SelectedItem is not DataRowView row) { ShowSnack("Выберите дисциплину в таблице", true); return; }
            try { _db.DeleteDiscipline(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddProfile_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtProfileName.Text)) { ShowSnack("Введите название профиля", true); return; }
                _db.AddProfile(txtProfileName.Text.Trim(), txtProfileCode.Text.Trim());
                ReloadAll();
                txtProfileName.Clear(); txtProfileCode.Clear();
                ShowSnack("Профиль добавлен");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteProfile_Click(object sender, RoutedEventArgs e)
        {
            if (dgvProfiles.SelectedItem is not DataRowView row) { ShowSnack("Выберите профиль в таблице", true); return; }
            try { _db.DeleteProfile(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddCurriculum_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (cmbCurriculumDiscipline.SelectedValue == null || cmbCurriculumProfile.SelectedValue == null)
                {
                    ShowSnack("Выберите дисциплину и профиль", true);
                    return;
                }
                if (!int.TryParse(txtCurriculumHours.Text, out var hours) || hours <= 0 || hours % 36 != 0)
                {
                    ShowSnack("Часы должны быть положительными и кратны 36 (36, 72, 108, 144...)", true);
                    return;
                }

                _db.AddCurriculum(Convert.ToInt32(cmbCurriculumDiscipline.SelectedValue),
                    Convert.ToInt32(cmbCurriculumProfile.SelectedValue), hours);
                ReloadAll();
                ShowSnack("Учебный план успешно добавлен");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteCurriculum_Click(object sender, RoutedEventArgs e)
        {
            if (dgvCurriculums.SelectedItem is not DataRowView row) { ShowSnack("Выберите учебный план в таблице", true); return; }
            try { _db.DeleteCurriculum(Convert.ToInt32(row["ID"]!)); ReloadAll(); ShowSnack("Учебный план удален"); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnAddWorkload_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (cmbWorkloadEmployee.SelectedValue == null || cmbWorkloadCurriculum.SelectedValue == null)
                {
                    ShowSnack("Выберите сотрудника и учебный план", true);
                    return;
                }
                if (!int.TryParse(txtHours.Text, out var hours) || hours <= 0 || hours % 36 != 0)
                {
                    ShowSnack("Часы должны быть положительными и кратны 36 (36, 72, 108...)", true);
                    return;
                }

                string lessonType = (cmbLessonType.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "Лекция";

                _db.AddWorkload(Convert.ToInt32(cmbWorkloadEmployee.SelectedValue),
                    Convert.ToInt32(cmbWorkloadCurriculum.SelectedValue), lessonType, hours);
                ReloadAll();
                txtHours.Text = "36";
                ShowSnack("Нагрузка добавлена");
            }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void BtnDeleteWorkload_Click(object sender, RoutedEventArgs e)
        {
            if (dgvWorkloads.SelectedItem is not DataRowView row) { ShowSnack("Выберите запись в таблице", true); return; }
            try { _db.DeleteWorkload(Convert.ToInt32(row["ID"]!)); ReloadAll(); }
            catch (Exception ex) { ShowSnack(ex.Message, true); }
        }

        private void LoadReport(Func<List<Dictionary<string, object?>>> reportFunc, string reportName)
        {
            try
            {
                dgvReports.ItemsSource = null;
                dgvReports.AutoGenerateColumns = true;
                var data = reportFunc();
                if (data == null || data.Count == 0)
                {
                    ShowSnack($"Отчет «{reportName}» не содержит данных.\n\nПроверьте, что в БД есть связанные записи.", false);
                    return;
                }
                dgvReports.ItemsSource = _db.ConvertToDataTable(data).DefaultView;
            }
            catch (Exception ex)
            {
                dgvReports.ItemsSource = null;
                ShowSnack($"Ошибка отчета «{reportName}»:\n{ex.Message}", true);
            }
        }

        private void BtnPhoneDirectory_Click(object sender, RoutedEventArgs e) => LoadReport(_db.GetPhoneDirectory, "Телефонный справочник");
        private void BtnDegreesReport_Click(object sender, RoutedEventArgs e) => LoadReport(_db.GetDegreesReport, "Ученые степени");
        private void BtnWorkloadReport_Click(object sender, RoutedEventArgs e) => LoadReport(_db.GetWorkloadReport, "Нагрузка по кафедрам");

        private void BtnExperienceReport_Click(object sender, RoutedEventArgs e)
        {
            if (int.TryParse(txtMaxExperience.Text, out int max))
                LoadReport(() => _db.GetEmployeesByExperience(max), $"Стаж до {max} лет");
            else
                ShowSnack("Введите корректное число лет для отчета", true);
        }

        private void BtnExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            if (dgvReports.ItemsSource is not DataView view || view.Count == 0)
            {
                ShowSnack("Сначала сформируйте отчет (нет данных для экспорта)", true);
                return;
            }
            try
            {
                var dt = view.ToTable();
                string filePath = Path.Combine(_exportPath, $"Report_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx");
                using var workbook = new XLWorkbook();
                var worksheet = workbook.Worksheets.Add(dt, "Отчет");
                worksheet.Columns().AdjustToContents();
                workbook.SaveAs(filePath);
                ShowSnack($"✓ Excel успешно сохранен:\n{filePath}");
            }
            catch (Exception ex) { ShowSnack("Ошибка при сохранении Excel:\n" + ex.Message, true); }
        }

        private void BtnExportToPdf_Click(object sender, RoutedEventArgs e)
        {
            if (dgvReports.ItemsSource is not DataView view || view.Count == 0)
            {
                ShowSnack("Сначала сформируйте отчет (нет данных для экспорта)", true);
                return;
            }
            try
            {
                var dt = view.ToTable();
                string filePath = Path.Combine(_exportPath, $"Report_{DateTime.Now:yyyyMMdd_HHmmss}.pdf");

                Document.Create(container =>
                {
                    container.Page(page =>
                    {
                        page.Size(PageSizes.A4.Landscape());
                        page.Margin(20);
                        page.DefaultTextStyle(x => x.FontSize(10));
                        page.Header().Text("Отчет по базе данных ВУЗа").SemiBold().FontSize(16).AlignCenter();
                        page.Content().Table(table =>
                        {
                            table.ColumnsDefinition(columns =>
                            {
                                foreach (DataColumn col in dt.Columns) columns.RelativeColumn();
                            });
                            table.Header(header =>
                            {
                                foreach (DataColumn col in dt.Columns)
                                    header.Cell().Border(1).Background(Colors.Grey.Lighten2).Padding(5).Text(col.ColumnName).Bold();
                            });
                            foreach (DataRow row in dt.Rows)
                                foreach (var item in row.ItemArray)
                                    table.Cell().Border(1).Padding(5).Text(item?.ToString() ?? "");
                        });
                        page.Footer().AlignRight().Text(x =>
                        {
                            x.Span("Стр. ");
                            x.CurrentPageNumber();
                            x.Span(" из ");
                            x.TotalPages();
                        });
                    });
                }).GeneratePdf(filePath);

                ShowSnack($"✓ PDF успешно сохранен:\n{filePath}");
            }
            catch (Exception ex) { ShowSnack("Ошибка при сохранении PDF:\n" + ex.Message, true); }
        }
    }
}