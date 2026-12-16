using System;
using System.Collections.Generic;
using Npgsql;
using NpgsqlTypes;

namespace UniversityStaff
{
    public class DatabaseService
    {
        private readonly string _connectionString;

        public DatabaseService(
            string host = "localhost",
            int port = 5432,
            string database = "postgres",
            string user = "postgres",
            string password = "")
        {
            _connectionString = $"Host={host};Port={port};Database={database};Username={user};Password={password};";
        }

        private NpgsqlConnection OpenConnection()
        {
            var conn = new NpgsqlConnection(_connectionString);
            conn.Open();
            return conn;
        }

        private List<Dictionary<string, object?>> Query(string sql, params NpgsqlParameter[] parameters)
        {
            var result = new List<Dictionary<string, object?>>();
            using var conn = OpenConnection();
            using var cmd = new NpgsqlCommand(sql, conn);
            if (parameters.Length > 0) cmd.Parameters.AddRange(parameters);
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                var row = new Dictionary<string, object?>();
                for (int i = 0; i < reader.FieldCount; i++)
                    row[reader.GetName(i)] = reader.IsDBNull(i) ? null : reader.GetValue(i);
                result.Add(row);
            }
            return result;
        }

        private void Execute(string sql, params NpgsqlParameter[] parameters)
        {
            using var conn = OpenConnection();
            using var cmd = new NpgsqlCommand(sql, conn);
            if (parameters.Length > 0) cmd.Parameters.AddRange(parameters);
            cmd.ExecuteNonQuery();
        }

        private int ExecuteScalarInt(string sql, params NpgsqlParameter[] parameters)
        {
            using var conn = OpenConnection();
            using var cmd = new NpgsqlCommand(sql, conn);
            if (parameters.Length > 0) cmd.Parameters.AddRange(parameters);
            var result = cmd.ExecuteScalar();
            return result == null || result == DBNull.Value ? 0 : Convert.ToInt32(result);
        }

        public List<Dictionary<string, object?>> GetEmployees() => Query("SELECT * FROM fn_get_employees()");
        public List<Dictionary<string, object?>> GetPhones() => Query("SELECT * FROM fn_get_phones()");
        public List<Dictionary<string, object?>> GetDepartments() => Query("SELECT * FROM fn_get_departments()");
        public List<Dictionary<string, object?>> GetEmployments() => Query("SELECT * FROM fn_get_employments()");
        public List<Dictionary<string, object?>> GetQualifications() => Query("SELECT * FROM fn_get_qualifications()");
        public List<Dictionary<string, object?>> GetDisciplines() => Query("SELECT * FROM fn_get_disciplines()");
        public List<Dictionary<string, object?>> GetProfiles() => Query("SELECT * FROM fn_get_profiles()");
        public List<Dictionary<string, object?>> GetWorkloads() => Query("SELECT * FROM fn_get_workloads()");
        public List<Dictionary<string, object?>> GetCurriculums() => Query("SELECT * FROM fn_get_curriculums()");

        public List<Dictionary<string, object?>> SearchEmployeesByFIO(string fio) =>
            Query("SELECT * FROM fn_get_employees() WHERE \"Фамилия\" ILIKE @f",
                new NpgsqlParameter("f", "%" + fio + "%"));

        public List<Dictionary<string, object?>> GetPhoneDirectory() => Query("SELECT * FROM vw_phone_directory");
        public List<Dictionary<string, object?>> GetDegreesReport() => Query("SELECT * FROM vw_degrees");
        public List<Dictionary<string, object?>> GetWorkloadReport() => Query("SELECT * FROM vw_workload_report");

        public List<Dictionary<string, object?>> GetEmployeesByExperience(int maxExp) =>
            Query("SELECT * FROM vw_employees_by_exp WHERE \"Общий стаж\" <= @m",
                new NpgsqlParameter("m", maxExp));

        public int AddEmployee(string surname, string name, string? patronymic,
                               DateTime birthDate, string? specialty,
                               string? qualification, int experience) =>
            ExecuteScalarInt("SELECT fn_add_employee(@s, @n, @p, @d, @sp, @q, @e)",
                new NpgsqlParameter("s", surname),
                new NpgsqlParameter("n", name),
                new NpgsqlParameter("p", (object?)patronymic ?? DBNull.Value),
                new NpgsqlParameter("d", NpgsqlDbType.Date) { Value = birthDate },
                new NpgsqlParameter("sp", (object?)specialty ?? DBNull.Value),
                new NpgsqlParameter("q", (object?)qualification ?? DBNull.Value),
                new NpgsqlParameter("e", experience));

        public void UpdateEmployee(int id, string surname, string name, string? patronymic, int experience) =>
            Execute("SELECT fn_update_employee(@id, @s, @n, @p, @e)",
                new NpgsqlParameter("id", id),
                new NpgsqlParameter("s", surname),
                new NpgsqlParameter("n", name),
                new NpgsqlParameter("p", (object?)patronymic ?? DBNull.Value),
                new NpgsqlParameter("e", experience));

        public void DeleteEmployee(int id) =>
            Execute("SELECT fn_delete_employee(@id)", new NpgsqlParameter("id", id));

        public int AddPhone(int employeeId, string type, string number) =>
            ExecuteScalarInt("SELECT fn_add_phone(@e, @t, @n)",
                new NpgsqlParameter("e", employeeId),
                new NpgsqlParameter("t", type),
                new NpgsqlParameter("n", number));

        public void DeletePhone(int id) =>
            Execute("SELECT fn_delete_phone(@id)", new NpgsqlParameter("id", id));

        public int AddDepartment(string name, string type, string? phone, int? parentId) =>
            ExecuteScalarInt("SELECT fn_add_department(@n, @t, @p, @par)",
                new NpgsqlParameter("n", name),
                new NpgsqlParameter("t", type),
                new NpgsqlParameter("p", (object?)phone ?? DBNull.Value),
                new NpgsqlParameter("par", (object?)parentId ?? DBNull.Value));

        public void DeleteDepartment(int id) =>
            Execute("SELECT fn_delete_department(@id)", new NpgsqlParameter("id", id));

        public int AddEmployment(int employeeId, int departmentId, string position, decimal rate) =>
            ExecuteScalarInt("SELECT fn_add_employment(@e, @d, @p, @r)",
                new NpgsqlParameter("e", employeeId),
                new NpgsqlParameter("d", departmentId),
                new NpgsqlParameter("p", position),
                new NpgsqlParameter("r", rate) { NpgsqlDbType = NpgsqlDbType.Numeric });

        public void DeleteEmployment(int id) =>
            Execute("SELECT fn_delete_employment(@id)", new NpgsqlParameter("id", id));

        public int AddQualification(int employeeId, string? degree, string? title, string? document) =>
            ExecuteScalarInt("SELECT fn_add_qualification(@e, @deg, @t, @doc)",
                new NpgsqlParameter("e", employeeId),
                new NpgsqlParameter("deg", (object?)degree ?? DBNull.Value),
                new NpgsqlParameter("t", (object?)title ?? DBNull.Value),
                new NpgsqlParameter("doc", (object?)document ?? DBNull.Value));

        public void DeleteQualification(int id) =>
            Execute("SELECT fn_delete_qualification(@id)", new NpgsqlParameter("id", id));

        public int AddDiscipline(string name, string cycle) =>
            ExecuteScalarInt("SELECT fn_add_discipline(@n, @c)",
                new NpgsqlParameter("n", name),
                new NpgsqlParameter("c", cycle));

        public void DeleteDiscipline(int id) =>
            Execute("SELECT fn_delete_discipline(@id)", new NpgsqlParameter("id", id));

        public int AddProfile(string name, string? code) =>
            ExecuteScalarInt("SELECT fn_add_profile(@n, @c)",
                new NpgsqlParameter("n", name),
                new NpgsqlParameter("c", (object?)code ?? DBNull.Value));

        public void DeleteProfile(int id) =>
            Execute("SELECT fn_delete_profile(@id)", new NpgsqlParameter("id", id));

        // --- НОВЫЕ МЕТОДЫ ДЛЯ УЧЕБНОГО ПЛАНА ---
        public int AddCurriculum(int disciplineId, int profileId, int hours) =>
            ExecuteScalarInt("SELECT fn_add_curriculum(@d, @p, @h)",
                new NpgsqlParameter("d", disciplineId),
                new NpgsqlParameter("p", profileId),
                new NpgsqlParameter("h", hours));

        public void DeleteCurriculum(int id) =>
            Execute("SELECT fn_delete_curriculum(@id)", new NpgsqlParameter("id", id));
        // ---------------------------------------

        public int AddWorkload(int employeeId, int curriculumId, string lessonType, int hours) =>
            ExecuteScalarInt("SELECT fn_add_workload(@e, @c, @t, @h)",
                new NpgsqlParameter("e", employeeId),
                new NpgsqlParameter("c", curriculumId),
                new NpgsqlParameter("t", lessonType),
                new NpgsqlParameter("h", hours));

        public void DeleteWorkload(int id) =>
            Execute("SELECT fn_delete_workload(@id)", new NpgsqlParameter("id", id));

        public System.Data.DataTable ConvertToDataTable(List<Dictionary<string, object?>>? data)
        {
            var table = new System.Data.DataTable();
            if (data == null || data.Count == 0) return table;

            foreach (var key in data[0].Keys)
                table.Columns.Add(key, typeof(object));

            foreach (var row in data)
            {
                var dr = table.NewRow();
                foreach (var kvp in row)
                    dr[kvp.Key] = kvp.Value ?? DBNull.Value;
                table.Rows.Add(dr);
            }
            return table;
        }
        public string? CheckUser(string username, string password)
        {
            using var conn = OpenConnection();
            using var cmd = new NpgsqlCommand("SELECT role FROM app_users WHERE username = @u AND password = @p", conn);
            cmd.Parameters.AddWithValue("u", username);
            cmd.Parameters.AddWithValue("p", password);
            var result = cmd.ExecuteScalar();
            return result == null || result == DBNull.Value ? null : result.ToString();
        }
    }
    
}