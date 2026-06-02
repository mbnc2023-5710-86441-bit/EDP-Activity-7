using System;
using MySql.Data.MySqlClient;

namespace WorkSphereIS.Database
{
    public static class DBConnection
    {
        // ── Change Pwd="" if your MySQL root has a password ────────
        private const string ConnStr =
            "Server=localhost;Port=3306;Database=worksphere;Uid=root;Pwd=;";

        public static MySqlConnection GetConnection()
        {
            var conn = new MySqlConnection(ConnStr);
            conn.Open();
            return conn;
        }
    }
}

