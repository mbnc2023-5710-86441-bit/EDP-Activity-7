using System;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace WorkSphereIS.Helpers
{
    public static class Utils
    {
        public static string HashPassword(string password)
        {
            using (var sha = SHA256.Create())
            {
                byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(password));
                var sb = new StringBuilder();
                foreach (byte b in bytes)
                    sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }

        public static string GenerateOTP()
        {
            var rng = new Random();
            return rng.Next(100000, 999999).ToString();
        }

        public static bool IsValidEmail(string email)
        {
            if (string.IsNullOrWhiteSpace(email)) return false;
            return Regex.IsMatch(email,
                @"^[^@\s]+@[^@\s]+\.[^@\s]+$",
                RegexOptions.IgnoreCase);
        }

        public static string Truncate(string value, int maxLength)
        {
            if (string.IsNullOrEmpty(value)) return value;
            return value.Length <= maxLength
                ? value
                : value.Substring(0, maxLength) + "…";
        }

        public static string FormatPeso(double amount)
        {
            return string.Format("₱{0:N0}", amount);
        }
    }
}
