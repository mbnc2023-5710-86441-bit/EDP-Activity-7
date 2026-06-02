namespace WorkSphereIS.Helpers
{
    public static class Session
    {
        public static int    UserId   { get; set; }
        public static string Username { get; set; } = "";
        public static string Email    { get; set; } = "";
        public static string FullName { get; set; } = "";
        public static string Role     { get; set; } = "";
        public static bool   IsActive { get; set; }

        public static void Clear()
        {
            UserId   = 0;
            Username = "";
            Email    = "";
            FullName = "";
            Role     = "";
            IsActive = false;
        }
    }
}
