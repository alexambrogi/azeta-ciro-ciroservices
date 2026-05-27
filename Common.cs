namespace CiroServices
{
    internal class Common
    {
        internal static IConfiguration Configuration { get; set; } = null!;
        internal static int DefaultCommandTimeout { get; set; }
        internal static ConnectionData ConnectionDataToCiro { get; set; } = null!;
        internal static ConnectionData ConnectionDataToSister { get; set; } = null!;
        internal static int TimeZoneAdd { get; set; }
    }
}
