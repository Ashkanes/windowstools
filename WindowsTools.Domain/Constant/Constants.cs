using TATA.Common.Enums;

namespace WindowsTools.Domain.Constant
{
    public class Constants
    {
        public static Systems CurrentSystem;
        public static Dictionary<string, LogBehaviour> LoggedEntities = new Dictionary<string, LogBehaviour>();
        public static Dictionary<string, Dictionary<string, LogBehaviour>> IgnoredLoggedProperties = new Dictionary<string, Dictionary<string, LogBehaviour>>();
        public static DateTime ApplicationStartDate;

        #region LockObjects
        public static object LockObject01 = new object();
        public static object LockObject02 = new object();
        public static Dictionary<string, object> LockObjectDictionary01 = new Dictionary<string, object>();
        #endregion
    }
}
