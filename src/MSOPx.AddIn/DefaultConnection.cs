using System;
using Microsoft.Win32;

namespace MSOPx.AddIn
{
    /// <summary>
    /// The address that new plans start with, per Windows user. The token for it is in <see cref="TokenStore"/>.
    /// </summary>
    internal static class DefaultConnection
    {
        private const string KeyName = @"Software\MSOPx", ValueName = "Url";

        /// <summary>Null if there is none yet.</summary>
        public static string Url
        {
            get
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(KeyName))
                {
                    return key?.GetValue(ValueName) is string url && url.Trim().Length > 0 ? url : null;
                }
            }

            set
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(KeyName))
                {
                    key.SetValue(ValueName, value);
                }
            }
        }

        public static bool IsSame(string url, string other) => other != null && url != null
            && string.Equals(url.Trim().TrimEnd('/'), other.Trim().TrimEnd('/'), StringComparison.OrdinalIgnoreCase);
    }
}
