using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;

namespace MSOPx.AddIn
{
    /// <summary>
    /// API tokens in the Windows Credential Manager: one per instance, and one more for each plan that uses another.
    /// </summary>
    internal static class TokenStore
    {
        private const int Generic = 1;
        private const int PersistLocalMachine = 2;
        private const int NotFound = 1168;

        /// <summary>Null if there is no token.</summary>
        /// <param name="planKey">Null for the token shared by all plans of this instance.</param>
        public static string Read(string url, string planKey = null)
        {
            if (!CredRead(Target(url, planKey), Generic, 0, out IntPtr pointer))
            {
                int error = Marshal.GetLastWin32Error();
                if (error == NotFound)
                {
                    return null;
                }

                throw new Win32Exception(error);
            }

            try
            {
                var credential = (Credential)Marshal.PtrToStructure(pointer, typeof(Credential));
                var bytes = new byte[credential.BlobSize];
                if (bytes.Length > 0)
                {
                    Marshal.Copy(credential.Blob, bytes, 0, bytes.Length);
                }

                return Encoding.Unicode.GetString(bytes);
            }
            finally
            {
                CredFree(pointer);
            }
        }

        public static void Write(string url, string token, string planKey = null)
        {
            byte[] bytes = Encoding.Unicode.GetBytes(token);
            IntPtr blob = Marshal.AllocHGlobal(bytes.Length);
            try
            {
                Marshal.Copy(bytes, 0, blob, bytes.Length);
                var credential = new Credential
                {
                    Type = Generic,
                    TargetName = Target(url, planKey),
                    BlobSize = bytes.Length,
                    Blob = blob,
                    Persist = PersistLocalMachine,
                    UserName = "apikey",
                };
                if (!CredWrite(ref credential, 0))
                {
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                }
            }
            finally
            {
                Marshal.FreeHGlobal(blob);
            }
        }

        /// <summary>Removes the token of a plan. Never the shared one, which other plans may need.</summary>
        public static void Delete(string url, string planKey)
        {
            if (planKey == null)
            {
                throw new ArgumentNullException(nameof(planKey));
            }

            if (!CredDelete(Target(url, planKey), Generic, 0) && Marshal.GetLastWin32Error() is int error && error != NotFound)
            {
                throw new Win32Exception(error);
            }
        }

        /// <summary>Addresses contain no "#", so a plan never gets the token of another instance.</summary>
        private static string Target(string url, string planKey) =>
            "MSOPx:" + url.Trim().TrimEnd('/').ToLowerInvariant() + (planKey == null ? "" : "#" + planKey);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct Credential
        {
            public int Flags;
            public int Type;
            public string TargetName;
            public string Comment;
            public long LastWritten;
            public int BlobSize;
            public IntPtr Blob;
            public int Persist;
            public int AttributeCount;
            public IntPtr Attributes;
            public string TargetAlias;
            public string UserName;
        }

        [DllImport("advapi32.dll", EntryPoint = "CredReadW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CredRead(string target, int type, int flags, out IntPtr credential);

        [DllImport("advapi32.dll", EntryPoint = "CredWriteW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CredWrite(ref Credential credential, int flags);

        [DllImport("advapi32.dll", EntryPoint = "CredDeleteW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CredDelete(string target, int type, int flags);

        [DllImport("advapi32.dll")]
        private static extern void CredFree(IntPtr credential);
    }
}
