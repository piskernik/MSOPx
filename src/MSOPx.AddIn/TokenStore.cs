using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;

namespace MSOPx.AddIn
{
    /// <summary>API tokens in the Windows Credential Manager, one per instance.</summary>
    internal static class TokenStore
    {
        private const int Generic = 1;
        private const int PersistLocalMachine = 2;
        private const int NotFound = 1168;

        /// <summary>Null if there is no token for this instance.</summary>
        public static string Read(string url)
        {
            if (!CredRead(Target(url), Generic, 0, out IntPtr pointer))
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

        public static void Write(string url, string token)
        {
            byte[] bytes = Encoding.Unicode.GetBytes(token);
            IntPtr blob = Marshal.AllocHGlobal(bytes.Length);
            try
            {
                Marshal.Copy(bytes, 0, blob, bytes.Length);
                var credential = new Credential
                {
                    Type = Generic,
                    TargetName = Target(url),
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

        private static string Target(string url) => "MSOPx:" + url.Trim().TrimEnd('/').ToLowerInvariant();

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

        [DllImport("advapi32.dll")]
        private static extern void CredFree(IntPtr credential);
    }
}
