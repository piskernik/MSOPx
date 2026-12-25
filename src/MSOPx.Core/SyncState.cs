using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace MSOPx.Core
{
    /// <summary>State of the last sync, stored in the plan as <c>v1|GUID|lockVersion|hash</c>.</summary>
    public sealed class SyncState
    {
        private const string Version = "v1";

        public SyncState(Guid taskGuid, int lockVersion, string hash)
        {
            TaskGuid = taskGuid;
            LockVersion = lockVersion;
            Hash = hash;
        }

        public Guid TaskGuid { get; }
        public int LockVersion { get; }
        public string Hash { get; }

        /// <summary>The state to store once <paramref name="workPackage"/> has been written and read back.</summary>
        public static SyncState For(PlanTask task, RemoteWorkPackage workPackage) =>
            new SyncState(task.Guid, workPackage.LockVersion, HashOf(workPackage, task.IsSummary));

        /// <summary>The one notation used everywhere: OpenProject's exact filter is case-sensitive.</summary>
        public static string FormatGuid(Guid guid) => guid.ToString("D").ToUpperInvariant();

        public static bool TryParse(string? text, out SyncState? state)
        {
            state = null;
            string[] parts = (text ?? "").Split('|');
            if (parts.Length != 4 || parts[0] != Version || !Guid.TryParse(parts[1], out Guid guid)
                || !int.TryParse(parts[2], NumberStyles.None, CultureInfo.InvariantCulture, out int lockVersion))
            {
                return false;
            }

            state = new SyncState(guid, lockVersion, parts[3]);
            return true;
        }

        public override string ToString() =>
            string.Join("|", Version, FormatGuid(TaskGuid), LockVersion.ToString(CultureInfo.InvariantCulture), Hash);

        /// <summary>
        /// True if the fields led by Project are unchanged since the last sync. Both hash forms count,
        /// because the task may have turned from a leaf into a summary or back in the meantime.
        /// </summary>
        internal bool Matches(RemoteWorkPackage workPackage) =>
            Hash == HashOf(workPackage, isSummary: false) || Hash == HashOf(workPackage, isSummary: true);

        private static string HashOf(RemoteWorkPackage wp, bool isSummary)
        {
            // The subject comes last because it is the only part that may contain the separator.
            string text = string.Join("|",
                wp.TypeId.ToString(CultureInfo.InvariantCulture),
                wp.ParentId?.ToString(CultureInfo.InvariantCulture),
                isSummary ? "summary" : FormatDate(wp.StartDate) + "/" + FormatDate(wp.DueDate),
                wp.Subject);
            using (SHA256 sha = SHA256.Create())
            {
                return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(text))).Replace("-", "");
            }
        }

        internal static string? FormatDate(DateTime? date) =>
            date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }
}
