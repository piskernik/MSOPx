using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace MSOPx.Core
{
    /// <summary>
    /// State of the last sync, stored in the plan as <c>v1|GUID|lockVersion|hash</c>, or if MSOPx has set the
    /// effort or the assignee as <c>v2|GUID|lockVersion|hash|hours|assignee id</c>. An empty part means "not set".
    /// </summary>
    public sealed class SyncState
    {
        public SyncState(Guid taskGuid, int lockVersion, string hash, decimal? estimatedHours = null, int? assigneeId = null)
        {
            TaskGuid = taskGuid;
            LockVersion = lockVersion;
            Hash = hash;
            EstimatedHours = estimatedHours;
            AssigneeId = assigneeId;
        }

        public Guid TaskGuid { get; }
        public int LockVersion { get; }
        public string Hash { get; }

        /// <summary>The effort as set by MSOPx, otherwise null.</summary>
        public decimal? EstimatedHours { get; }

        /// <summary>The assignee as set by MSOPx, otherwise null.</summary>
        public int? AssigneeId { get; }

        /// <summary>The state to store once <paramref name="workPackage"/> has been written and read back.</summary>
        /// <param name="desired">What was sent, null if nothing.</param>
        public static SyncState For(PlanTask task, RemoteWorkPackage workPackage, DesiredWorkPackage? desired) =>
            new SyncState(task.Guid, workPackage.LockVersion, HashOf(workPackage, task.IsSummary),
                desired?.EstimatedHours == null ? null : workPackage.EstimatedHours,
                desired?.Assignee == null ? null : workPackage.AssigneeId);

        /// <summary>The one notation used everywhere: OpenProject's exact filter is case-sensitive.</summary>
        public static string FormatGuid(Guid guid) => guid.ToString("D").ToUpperInvariant();

        public static bool TryParse(string? text, out SyncState? state)
        {
            state = null;
            string[] parts = (text ?? "").Split('|');
            bool hasDetails = parts.Length == 6 && parts[0] == "v2";
            if (!(hasDetails || (parts.Length == 4 && parts[0] == "v1")) || !Guid.TryParse(parts[1], out Guid guid)
                || !int.TryParse(parts[2], NumberStyles.None, CultureInfo.InvariantCulture, out int lockVersion))
            {
                return false;
            }

            decimal? hours = null;
            int? assignee = null;
            if (hasDetails)
            {
                hours = decimal.TryParse(parts[4], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture,
                    out decimal h) ? h : (decimal?)null;
                assignee = int.TryParse(parts[5], NumberStyles.None, CultureInfo.InvariantCulture, out int a) ? a : (int?)null;
            }

            state = new SyncState(guid, lockVersion, parts[3], hours, assignee);
            return true;
        }

        public override string ToString()
        {
            string common = string.Join("|", FormatGuid(TaskGuid), LockVersion.ToString(CultureInfo.InvariantCulture), Hash);
            return EstimatedHours == null && AssigneeId == null
                ? "v1|" + common
                : string.Join("|", "v2", common, FormatHours(EstimatedHours),
                    AssigneeId?.ToString(CultureInfo.InvariantCulture));
        }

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

        internal static string? FormatHours(decimal? hours) => hours?.ToString("0.##", CultureInfo.InvariantCulture);

        internal static string? FormatDate(DateTime? date) =>
            date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }
}
