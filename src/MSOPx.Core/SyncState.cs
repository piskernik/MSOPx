using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace MSOPx.Core
{
    /// <summary>
    /// What OpenProject held after the last sync, field by field, stored in the plan as
    /// <c>v3|GUID|lockVersion|name|type|parent|dates|hours|assignee id</c>. An empty part means "not set by MSOPx".
    /// Version 0.11 and before wrote one hash for the first four fields: <c>v1|GUID|lockVersion|hash</c> and
    /// <c>v2|GUID|lockVersion|hash|hours|assignee id</c>. Both are still read.
    /// </summary>
    public sealed class SyncState
    {
        /// <summary>Never equal to a real value: changed in OpenProject at a time when only the common hash was known.</summary>
        private const string Unknown = "?";

        /// <summary>OpenProject derives the dates of summaries, so they tell nothing.</summary>
        private const string Derived = "s";

        /// <summary>Name, type, parent, dates. Null for the old versions.</summary>
        private readonly string[]? _fields;

        /// <summary>A state in the format of version 0.11.</summary>
        public SyncState(Guid taskGuid, int lockVersion, string hash, decimal? estimatedHours = null, int? assigneeId = null)
        {
            TaskGuid = taskGuid;
            LockVersion = lockVersion;
            Hash = hash;
            EstimatedHours = estimatedHours;
            AssigneeId = assigneeId;
        }

        private SyncState(Guid taskGuid, int lockVersion, string[] fields, string hours, string assignee)
            : this(taskGuid, lockVersion, "", ParseHours(hours), ParseId(assignee))
        {
            _fields = fields;
        }

        public Guid TaskGuid { get; }
        public int LockVersion { get; }

        /// <summary>Empty in the current format.</summary>
        public string Hash { get; }

        /// <summary>The effort as set by MSOPx, otherwise null.</summary>
        public decimal? EstimatedHours { get; }

        /// <summary>The assignee as set by MSOPx, otherwise null.</summary>
        public int? AssigneeId { get; }

        /// <summary>The state to store once <paramref name="workPackage"/> has been written and read back.</summary>
        /// <param name="desired">What was sent, null if nothing.</param>
        public static SyncState For(PlanTask task, RemoteWorkPackage workPackage, DesiredWorkPackage? desired)
        {
            string Part(PlanField field, bool isSet = true) =>
                desired != null && desired.Carried.TryGetValue(field, out string? carried) ? carried
                : isSet ? Text(field, workPackage, task.IsSummary) : "";

            return new SyncState(task.Guid, workPackage.LockVersion,
                new[] { Part(PlanField.Name), Part(PlanField.Type), Part(PlanField.Outline), Part(PlanField.Dates) },
                Part(PlanField.Effort, desired?.EstimatedHours != null), Part(PlanField.Assignee, desired?.Assignee != null));
        }

        /// <summary>The one notation used everywhere: OpenProject's exact filter is case-sensitive.</summary>
        public static string FormatGuid(Guid guid) => guid.ToString("D").ToUpperInvariant();

        public static bool TryParse(string? text, out SyncState? state)
        {
            state = null;
            string[] parts = (text ?? "").Split('|');
            bool isKnown = (parts[0] == "v1" && parts.Length == 4) || (parts[0] == "v2" && parts.Length == 6)
                || (parts[0] == "v3" && parts.Length == 9);
            if (!isKnown || !Guid.TryParse(parts[1], out Guid guid)
                || !int.TryParse(parts[2], NumberStyles.None, CultureInfo.InvariantCulture, out int lockVersion))
            {
                return false;
            }

            state = parts[0] == "v3"
                ? new SyncState(guid, lockVersion, new[] { parts[3], parts[4], parts[5], parts[6] }, parts[7], parts[8])
                : parts[0] == "v2" ? new SyncState(guid, lockVersion, parts[3], ParseHours(parts[4]), ParseId(parts[5]))
                : new SyncState(guid, lockVersion, parts[3]);
            return true;
        }

        /// <summary>The same text for a task that got a new GUID.</summary>
        internal static string Rename(string text, Guid taskGuid)
        {
            string[] parts = text.Split('|');
            parts[1] = FormatGuid(taskGuid);
            return string.Join("|", parts);
        }

        public override string ToString()
        {
            string common = FormatGuid(TaskGuid) + "|" + LockVersion.ToString(CultureInfo.InvariantCulture) + "|";
            string details = "|" + FormatHours(EstimatedHours) + "|" + AssigneeId?.ToString(CultureInfo.InvariantCulture);
            return _fields != null ? "v3|" + common + string.Join("|", _fields) + details
                : EstimatedHours == null && AssigneeId == null ? "v1|" + common + Hash
                : "v2|" + common + Hash + details;
        }

        /// <summary>True if the field no longer holds what MSOPx knows of, so somebody changed it in OpenProject.</summary>
        internal bool IsForeign(PlanField field, RemoteWorkPackage workPackage)
        {
            switch (field)
            {
                case PlanField.Effort:
                    return EstimatedHours != workPackage.EstimatedHours;
                case PlanField.Assignee:
                    return AssigneeId != workPackage.AssigneeId;
            }

            if (_fields == null)
            {
                return !Matches(workPackage);
            }

            string known = _fields[(int)field];
            return known.Length == 0 ? workPackage.StartDate != null || workPackage.DueDate != null
                : known != Derived && known != Text(field, workPackage, isSummary: false);
        }

        /// <summary>
        /// True if the value is the one stored after the last sync. The states of old versions cannot tell for a single
        /// field and return false. The scheduling mode does not count, the plan does not know it.
        /// </summary>
        internal bool Knows(PlanField field, RemoteWorkPackage value)
        {
            switch (field)
            {
                case PlanField.Effort:
                    return EstimatedHours == value.EstimatedHours;
                case PlanField.Assignee:
                    return AssigneeId == value.AssigneeId;
                default:
                    return _fields != null
                        && _fields[(int)field].TrimEnd('a') == Text(field, value, isSummary: false).TrimEnd('a');
            }
        }

        /// <summary>The state after the plan has taken over the fields, everything else stays as known.</summary>
        internal SyncState With(ISet<PlanField> fields, RemoteWorkPackage workPackage)
        {
            string Part(PlanField field) =>
                fields.Contains(field) ? Text(field, workPackage, isSummary: false) : Carry(field, workPackage);

            return new SyncState(TaskGuid, LockVersion,
                new[] { Part(PlanField.Name), Part(PlanField.Type), Part(PlanField.Outline), Part(PlanField.Dates) },
                Part(PlanField.Effort), Part(PlanField.Assignee));
        }

        /// <summary>The part to store again for a field that is not sent.</summary>
        internal string Carry(PlanField field, RemoteWorkPackage workPackage)
        {
            switch (field)
            {
                case PlanField.Effort:
                    return FormatHours(EstimatedHours) ?? "";
                case PlanField.Assignee:
                    return AssigneeId?.ToString(CultureInfo.InvariantCulture) ?? "";
                default:
                    return _fields != null ? _fields[(int)field]
                        : Matches(workPackage) ? Text(field, workPackage, isSummary: false) : Unknown;
            }
        }

        internal static string Text(PlanField field, RemoteWorkPackage wp, bool isSummary)
        {
            switch (field)
            {
                case PlanField.Name:
                    // Short, and free of the separator.
                    return Sha256(wp.Subject).Substring(0, 16);
                case PlanField.Type:
                    return wp.TypeId.ToString(CultureInfo.InvariantCulture);
                case PlanField.Outline:
                    return wp.ParentId?.ToString(CultureInfo.InvariantCulture) ?? "-";
                case PlanField.Dates:
                    return isSummary ? Derived
                        : FormatDate(wp.StartDate) + "/" + FormatDate(wp.DueDate) + (wp.ScheduleManually ? "" : "a");
                case PlanField.Effort:
                    return FormatHours(wp.EstimatedHours) ?? "";
                case PlanField.Assignee:
                    return wp.AssigneeId?.ToString(CultureInfo.InvariantCulture) ?? "";
                default:
                    throw new ArgumentOutOfRangeException(nameof(field));
            }
        }

        /// <summary>
        /// For the old versions. Both hash forms count, because the task may have turned from a leaf into a
        /// summary or back in the meantime.
        /// </summary>
        private bool Matches(RemoteWorkPackage workPackage) =>
            Hash == HashOf(workPackage, isSummary: false) || Hash == HashOf(workPackage, isSummary: true);

        // The subject comes last because it is the only part that may contain the separator.
        private static string HashOf(RemoteWorkPackage wp, bool isSummary) => Sha256(string.Join("|",
            wp.TypeId.ToString(CultureInfo.InvariantCulture),
            wp.ParentId?.ToString(CultureInfo.InvariantCulture),
            isSummary ? "summary" : FormatDate(wp.StartDate) + "/" + FormatDate(wp.DueDate),
            wp.Subject));

        internal static string Sha256(string text)
        {
            using (SHA256 sha = SHA256.Create())
            {
                return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(text))).Replace("-", "");
            }
        }

        private static decimal? ParseHours(string text) => decimal.TryParse(text, NumberStyles.AllowDecimalPoint,
            CultureInfo.InvariantCulture, out decimal hours) ? hours : (decimal?)null;

        private static int? ParseId(string text) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int id) ? id : (int?)null;

        internal static string? FormatHours(decimal? hours) => hours?.ToString("0.##", CultureInfo.InvariantCulture);

        internal static string? FormatDate(DateTime? date) =>
            date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }
}
