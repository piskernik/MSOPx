using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>Compares plan and OpenProject. Pure function: no network, no Office, no side effects.</summary>
    public static class SyncDiff
    {
        internal const int MaxSubjectLength = 255;

        public static SyncPlan Compute(PlanSnapshot plan, RemoteSnapshot remote, TypeMapping types)
        {
            var result = new SyncPlan();
            var linker = new TaskLinker(plan, remote);
            result.WarningList.AddRange(linker.Warnings);
            foreach (KeyValuePair<Guid, RemoteWorkPackage> pair in linker.Linked)
            {
                result.LinkMap[pair.Key] = pair.Value.Id;
            }

            Dictionary<Guid, PlanTask> tasks = plan.Tasks.ToDictionary(t => t.Guid);
            foreach (PlanTask task in ParentsFirst(plan.Tasks, tasks))
            {
                if (!IsSynced(task))
                {
                    WarningCode reason = task.IsActive ? WarningCode.EmptyName : WarningCode.InactiveTask;
                    result.WarningList.Add(new SyncWarning(reason, task.Guid));
                    continue;
                }

                DesiredWorkPackage desired = Map(task, tasks, linker, remote.Calendar, types, result);
                result.DesiredMap[task.Guid] = desired;
                Compare(task, desired, linker, result);
            }

            var linkedIds = new HashSet<int>(result.LinkMap.Values);
            foreach (RemoteWorkPackage wp in remote.WorkPackages)
            {
                if (TaskLinker.GuidOf(wp) is Guid guid && !tasks.ContainsKey(guid) && !linkedIds.Contains(wp.Id))
                {
                    result.ItemList.Add(new SyncItem(
                        SyncAction.Orphan, null, wp.Id, wp.LockVersion, wp.Subject, Array.Empty<FieldChange>()));
                }
            }

            RelationDiff.Compute(plan, remote, tasks, result);
            return result;
        }

        internal static bool IsSynced(PlanTask task) => task.IsActive && !string.IsNullOrWhiteSpace(task.Name);

        internal static PlanTask? ParentOf(PlanTask task, IReadOnlyDictionary<Guid, PlanTask> tasks) =>
            task.ParentGuid is Guid guid && tasks.TryGetValue(guid, out PlanTask? parent) ? parent : null;

        /// <summary>The last day of work. Finishing at 0:00 (24-hour calendar) means the day before.</summary>
        internal static DateTime? FinishDay(PlanTask task) =>
            task.Finish is DateTime finish && finish == finish.Date && task.Start < finish
                ? finish.AddDays(-1)
                : task.Finish?.Date;

        private static List<PlanTask> ParentsFirst(IEnumerable<PlanTask> source, IReadOnlyDictionary<Guid, PlanTask> tasks)
        {
            var ordered = new List<PlanTask>();
            var seen = new HashSet<Guid>();

            void Visit(PlanTask task)
            {
                if (!seen.Add(task.Guid))
                {
                    return;
                }

                if (ParentOf(task, tasks) is PlanTask parent)
                {
                    Visit(parent);
                }

                ordered.Add(task);
            }

            foreach (PlanTask task in source)
            {
                Visit(task);
            }

            return ordered;
        }

        private static DesiredWorkPackage Map(PlanTask task, IReadOnlyDictionary<Guid, PlanTask> tasks,
            TaskLinker linker, WorkCalendar calendar, TypeMapping types, SyncPlan result)
        {
            // OpenProject allows no children below a milestone, so being a summary wins.
            bool isMilestone = task.IsMilestone && !task.IsSummary;
            var desired = new DesiredWorkPackage
            {
                Subject = MapSubject(task, result),
                IsSummary = task.IsSummary,
                IsMilestone = isMilestone,
                TypeId = task.IsSummary ? types.SummaryTypeId : isMilestone ? types.MilestoneTypeId : types.TaskTypeId,
            };

            if (!task.IsSummary)
            {
                desired.DueDate = isMilestone ? task.Finish?.Date : FinishDay(task);
                desired.StartDate = isMilestone ? desired.DueDate : task.Start?.Date;
                desired.IgnoreNonWorkingDays = new[] { desired.StartDate, desired.DueDate }
                    .Any(d => d is DateTime date && !calendar.IsWorkingDay(date));
            }

            PlanTask? parent = ParentOf(task, tasks);
            while (parent != null && !IsSynced(parent))
            {
                parent = ParentOf(parent, tasks);
            }

            if (parent != null)
            {
                if (linker.Linked.TryGetValue(parent.Guid, out RemoteWorkPackage? parentWp))
                {
                    desired.ParentId = parentWp.Id;
                }
                else if (linker.Missing.ContainsKey(parent.Guid)
                    && linker.Linked.TryGetValue(task.Guid, out RemoteWorkPackage? own))
                {
                    // The user has yet to decide about the parent. Leave the child where it is.
                    desired.ParentId = own.ParentId;
                }
                else
                {
                    desired.ParentTaskGuid = parent.Guid;
                }
            }

            return desired;
        }

        private static string MapSubject(PlanTask task, SyncPlan result)
        {
            string subject = task.Name.Trim();
            if (subject.Length <= MaxSubjectLength)
            {
                return subject;
            }

            result.WarningList.Add(new SyncWarning(WarningCode.SubjectTruncated, task.Guid));
            int length = char.IsHighSurrogate(subject[MaxSubjectLength - 1]) ? MaxSubjectLength - 1 : MaxSubjectLength;
            return subject.Substring(0, length).TrimEnd();
        }

        private static void Compare(PlanTask task, DesiredWorkPackage desired, TaskLinker linker, SyncPlan result)
        {
            if (linker.Missing.TryGetValue(task.Guid, out int missingId))
            {
                result.ItemList.Add(new SyncItem(
                    SyncAction.RemoteMissing, task.Guid, missingId, null, desired.Subject, Array.Empty<FieldChange>()));
                return;
            }

            if (!linker.Linked.TryGetValue(task.Guid, out RemoteWorkPackage? wp))
            {
                result.ItemList.Add(new SyncItem(
                    SyncAction.Create, task.Guid, null, null, desired.Subject, Changes(desired, null)));
                return;
            }

            SyncState? state = TaskLinker.StateOf(task);
            bool remoteUnchanged = state != null && state.Matches(wp);
            List<FieldChange> changes = Changes(desired, wp);
            if (TaskLinker.GuidOf(wp) != task.Guid)
            {
                changes.Add(new FieldChange(SyncField.MspGuid, wp.MspGuid, SyncState.FormatGuid(task.Guid)));
            }

            if (changes.Count == 0)
            {
                if (!remoteUnchanged || task.WorkPackageIdText != wp.Id.ToString(CultureInfo.InvariantCulture))
                {
                    result.StateUpdateList.Add(task.Guid);
                }

                return;
            }

            // Without a state there is no evidence of a change in OpenProject, so it is a plain update.
            SyncAction action = state == null || remoteUnchanged ? SyncAction.Update : SyncAction.Conflict;
            result.ItemList.Add(new SyncItem(action, task.Guid, wp.Id, wp.LockVersion, desired.Subject, changes));
        }

        private static List<FieldChange> Changes(DesiredWorkPackage desired, RemoteWorkPackage? wp)
        {
            var changes = new List<FieldChange>();

            void Add(SyncField field, string? oldValue, string? newValue, bool force = false)
            {
                if (force || oldValue != newValue)
                {
                    changes.Add(new FieldChange(field, oldValue, newValue));
                }
            }

            Add(SyncField.Subject, wp?.Subject, desired.Subject);
            Add(SyncField.Type, Text(wp?.TypeId), Text(desired.TypeId));
            Add(SyncField.Parent, Text(wp?.ParentId), Text(desired.ParentId), force: desired.ParentTaskGuid != null);
            if (!desired.IsSummary)
            {
                Add(SyncField.StartDate, SyncState.FormatDate(wp?.StartDate), SyncState.FormatDate(desired.StartDate));
                Add(SyncField.DueDate, SyncState.FormatDate(wp?.DueDate), SyncState.FormatDate(desired.DueDate));
                Add(SyncField.ScheduleManually, Text(wp?.ScheduleManually), Text(desired.ScheduleManually));
                Add(SyncField.IgnoreNonWorkingDays, Text(wp?.IgnoreNonWorkingDays), Text(desired.IgnoreNonWorkingDays));
            }

            return changes;
        }

        private static string? Text(int? value) => value?.ToString(CultureInfo.InvariantCulture);

        private static string? Text(bool? value) => value == null ? null : value.Value ? "true" : "false";
    }
}
