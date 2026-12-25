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

        public static SyncPlan Compute(PlanSnapshot plan, RemoteSnapshot remote, TypeMapping types,
            SyncOptions? options = null)
        {
            options = options ?? new SyncOptions();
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
                linker.Linked.TryGetValue(task.Guid, out RemoteWorkPackage? current);
                MapEffort(task, desired, current, options);
                MapAssignee(task, desired, current, remote, options, result);
                ApplySettings(task, desired, current, options.Settings, result);
                result.DesiredMap[task.Guid] = desired;
                Compare(task, desired, linker, plan.Ledger, result);
            }

            foreach (RemoteWorkPackage wp in remote.WorkPackages)
            {
                if (linker.WhyWithoutTask(wp) is SyncAction reason)
                {
                    result.ItemList.Add(new SyncItem(
                        reason, null, wp.Id, wp.LockVersion, wp.Subject, Array.Empty<FieldChange>()));
                }
            }

            if (options.Settings.IsSynced(PlanField.Relations))
            {
                RelationDiff.Compute(plan, remote, tasks, result);
            }

            return result;
        }

        internal static bool IsSynced(PlanTask task) => task.IsActive && !string.IsNullOrWhiteSpace(task.Name);

        internal static PlanTask? ParentOf(PlanTask task, IReadOnlyDictionary<Guid, PlanTask> tasks) =>
            task.ParentGuid is Guid guid && tasks.TryGetValue(guid, out PlanTask? parent) ? parent : null;

        /// <summary>The next ancestor that takes part in the sync.</summary>
        internal static PlanTask? SyncedParentOf(PlanTask task, IReadOnlyDictionary<Guid, PlanTask> tasks)
        {
            PlanTask? parent = ParentOf(task, tasks);
            while (parent != null && !IsSynced(parent))
            {
                parent = ParentOf(parent, tasks);
            }

            return parent;
        }

        /// <summary>First and last day of work. A milestone has a single one.</summary>
        internal static (DateTime? Start, DateTime? Due) DaysOf(PlanTask task) =>
            task.IsMilestone ? (task.Finish?.Date, task.Finish?.Date) : (task.Start?.Date, FinishDay(task));

        /// <summary>The planned effort as sent to OpenProject, null if there is none.</summary>
        internal static decimal? HoursOf(PlanTask task) => task.IsSummary || task.WorkMinutes <= 0 ? (decimal?)null

            // OpenProject refuses an effort of zero for work that has begun.
            : Math.Max(RemoteWorkPackage.RoundHours(task.WorkMinutes / 60), 0.01m);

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
                (desired.StartDate, desired.DueDate) = DaysOf(task);
                desired.IgnoreNonWorkingDays = new[] { desired.StartDate, desired.DueDate }
                    .Any(d => d is DateTime date && !calendar.IsWorkingDay(date));
            }

            if (SyncedParentOf(task, tasks) is PlanTask parent)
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

        private static string CarryDetail(PlanTask task, PlanField field, RemoteWorkPackage? wp) =>
            wp == null ? "" : Carry(TaskLinker.StateOf(task), field, wp);

        private static void MapEffort(PlanTask task, DesiredWorkPackage desired, RemoteWorkPackage? current, SyncOptions options)
        {
            if (!options.SendEffort || !options.Settings.IsSynced(PlanField.Effort))
            {
                desired.Carried[PlanField.Effort] = CarryDetail(task, PlanField.Effort, current);
                return;
            }

            // OpenProject adds the effort of a summary to that of its children.
            if (!(HoursOf(task) is decimal hours))
            {
                decimal? sent = TaskLinker.StateOf(task)?.EstimatedHours;
                desired.ClearsEffort = sent != null && sent == current?.EstimatedHours;
                return;
            }

            desired.EstimatedHours = hours;
            if (options.CanWriteProgress && options.Settings.IsSynced(PlanField.Progress) && current?.PercentageDone == null && task.PercentComplete > 0)
            {
                desired.InitialPercentageDone = task.PercentComplete;
            }
        }

        private static void MapAssignee(PlanTask task, DesiredWorkPackage desired, RemoteWorkPackage? current,
            RemoteSnapshot remote, SyncOptions options, SyncPlan result)
        {
            if (options.Assignees.Count == 0 || task.IsSummary || !options.Settings.IsSynced(PlanField.Assignee))
            {
                desired.Carried[PlanField.Assignee] = CarryDetail(task, PlanField.Assignee, current);
                return;
            }

            if (task.Assignments.Count == 0)
            {
                int? sent = TaskLinker.StateOf(task)?.AssigneeId;
                desired.ClearsAssignee = sent != null && sent == current?.AssigneeId;
                return;
            }

            if (task.Assignments.Count > 1)
            {
                result.WarningList.Add(new SyncWarning(WarningCode.SeveralResources, task.Guid));
            }

            // Sorting is stable, so the order in the plan decides a tie.
            Guid resource = task.Assignments.OrderByDescending(a => a.WorkMinutes).First().ResourceGuid;
            if (!options.Assignees.TryGetValue(resource, out int id))
            {
                result.WarningList.Add(new SyncWarning(WarningCode.ResourceNotMapped, task.Guid));
                return;
            }

            desired.Assignee = remote.Assignees?.FirstOrDefault(p => p.Id == id);
            if (desired.Assignee == null)
            {
                // OpenProject would refuse the whole work package.
                result.WarningList.Add(new SyncWarning(WarningCode.AssigneeNotAvailable, task.Guid));
            }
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

        private static void Compare(PlanTask task, DesiredWorkPackage desired, TaskLinker linker, LinkLedger ledger,
            SyncPlan result)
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
            List<FieldChange> changes = Changes(desired, wp);

            // Without a state there is no evidence of a change in OpenProject, so it is a plain update.
            bool isConflict = state != null && changes.Any(c => GroupOf(c.Field) is PlanField f && state.IsForeign(f, wp));
            if (changes.Count > 0)
            {
                // The import leaves older GUIDs in place. The first change that is sent replaces them, a GUID alone
                // is not worth a request.
                if (state != null && state.LockVersion != wp.LockVersion && TaskLinker.GuidOf(wp) is Guid guid
                    && guid != task.Guid && guid != task.FormerGuid && !ledger.HasSeenGuidOf(wp))
                {
                    result.WarningList.Add(new SyncWarning(WarningCode.LinkTakenOver, task.Guid));
                }

                result.ItemList.Add(new SyncItem(isConflict ? SyncAction.Conflict : SyncAction.Update, task.Guid, wp.Id,
                    wp.LockVersion, desired.Subject, changes));
                return;
            }

            bool IsOutdated(PlanField field) => !desired.Carried.ContainsKey(field) && state!.IsForeign(field, wp);
            if (state == null || IsOutdated(PlanField.Name) || IsOutdated(PlanField.Type) || IsOutdated(PlanField.Outline)
                || (!task.IsSummary && IsOutdated(PlanField.Dates))
                || (desired.EstimatedHours != null && IsOutdated(PlanField.Effort))
                || (desired.Assignee != null && IsOutdated(PlanField.Assignee))
                || task.WorkPackageIdText != wp.Id.ToString(CultureInfo.InvariantCulture))
            {
                result.StateUpdateList.Add(task.Guid);
            }
        }

        /// <summary>Leaves out what is switched off, and what was changed in OpenProject if that wins.</summary>
        private static void ApplySettings(PlanTask task, DesiredWorkPackage desired, RemoteWorkPackage? wp,
            SyncSettings settings, SyncPlan result)
        {
            if (wp == null)
            {
                if (!settings.IsSynced(PlanField.Dates))
                {
                    desired.StartDate = desired.DueDate = null;
                    desired.IgnoreNonWorkingDays = desired.SendsSchedule = false;
                    desired.Carried[PlanField.Dates] = "";
                }

                return;
            }

            SyncState? state = TaskLinker.StateOf(task);

            // The type comes first, because it decides about the form of the dates.
            foreach (PlanField field in new[] { PlanField.Type, PlanField.Name, PlanField.Outline, PlanField.Dates,
                PlanField.Effort, PlanField.Assignee })
            {
                bool isOff = !settings.IsSynced(field);
                bool isKept = !isOff && settings.OpenProjectWins.Contains(field) && state != null && state.IsForeign(field, wp)
                    && Changes(desired, wp).Any(c => GroupOf(c.Field) == field);
                if (!isOff && !isKept)
                {
                    continue;
                }

                if (!desired.Carried.ContainsKey(field))
                {
                    desired.Carried[field] = Carry(state, field, wp);
                }

                Keep(desired, field, wp, isOff);
                if (isKept)
                {
                    result.WarningList.Add(new SyncWarning(WarningCode.KeptInOpenProject, task.Guid, field: field));
                }
            }
        }

        private static string Carry(SyncState? state, PlanField field, RemoteWorkPackage wp) =>
            state != null ? state.Carry(field, wp)
            : field == PlanField.Effort || field == PlanField.Assignee ? ""
            : SyncState.Text(field, wp, isSummary: false);

        /// <summary>Aims at the value OpenProject has already.</summary>
        private static void Keep(DesiredWorkPackage desired, PlanField field, RemoteWorkPackage wp, bool isOff)
        {
            switch (field)
            {
                case PlanField.Name:
                    desired.Subject = wp.Subject;
                    break;
                case PlanField.Type:
                    desired.TypeId = wp.TypeId;
                    if (!desired.IsSummary)
                    {
                        desired.IsMilestone = wp.IsMilestone;
                        desired.StartDate = wp.IsMilestone ? desired.DueDate : desired.StartDate;
                    }

                    break;
                case PlanField.Outline:
                    desired.ParentId = wp.ParentId;
                    desired.ParentTaskGuid = null;
                    break;
                case PlanField.Dates:
                    desired.StartDate = wp.StartDate;
                    desired.DueDate = wp.DueDate;
                    desired.ScheduleManually = wp.ScheduleManually;
                    desired.IgnoreNonWorkingDays = wp.IgnoreNonWorkingDays;

                    // Dates kept in a conflict are needed to put a successor back after a new relation.
                    desired.SendsSchedule = !isOff && wp.ScheduleManually;
                    break;
                case PlanField.Effort:
                    desired.EstimatedHours = null;
                    desired.InitialPercentageDone = null;
                    desired.ClearsEffort = false;
                    break;
                case PlanField.Assignee:
                    desired.Assignee = null;
                    desired.ClearsAssignee = false;
                    break;
            }
        }

        /// <summary>The setting a change belongs to, null if it has none.</summary>
        private static PlanField? GroupOf(SyncField field)
        {
            switch (field)
            {
                case SyncField.Subject: return PlanField.Name;
                case SyncField.Type: return PlanField.Type;
                case SyncField.Parent: return PlanField.Outline;
                case SyncField.StartDate:
                case SyncField.DueDate:
                case SyncField.ScheduleManually:
                case SyncField.IgnoreNonWorkingDays: return PlanField.Dates;
                case SyncField.EstimatedTime: return PlanField.Effort;
                case SyncField.Assignee: return PlanField.Assignee;
                default: return null;
            }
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
            if (!desired.IsSummary && desired.SendsSchedule)
            {
                Add(SyncField.StartDate, SyncState.FormatDate(wp?.StartDate), SyncState.FormatDate(desired.StartDate));
                Add(SyncField.DueDate, SyncState.FormatDate(wp?.DueDate), SyncState.FormatDate(desired.DueDate));
                Add(SyncField.ScheduleManually, Text(wp?.ScheduleManually), Text(desired.ScheduleManually));
                Add(SyncField.IgnoreNonWorkingDays, Text(wp?.IgnoreNonWorkingDays), Text(desired.IgnoreNonWorkingDays));
            }

            if (desired.EstimatedHours != null || desired.ClearsEffort)
            {
                Add(SyncField.EstimatedTime, SyncState.FormatHours(wp?.EstimatedHours), SyncState.FormatHours(desired.EstimatedHours));
            }

            if (desired.InitialPercentageDone != null)
            {
                Add(SyncField.PercentageDone, null, Text(desired.InitialPercentageDone));
            }

            if (desired.Assignee != null || desired.ClearsAssignee)
            {
                Add(SyncField.Assignee, Text(wp?.AssigneeId), Text(desired.Assignee?.Id));
            }

            return changes;
        }

        private static string? Text(int? value) => value?.ToString(CultureInfo.InvariantCulture);

        private static string? Text(bool? value) => value == null ? null : value.Value ? "true" : "false";
    }
}
