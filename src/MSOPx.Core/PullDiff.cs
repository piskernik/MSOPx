using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>Changes to take over from OpenProject into the plan.</summary>
    public sealed class PullItem
    {
        internal PullItem(PlanTask task, int newPercent, string? newStatus, double? newSpentHours)
        {
            TaskGuid = task.Guid;
            OldPercent = task.PercentComplete;
            NewPercent = newPercent;
            OldStatus = task.StatusText;
            NewStatus = newStatus;
            OldSpentHours = task.SpentHours;
            NewSpentHours = newSpentHours;
        }

        public Guid TaskGuid { get; }
        public int OldPercent { get; }
        public int NewPercent { get; }
        public string? OldStatus { get; }
        public string? NewStatus { get; }

        /// <summary>Null if the plan has no field for it.</summary>
        public double? OldSpentHours { get; }

        /// <summary>Equal to <see cref="OldSpentHours"/> if there is nothing to take over.</summary>
        public double? NewSpentHours { get; }

        public decimal OldCost { get; internal set; }

        /// <summary>The sum of <see cref="NewCosts"/>.</summary>
        public decimal? NewCost => NewCosts?.Sum(c => c.Cost);

        /// <summary>All actual costs of the task up to the status date. Null if they stay as they are.</summary>
        public IReadOnlyList<DayCost>? NewCosts { get; internal set; }

        /// <summary>Null if the earned value does not follow it yet.</summary>
        public int? OldPhysicalPercent { get; internal set; }

        /// <summary>
        /// To write even if it is equal to the old value: Project spreads it up to the status date at the time of writing.
        /// Null if it stays as it is.
        /// </summary>
        public int? NewPhysicalPercent { get; internal set; }

        /// <summary>Why booked time is missing in the actual costs.</summary>
        public CostObstacle? Obstacle { get; internal set; }

        public double ObstacleHours { get; internal set; }

        /// <summary>The same value is written once more, because it counts wrongly at the current status date.</summary>
        public bool RepeatsEarnedValue => (NewPhysicalPercent != null && NewPhysicalPercent == OldPhysicalPercent)
            || (NewCosts != null && NewCost == OldCost);

        /// <summary>False if the item only reports an obstacle.</summary>
        public bool HasChanges => NewPercent != OldPercent || (NewStatus ?? "") != (OldStatus ?? "") || NewSpentHours != OldSpentHours
            || NewCosts != null || NewPhysicalPercent != null;
    }

    /// <summary>
    /// Compares the fields led by OpenProject (progress, status and spent time) and finds what was changed there
    /// in the other fields.
    /// </summary>
    public static class PullDiff
    {
        /// <summary>False if there is nothing to compare, for example in a new plan.</summary>
        public static bool HasLinkedTasks(PlanSnapshot plan, RemoteSnapshot remote)
        {
            var linker = new TaskLinker(plan, remote);
            return plan.Tasks.Any(t => SyncDiff.IsSynced(t) && linker.Linked.ContainsKey(t.Guid));
        }

        /// <param name="options">Only needed for the earned value.</param>
        /// <param name="today">The day up to which time counts if the plan has no status date.</param>
        public static IReadOnlyList<PullItem> Compute(PlanSnapshot plan, RemoteSnapshot remote, SyncSettings? settings = null,
            SyncOptions? options = null, DateTime? today = null)
        {
            settings = settings ?? new SyncSettings();
            var linker = new TaskLinker(plan, remote);
            var items = new List<PullItem>();
            ActualCosts? costs = settings.EarnedValue && options != null && remote.TimeEntries != null
                ? new ActualCosts(plan, remote, options, today ?? DateTime.Today) : null;
            foreach (PlanTask task in plan.Tasks)
            {
                if (!SyncDiff.IsSynced(task) || !linker.Linked.TryGetValue(task.Guid, out RemoteWorkPackage? wp))
                {
                    continue;
                }

                // Setting the progress of a summary would change all of its children.
                bool keepsPercent = task.IsSummary || !settings.IsSynced(PlanField.Progress);
                int percent = keepsPercent ? task.PercentComplete : wp.PercentageDone ?? task.PercentComplete;

                // For summaries OpenProject includes the time of the children.
                double? spent = task.SpentHours is double old && wp.SpentHours is decimal booked
                    && RemoteWorkPackage.RoundHours(old) != booked ? (double)booked : task.SpentHours;
                string? status = settings.IsSynced(PlanField.Status) ? wp.StatusName : task.StatusText;
                var item = new PullItem(task, percent, status, spent);
                if (costs != null && task.Costs != null)
                {
                    AddEarnedValue(item, task, task.Costs, wp, costs);
                }

                if (item.HasChanges || item.Obstacle != null)
                {
                    items.Add(item);
                }
            }

            return items;
        }

        private static void AddEarnedValue(PullItem item, PlanTask task, PlanCosts now, RemoteWorkPackage wp, ActualCosts costs)
        {
            // Project rounds currency.
            const decimal Tolerance = 0.02m;
            item.OldCost = now.Actual;
            item.OldPhysicalPercent = now.UsesPhysicalPercent ? now.PhysicalPercent : (int?)null;
            IReadOnlyList<DayCost>? days = costs.For(task, wp, out CostObstacle? obstacle, out double hours);
            item.Obstacle = obstacle;
            item.ObstacleHours = obstacle == null ? 0 : hours;
            if (days != null)
            {
                // Without an assignment Project spreads the costs over the planned time, so only the sum can be compared.
                decimal sum = days.Sum(d => d.Cost);
                if (Math.Abs(now.Actual - sum) > Tolerance
                    || (task.Assignments.Count > 0 && Math.Abs(now.Performed - sum) > Tolerance))
                {
                    item.NewCosts = days;
                }
            }

            // Summaries add up their children.
            if (!task.IsSummary && wp.PercentageDone is int percent && (!now.UsesPhysicalPercent || now.PhysicalPercent != percent
                || Math.Abs(now.Earned - now.Baseline * percent / 100) > Tolerance))
            {
                item.NewPhysicalPercent = percent;
            }
        }

        /// <summary>
        /// Fields led by Project that hold another value in OpenProject than after the last sync and than the plan now.
        /// Tasks in the order of the plan, one entry per field.
        /// </summary>
        public static IReadOnlyList<PullChange> ComputeChanges(PlanSnapshot plan, RemoteSnapshot remote, SyncOptions options)
        {
            var linker = new TaskLinker(plan, remote);
            Dictionary<Guid, PlanTask> tasks = plan.Tasks.ToDictionary(t => t.Guid);
            var changes = new List<PullChange>();
            foreach (PlanTask task in plan.Tasks.Where(SyncDiff.IsSynced))
            {
                // Without a state there is no evidence of a change in OpenProject.
                if (!linker.Linked.TryGetValue(task.Guid, out RemoteWorkPackage? wp) || !(TaskLinker.StateOf(task) is SyncState state))
                {
                    continue;
                }

                RemoteWorkPackage own = ValuesOf(task, wp, tasks, linker, options);
                void Add(PlanField field, bool differs, PullObstacle? obstacle = null, Guid? resource = null, bool addsEffort = false)
                {
                    if (differs && options.Settings.IsSynced(field) && state.IsForeign(field, wp))
                    {
                        changes.Add(new PullChange(task, wp, field, !state.Knows(field, own), obstacle, resource, addsEffort));
                    }
                }

                Add(PlanField.Name, own.Subject != wp.Subject);
                Add(PlanField.Outline, own.ParentId != wp.ParentId, PullObstacle.OutlineOfPlan);
                if (task.IsSummary)
                {
                    // OpenProject derives the dates, and adds the effort to that of the children.
                    continue;
                }

                Add(PlanField.Dates, own.StartDate != wp.StartDate || own.DueDate != wp.DueDate,
                    task.HasStarted || task.PercentComplete > 0 ? PullObstacle.HasStarted
                    : wp.StartDate == null || wp.DueDate == null ? PullObstacle.DatesMissing
                    : task.IsMilestone != wp.IsMilestone ? PullObstacle.MilestoneDiffers : (PullObstacle?)null);

                bool comparesPeople = options.Assignees.Count > 0 && options.Settings.IsSynced(PlanField.Assignee);
                bool removesPerson = comparesPeople && task.Assignments.Count == 1 && wp.AssigneeId == null
                    && state.IsForeign(PlanField.Assignee, wp);
                bool hasNewEffort = wp.EstimatedHours > 0 && options.Settings.IsSynced(PlanField.Effort);

                // With an effort, a milestone would become a task.
                Add(PlanField.Effort, !task.IsMilestone && (own.EstimatedHours ?? 0) != (wp.EstimatedHours ?? 0),
                    task.Assignments.Count > 0 && !(wp.EstimatedHours > 0) && !removesPerson ? PullObstacle.EffortNeeded : (PullObstacle?)null);
                if (comparesPeople)
                {
                    Guid? resource = wp.AssigneeId is int person ? options.ResourceFor(person, plan) : null;
                    Add(PlanField.Assignee, own.AssigneeId != wp.AssigneeId,
                        task.Assignments.Count > 1 ? PullObstacle.SeveralResources
                        : wp.AssigneeId != null && resource == null ? PullObstacle.PersonNotMapped : (PullObstacle?)null, resource,
                        task.Assignments.Count == 0 && task.WorkMinutes <= 0 && !task.IsMilestone && !hasNewEffort);
                }
            }

            return changes;
        }

        /// <summary>
        /// How many tasks have values from OpenProject that can be taken over, and that sending may overwrite.
        /// </summary>
        public static int CountToPullFirst(PlanSnapshot plan, RemoteSnapshot remote, SyncOptions options) =>
            ComputeChanges(plan, remote, options).Where(c => c.CanApply && !options.Settings.OpenProjectWins.Contains(c.Field)
                && (c.Field != PlanField.Effort || options.SendEffort)).Select(c => c.Task.Guid).Distinct().Count();

        /// <summary>What to store in the task once the changes, all of this task, are part of the plan.</summary>
        public static string StateAfter(PlanTask task, IEnumerable<PullChange> taken)
        {
            List<PullChange> changes = taken.ToList();
            return TaskLinker.StateOf(task)!
                .With(new HashSet<PlanField>(changes.Select(c => c.Field)), changes[0].WorkPackage).ToString();
        }

        /// <summary>
        /// The changed dates Project did not accept, for example because of a predecessor or a day off. Tasks that may
        /// only have been pushed by another one of them are left out.
        /// </summary>
        /// <param name="plan">The plan after applying the changes.</param>
        public static IReadOnlyList<PullChange> FindUnreachable(IEnumerable<PullChange> changes, PlanSnapshot plan)
        {
            Dictionary<Guid, PlanTask> tasks = plan.Tasks.ToDictionary(t => t.Guid);
            List<PullChange> missed = changes.Where(c => c.Field == PlanField.Dates
                && SyncDiff.DaysOf(tasks[c.Task.Guid]) != (c.NewStart, c.NewFinish)).ToList();
            var causes = new HashSet<Guid>(ImportPlan.WithoutPushed(new HashSet<Guid>(missed.Select(c => c.Task.Guid)), plan));
            return missed.Where(c => causes.Contains(c.Task.Guid)).ToList();
        }

        /// <summary>The tasks that get other dates although the user has not chosen them. Without summaries.</summary>
        public static IReadOnlyList<PlanMove> FindPushed(IEnumerable<PullChange> changes, PlanSnapshot before, PlanSnapshot after)
        {
            var chosen = new HashSet<Guid>(changes.Where(c => c.Field == PlanField.Dates).Select(c => c.Task.Guid));
            Dictionary<Guid, PlanTask> old = before.Tasks.ToDictionary(t => t.Guid);
            return after.Tasks.Where(t => !t.IsSummary && !chosen.Contains(t.Guid) && old.TryGetValue(t.Guid, out PlanTask? was)
                && (was.Start != t.Start || was.Finish != t.Finish)).Select(t => new PlanMove(old[t.Guid], t)).ToList();
        }

        /// <summary>Changes of effort and person to leave out because applying them moved dates.</summary>
        /// <param name="moved">All tasks whose dates changed while applying <paramref name="changes"/>.</param>
        public static IReadOnlyList<PullChange> FindCulprits(IEnumerable<PullChange> changes, ISet<Guid> moved)
        {
            if (moved.Count == 0)
            {
                return Array.Empty<PullChange>();
            }

            List<PullChange> suspects = changes.Where(c => c.Field == PlanField.Effort || c.Field == PlanField.Assignee).ToList();
            List<PullChange> direct = suspects.Where(c => moved.Contains(c.Task.Guid)).ToList();
            return direct.Count > 0 ? direct : suspects;
        }

        /// <summary>The values of the plan in the form of OpenProject, for the fields that can be compared.</summary>
        private static RemoteWorkPackage ValuesOf(PlanTask task, RemoteWorkPackage wp, IReadOnlyDictionary<Guid, PlanTask> tasks,
            TaskLinker linker, SyncOptions options)
        {
            string name = task.Name.Trim();
            (DateTime? start, DateTime? due) = SyncDiff.DaysOf(task);
            var values = new RemoteWorkPackage
            {
                Subject = name.Length > SyncDiff.MaxSubjectLength && name.StartsWith(wp.Subject, StringComparison.Ordinal)
                    ? wp.Subject : name,
                StartDate = start,
                DueDate = due,
                EstimatedHours = SyncDiff.HoursOf(task),
            };

            // A parent without a work package says nothing about where the task belongs in OpenProject.
            PlanTask? parent = SyncDiff.SyncedParentOf(task, tasks);
            values.ParentId = parent == null ? null
                : linker.Linked.TryGetValue(parent.Guid, out RemoteWorkPackage? parentWp) ? parentWp.Id : wp.ParentId;
            if (task.Assignments.Count > 0)
            {
                // The one that is sent. Not mapped: different from everybody.
                Guid resource = task.Assignments.OrderByDescending(a => a.WorkMinutes).First().ResourceGuid;
                values.AssigneeId = options.Assignees.TryGetValue(resource, out int person) ? person : 0;
            }

            return values;
        }

        /// <summary>
        /// Items to leave out because applying them moved dates. Project does that when a task that has
        /// started goes back to 0 %: it loses its actual start and is scheduled again.
        /// </summary>
        /// <param name="moved">All tasks whose dates changed while applying <paramref name="items"/>.</param>
        public static IReadOnlyList<Guid> FindCulprits(IReadOnlyList<PullItem> items, ISet<Guid> moved)
        {
            if (moved.Count == 0)
            {
                return Array.Empty<Guid>();
            }

            PullItem[] progress = items.Where(i => i.OldPercent != i.NewPercent).ToArray();
            Guid[] direct = progress.Where(i => moved.Contains(i.TaskGuid)).Select(i => i.TaskGuid).ToArray();
            return direct.Length > 0 ? direct : progress.Select(i => i.TaskGuid).ToArray();
        }
    }
}
