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
    }

    /// <summary>Compares the fields led by OpenProject: progress, status and spent time.</summary>
    public static class PullDiff
    {
        /// <summary>False if there is nothing to compare, for example in a new plan.</summary>
        public static bool HasLinkedTasks(PlanSnapshot plan, RemoteSnapshot remote)
        {
            var linker = new TaskLinker(plan, remote);
            return plan.Tasks.Any(t => SyncDiff.IsSynced(t) && linker.Linked.ContainsKey(t.Guid));
        }

        public static IReadOnlyList<PullItem> Compute(PlanSnapshot plan, RemoteSnapshot remote, SyncSettings? settings = null)
        {
            settings = settings ?? new SyncSettings();
            var linker = new TaskLinker(plan, remote);
            var items = new List<PullItem>();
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
                if (percent != task.PercentComplete || spent != task.SpentHours || (status ?? "") != (task.StatusText ?? ""))
                {
                    items.Add(new PullItem(task, percent, status, spent));
                }
            }

            return items;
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
