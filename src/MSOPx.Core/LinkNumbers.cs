using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>
    /// The unique id of the task for every linked work package, stored in the plan as <c>12=3,15=7</c>. When a plan is
    /// saved under another name, Project gives all tasks new GUIDs and only the unique ids stay. Without them every task
    /// would look like a copy and be created again.
    /// </summary>
    public sealed class LinkNumbers
    {
        private readonly SortedDictionary<int, int> _byWorkPackage = new SortedDictionary<int, int>();

        /// <summary>Leaves out what it does not understand.</summary>
        public static LinkNumbers Parse(string? text)
        {
            var numbers = new LinkNumbers();
            foreach (string part in (text ?? "").Split(','))
            {
                string[] pair = part.Split('=');
                if (pair.Length == 2 && TryNumber(pair[0], out int id) && TryNumber(pair[1], out int uniqueId))
                {
                    numbers._byWorkPackage[id] = uniqueId;
                }
            }

            return numbers;
        }

        /// <summary>
        /// For a plan without stored numbers, from before version 0.14: true if it holds links, but none that belongs to
        /// its task. Either it was saved under another name, or the tasks were pasted from another plan.
        /// </summary>
        public static bool LooksLikeSavedCopy(PlanSnapshot plan) =>
            plan.Tasks.Any(t => LinkOf(t) != null) && !plan.Tasks.Any(IsOwn);

        /// <summary>The numbers of such a plan, if it was saved under another name. A copy has a higher number than its original.</summary>
        public static LinkNumbers Assume(PlanSnapshot plan)
        {
            var numbers = new LinkNumbers();
            foreach (PlanTask task in plan.Tasks.Where(t => LinkOf(t) != null).OrderByDescending(t => t.UniqueId))
            {
                numbers.Set(LinkOf(task)!.Value, task.UniqueId);
            }

            return numbers;
        }

        public int? UniqueIdOf(int workPackageId) =>
            _byWorkPackage.TryGetValue(workPackageId, out int uniqueId) ? uniqueId : (int?)null;

        public void Set(int workPackageId, int uniqueId) => _byWorkPackage[workPackageId] = uniqueId;

        /// <summary>
        /// Gives the links back to tasks whose GUID has changed, in the snapshot only, and notes the current numbers.
        /// Returns true if there were any.
        /// </summary>
        public bool Restore(PlanSnapshot plan)
        {
            var owned = new HashSet<int>(plan.Tasks.Where(IsOwn).Select(t => LinkOf(t)!.Value));
            var present = new HashSet<int>(plan.Tasks.Select(t => t.UniqueId));
            var claims = plan.Tasks.Where(t => LinkOf(t) is int id && !owned.Contains(id)).GroupBy(t => LinkOf(t)!.Value).ToList();
            List<PlanTask> restored = claims.Select(c => c.FirstOrDefault(t => t.UniqueId == UniqueIdOf(c.Key)))
                .Where(t => t != null).Select(t => t!).ToList();
            if (restored.Count > 0)
            {
                // The plan was saved under another name for sure. A task with a new number was cut and pasted before.
                restored.AddRange(claims.Where(c => UniqueIdOf(c.Key) is int uniqueId && !present.Contains(uniqueId) && c.Count() == 1)
                    .Select(c => c.Single()));
            }

            foreach (PlanTask task in restored)
            {
                SyncState.TryParse(task.SyncStateText, out SyncState? state);
                task.FormerGuid = state!.TaskGuid;
                task.SyncStateText = SyncState.Rename(task.SyncStateText!, task.Guid);
                plan.Ledger.AddFormer(LinkOf(task)!.Value, state.TaskGuid);
            }

            _byWorkPackage.Clear();
            foreach (PlanTask task in plan.Tasks.Where(IsOwn))
            {
                Set(LinkOf(task)!.Value, task.UniqueId);
            }

            return restored.Count > 0;
        }

        public override string ToString() => string.Join(",", _byWorkPackage.Select(p =>
            p.Key.ToString(CultureInfo.InvariantCulture) + "=" + p.Value.ToString(CultureInfo.InvariantCulture)));

        /// <summary>The work package the task names, even if the link was copied from another task.</summary>
        private static int? LinkOf(PlanTask task) =>
            SyncState.TryParse(task.SyncStateText, out _) && TryNumber(task.WorkPackageIdText, out int id) ? id : (int?)null;

        private static bool IsOwn(PlanTask task) => WorkPackageLink.IdOf(task) != null;

        private static bool TryNumber(string? text, out int number) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out number) && number > 0;
    }
}
