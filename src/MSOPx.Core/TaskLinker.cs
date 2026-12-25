using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>Finds the work package that belongs to each task.</summary>
    internal sealed class TaskLinker
    {
        private readonly Dictionary<int, RemoteWorkPackage> _byId;
        private readonly ILookup<Guid, RemoteWorkPackage> _byGuid;
        private readonly LinkLedger _ledger;
        private readonly HashSet<Guid> _tasks;
        private readonly HashSet<int> _linkedIds;

        public TaskLinker(PlanSnapshot plan, RemoteSnapshot remote)
        {
            _byId = remote.WorkPackages.ToDictionary(w => w.Id);
            _byGuid = remote.WorkPackages.Where(w => GuidOf(w) != null).OrderBy(w => w.Id).ToLookup(w => GuidOf(w)!.Value);
            foreach (PlanTask task in plan.Tasks)
            {
                Resolve(task);
            }

            _ledger = plan.Ledger;
            _tasks = new HashSet<Guid>(plan.Tasks.Select(t => t.Guid));
            _linkedIds = new HashSet<int>(Linked.Values.Select(w => w.Id));
        }

        public Dictionary<Guid, RemoteWorkPackage> Linked { get; } = new Dictionary<Guid, RemoteWorkPackage>();

        /// <summary>Tasks whose work package was deleted, with its former id.</summary>
        public Dictionary<Guid, int> Missing { get; } = new Dictionary<Guid, int>();

        public List<SyncWarning> Warnings { get; } = new List<SyncWarning>();

        public static Guid? GuidOf(RemoteWorkPackage workPackage) =>
            Guid.TryParse(workPackage.MspGuid, out Guid guid) ? guid : (Guid?)null;

        /// <summary>The stored state, unless it was copied from another task.</summary>
        public static SyncState? StateOf(PlanTask task) =>
            SyncState.TryParse(task.SyncStateText, out SyncState? state) && state!.TaskGuid == task.Guid ? state : null;

        /// <summary>Why no task belongs to the work package. Null if there is one, or if it is a copy of such a one.</summary>
        public SyncAction? WhyWithoutTask(RemoteWorkPackage workPackage)
        {
            Guid? guid = GuidOf(workPackage);
            if (_linkedIds.Contains(workPackage.Id) || (guid != null && _tasks.Contains(guid.Value)))
            {
                return null;
            }

            return _ledger.Contains(workPackage.Id) ? SyncAction.DeletedInPlan
                : guid != null ? SyncAction.Orphan : SyncAction.NewInOpenProject;
        }

        private void Resolve(PlanTask task)
        {
            int? id = int.TryParse(task.WorkPackageIdText, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed)
                ? parsed
                : (int?)null;
            bool hasOwnState = StateOf(task) != null;
            bool isCopy = !hasOwnState && SyncState.TryParse(task.SyncStateText, out _);
            List<RemoteWorkPackage> sameGuid = _byGuid[task.Guid].ToList();

            // Trust the id if the state belongs to this task, otherwise only if the GUID confirms it.
            RemoteWorkPackage? found = null;
            if (id != null && _byId.TryGetValue(id.Value, out RemoteWorkPackage? byId)
                && (hasOwnState || GuidOf(byId) == task.Guid))
            {
                found = byId;
            }

            // Covers an interrupted create, where the id never reached the plan.
            found = found ?? sameGuid.FirstOrDefault();

            foreach (RemoteWorkPackage duplicate in sameGuid.Where(w => w != found))
            {
                Warnings.Add(new SyncWarning(WarningCode.DuplicateMspGuid, task.Guid, duplicate.Id));
            }

            if (found != null)
            {
                Linked[task.Guid] = found;
            }
            else if (id != null && hasOwnState)
            {
                Missing[task.Guid] = id.Value;
            }
            else if (!isCopy && !string.IsNullOrWhiteSpace(task.WorkPackageIdText))
            {
                Warnings.Add(new SyncWarning(WarningCode.LinkNotTrusted, task.Guid, id));
            }
        }
    }
}
