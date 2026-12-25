using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using MSOPx.Core;

namespace MSOPx.OpenProject
{
    /// <summary>Writes the link to a work package into the plan.</summary>
    public interface IPlanStore
    {
        void Store(Guid taskGuid, int workPackageId, string syncState);
    }

    public sealed class SendProgress
    {
        internal SendProgress(int done, int total)
        {
            Done = done;
            Total = total;
        }

        public int Done { get; }
        public int Total { get; }
    }

    public enum SendStatus
    {
        Sent,

        /// <summary>Sent, but OpenProject stored some fields differently.</summary>
        SentWithDeviations,

        /// <summary>Somebody created the work package in the meantime. It was linked, compare again.</summary>
        AlreadyExists,

        /// <summary>The new parent was deselected or failed.</summary>
        ParentMissing,

        /// <summary>One end of the relation has no work package.</summary>
        EndpointMissing,

        /// <summary>
        /// Creating the relation moves the successor, and its dates cannot be put back
        /// because its own change was not sent.
        /// </summary>
        SuccessorNotSent,

        Failed,

        /// <summary>The run ended before.</summary>
        NotReached,
    }

    public sealed class SendResult
    {
        internal SendResult(SyncItem? item, RelationItem? relation)
        {
            Item = item;
            Relation = relation;
        }

        public SyncItem? Item { get; }
        public RelationItem? Relation { get; }
        public SendStatus Status { get; internal set; } = SendStatus.NotReached;
        public OpenProjectException? Error { get; internal set; }
        public IReadOnlyList<string> Deviations { get; internal set; } = Array.Empty<string>();
    }

    public sealed class SendReport
    {
        internal readonly List<SendResult> ResultList = new List<SendResult>();
        internal readonly Dictionary<Guid, OpenProjectException> RestoreErrorMap = new Dictionary<Guid, OpenProjectException>();

        /// <summary>One entry per selected row, tasks first.</summary>
        public IReadOnlyList<SendResult> Results => ResultList;

        /// <summary>Successors moved by OpenProject whose dates could not be put back.</summary>
        public IReadOnlyDictionary<Guid, OpenProjectException> RestoreErrors => RestoreErrorMap;

        /// <summary>The failure that ended the run, for example a lost connection.</summary>
        public OpenProjectException? StoppedBy { get; internal set; }

        public bool WasCancelled { get; internal set; }

        public bool IsComplete => StoppedBy == null && !WasCancelled && RestoreErrorMap.Count == 0
            && ResultList.All(r => r.Status == SendStatus.Sent);
    }

    /// <summary>
    /// Executes the selected rows of a <see cref="SyncPlan"/>. Continues on the calling thread's context,
    /// so <see cref="IPlanStore"/> and progress are called on the UI thread when started there.
    /// </summary>
    public sealed class PlanSender
    {
        private readonly IOpenProjectClient _client;
        private readonly ProjectRef _project;
        private readonly IPlanStore _store;

        public PlanSender(IOpenProjectClient client, ProjectRef project, IPlanStore store)
        {
            _client = client;
            _project = project;
            _store = store;
        }

        /// <param name="items">Selected entries of <see cref="SyncPlan.Items"/>, in their order.</param>
        /// <param name="relations">Selected entries of <see cref="SyncPlan.Relations"/>.</param>
        /// <param name="cancellation">
        /// Takes effect between two requests, so that it is always known what has been written.
        /// </param>
        public async Task<SendReport> SendAsync(PlanSnapshot plan, RemoteSnapshot remote, SyncPlan syncPlan,
            IReadOnlyList<SyncItem> items, IReadOnlyList<RelationItem> relations, IProgress<SendProgress>? progress,
            CancellationToken cancellation)
        {
            var run = new Run(this, plan, remote, syncPlan);
            SendReport report = run.Report;
            report.ResultList.AddRange(items.Where(i => i.WritesToOpenProject).Select(i => new SendResult(i, null)));
            report.ResultList.AddRange(relations.Select(r => new SendResult(null, r)));

            foreach (Guid guid in syncPlan.StateUpdates)
            {
                run.StoreState(guid, run.Before[syncPlan.LinkedIds[guid]]);
            }

            int done = 0;
            progress?.Report(new SendProgress(done, report.ResultList.Count));
            foreach (SendResult result in report.ResultList)
            {
                if (cancellation.IsCancellationRequested)
                {
                    report.WasCancelled = true;
                    break;
                }

                try
                {
                    await (result.Item != null ? run.SendItemAsync(result, result.Item)
                        : run.SendRelationAsync(result, result.Relation!));
                }
                catch (OpenProjectException e)
                {
                    result.Status = SendStatus.Failed;
                    result.Error = e;
                    if (EndsRun(e.Kind))
                    {
                        report.StoppedBy = e;
                        break;
                    }
                }

                progress?.Report(new SendProgress(++done, report.ResultList.Count));
            }

            // Also after cancelling: OpenProject has already moved these work packages.
            OpenProjectException? lost = null;
            foreach (Guid guid in run.Moved)
            {
                try
                {
                    if (lost == null)
                    {
                        await run.RestoreAsync(guid);
                        continue;
                    }

                    report.RestoreErrorMap[guid] = lost;
                }
                catch (OpenProjectException e)
                {
                    report.RestoreErrorMap[guid] = e;
                    if (EndsRun(e.Kind))
                    {
                        lost = e;
                        report.StoppedBy = report.StoppedBy ?? e;
                    }
                }
            }

            return report;
        }

        /// <summary>
        /// Failures that would hit every following request too. After a timeout nobody knows whether the
        /// request was carried out, so nothing is repeated. The next comparison finds out.
        /// </summary>
        private static bool EndsRun(OpenProjectErrorKind kind) =>
            kind != OpenProjectErrorKind.Validation && kind != OpenProjectErrorKind.NotFound
            && kind != OpenProjectErrorKind.Conflict;

        private sealed class Run
        {
            private readonly PlanSender _owner;
            private readonly SyncPlan _syncPlan;
            private readonly Dictionary<Guid, PlanTask> _tasks;
            private readonly Dictionary<Guid, int> _ids;
            private readonly HashSet<int> _parents;
            private readonly HashSet<Guid> _pending;
            private readonly HashSet<Guid> _restorable;

            public Run(PlanSender owner, PlanSnapshot plan, RemoteSnapshot remote, SyncPlan syncPlan)
            {
                _owner = owner;
                _syncPlan = syncPlan;
                _tasks = plan.Tasks.ToDictionary(t => t.Guid);
                _ids = syncPlan.LinkedIds.ToDictionary(p => p.Key, p => p.Value);
                _parents = new HashSet<int>(remote.WorkPackages.Where(w => w.ParentId != null).Select(w => w.ParentId!.Value));
                _pending = new HashSet<Guid>(syncPlan.Items.Where(i => i.WritesToOpenProject).Select(i => i.TaskGuid!.Value));
                _restorable = new HashSet<Guid>(syncPlan.SuccessorsToRestore);
                Before = remote.WorkPackages.ToDictionary(w => w.Id);
            }

            public SendReport Report { get; } = new SendReport();

            /// <summary>The work packages the preview was based on.</summary>
            public Dictionary<int, RemoteWorkPackage> Before { get; }

            /// <summary>Successors that OpenProject may have moved.</summary>
            public List<Guid> Moved { get; } = new List<Guid>();

            public void StoreState(Guid guid, RemoteWorkPackage workPackage) =>
                _owner._store.Store(guid, workPackage.Id,
                    SyncState.For(_tasks[guid], workPackage, _syncPlan.Desired[guid]).ToString());

            public async Task SendItemAsync(SendResult result, SyncItem item)
            {
                Guid guid = item.TaskGuid!.Value;
                DesiredWorkPackage desired = _syncPlan.Desired[guid];
                if (!TryGetParent(desired, out int? parentId))
                {
                    result.Status = SendStatus.ParentMissing;
                    return;
                }

                WriteResult written;
                if (item.Action == SyncAction.Create)
                {
                    IReadOnlyList<RemoteWorkPackage> existing = await _owner._client.FindByTaskGuidAsync(_owner._project, guid);
                    if (existing.Count > 0)
                    {
                        _ids[guid] = existing[0].Id;
                        StoreState(guid, existing[0]);
                        result.Status = SendStatus.AlreadyExists;
                        return;
                    }

                    written = await _owner._client.CreateWorkPackageAsync(_owner._project, guid, desired, parentId);
                    _ids[guid] = written.WorkPackage.Id;
                }
                else
                {
                    written = await UpdateAsync(item, guid, desired, parentId);
                }

                // At once, so that an interruption leaves no work package without a link.
                StoreState(guid, written.WorkPackage);
                _pending.Remove(guid);
                Finish(result, written.Deviations);
            }

            public async Task SendRelationAsync(SendResult result, RelationItem item)
            {
                if (!_ids.TryGetValue(item.SuccessorGuid, out int successorId)
                    || !_ids.TryGetValue(item.PredecessorGuid, out int predecessorId))
                {
                    result.Status = SendStatus.EndpointMissing;
                    return;
                }

                bool moves = item.Type == RemoteRelation.Follows && _restorable.Contains(item.SuccessorGuid);
                if (moves && _pending.Contains(item.SuccessorGuid))
                {
                    result.Status = SendStatus.SuccessorNotSent;
                    return;
                }

                // Before the request: after a timeout the relation may exist nevertheless.
                if (moves && !Moved.Contains(item.SuccessorGuid))
                {
                    Moved.Add(item.SuccessorGuid);
                }

                if (item.Action == RelationAction.Create)
                {
                    await _owner._client.CreateRelationAsync(successorId, predecessorId, item.Type, item.Lag);
                }
                else
                {
                    await _owner._client.UpdateRelationAsync(item.RelationId!.Value, item.Type, item.Lag);
                }

                Finish(result, Array.Empty<string>());
            }

            public async Task RestoreAsync(Guid guid)
            {
                DesiredWorkPackage desired = _syncPlan.Desired[guid];
                RemoteWorkPackage current = await _owner._client.GetWorkPackageAsync(_owner._project, _ids[guid]);
                if (current.StartDate != desired.StartDate || current.DueDate != desired.DueDate
                    || current.ScheduleManually != desired.ScheduleManually
                    || current.IgnoreNonWorkingDays != desired.IgnoreNonWorkingDays)
                {
                    TryGetParent(desired, out int? parentId);
                    WriteResult written = await _owner._client.UpdateWorkPackageAsync(_owner._project, current.Id,
                        current.LockVersion, guid, desired, parentId);
                    StoreState(guid, written.WorkPackage);
                }
            }

            private static void Finish(SendResult result, IReadOnlyList<string> deviations)
            {
                result.Deviations = deviations;
                result.Status = deviations.Count == 0 ? SendStatus.Sent : SendStatus.SentWithDeviations;
            }

            private bool TryGetParent(DesiredWorkPackage desired, out int? parentId)
            {
                parentId = desired.ParentId;
                if (!(desired.ParentTaskGuid is Guid guid))
                {
                    return true;
                }

                bool found = _ids.TryGetValue(guid, out int id);
                parentId = id;
                return found;
            }

            private async Task<WriteResult> UpdateAsync(SyncItem item, Guid guid, DesiredWorkPackage desired, int? parentId)
            {
                int id = item.WorkPackageId!.Value;
                try
                {
                    return await _owner._client.UpdateWorkPackageAsync(_owner._project, id, item.LockVersion!.Value, guid,
                        desired, parentId);
                }
                catch (OpenProjectException e) when (e.Kind == OpenProjectErrorKind.Conflict)
                {
                    // Writing children raises the version of their parent. That is fine as long as nobody
                    // changed the fields the preview was based on.
                    RemoteWorkPackage current = await _owner._client.GetWorkPackageAsync(_owner._project, id);
                    if (!SameLeadingFields(Before[id], current))
                    {
                        throw;
                    }

                    return await _owner._client.UpdateWorkPackageAsync(_owner._project, id, current.LockVersion, guid,
                        desired, parentId);
                }
            }

            private bool SameLeadingFields(RemoteWorkPackage before, RemoteWorkPackage now) =>
                before.Subject == now.Subject && before.TypeId == now.TypeId && before.ParentId == now.ParentId
                && before.EstimatedHours == now.EstimatedHours && before.AssigneeId == now.AssigneeId
                && (_parents.Contains(now.Id) || (before.StartDate == now.StartDate && before.DueDate == now.DueDate));
        }
    }
}
