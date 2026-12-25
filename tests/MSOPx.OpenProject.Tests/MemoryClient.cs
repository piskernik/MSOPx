using MSOPx.Core;

namespace MSOPx.OpenProject.Tests;

/// <summary>OpenProject in memory, with the behaviour of 17.1.0 that matters for sending.</summary>
internal sealed class MemoryClient : IOpenProjectClient
{
    private int _nextId = 100;

    public Dictionary<int, RemoteWorkPackage> WorkPackages { get; } = new();
    public List<RemoteRelation> Relations { get; } = new();
    public List<string> Log { get; } = new();

    /// <summary>Called before each write. Throw to simulate a failure.</summary>
    public Action<string> Before { get; set; } = _ => { };

    private void Write(string entry)
    {
        Before(entry);
        Log.Add(entry);
    }

    public RemoteSnapshot Snapshot()
    {
        var snapshot = new RemoteSnapshot();
        snapshot.WorkPackages.AddRange(WorkPackages.Values.Select(Copy));
        snapshot.Relations.AddRange(Relations);
        return snapshot;
    }

    public Task<IReadOnlyList<TimeEntry>> GetTimeEntriesAsync(ProjectRef project, CancellationToken cancellation = default,
        IProgress<LoadProgress>? progress = null) => throw new NotSupportedException();

    public Task<RemoteWorkPackage> GetWorkPackageAsync(ProjectRef project, int id, CancellationToken cancellation = default) =>
        Task.FromResult(Copy(WorkPackages[id]));

    public Task<IReadOnlyList<RemoteWorkPackage>> FindByTaskGuidAsync(ProjectRef project, Guid taskGuid, CancellationToken cancellation = default) =>
        Task.FromResult<IReadOnlyList<RemoteWorkPackage>>(
            WorkPackages.Values.Where(w => w.MspGuid == SyncState.FormatGuid(taskGuid)).Select(Copy).ToList());

    public async Task<WriteResult> CreateWorkPackageAsync(ProjectRef project, Guid taskGuid, DesiredWorkPackage desired,
        int? parentId, CancellationToken cancellation = default)
    {
        await Task.Yield();
        Write("create " + desired.Subject);
        var wp = new RemoteWorkPackage { Id = _nextId++, MspGuid = SyncState.FormatGuid(taskGuid) };
        WorkPackages[wp.Id] = wp;
        return Apply(wp, desired, parentId);
    }

    public async Task<WriteResult> UpdateWorkPackageAsync(ProjectRef project, int id, int lockVersion, Guid taskGuid,
        DesiredWorkPackage desired, int? parentId, CancellationToken cancellation = default)
    {
        await Task.Yield();
        Write("update " + desired.Subject);
        RemoteWorkPackage wp = WorkPackages[id];
        if (wp.LockVersion != lockVersion)
        {
            throw new OpenProjectException(OpenProjectErrorKind.Conflict, "outdated", 409);
        }

        wp.LockVersion++;
        wp.MspGuid = SyncState.FormatGuid(taskGuid);
        return Apply(wp, desired, parentId);
    }

    public async Task<RemoteRelation> CreateRelationAsync(int fromId, int toId, string type, int lag, CancellationToken cancellation = default)
    {
        await Task.Yield();
        Write($"relate {WorkPackages[fromId].Subject}->{WorkPackages[toId].Subject}");
        var relation = new RemoteRelation { Id = _nextId++, FromId = fromId, ToId = toId, Type = type, Lag = lag, Description = RemoteRelation.OwnMarker };
        Relations.Add(relation);
        RemoteWorkPackage successor = WorkPackages[fromId];
        if (type == RemoteRelation.Follows && !WorkPackages.Values.Any(w => w.ParentId == fromId))
        {
            successor.ScheduleManually = false;
            successor.StartDate = successor.StartDate?.AddDays(14);
            successor.DueDate = successor.DueDate?.AddDays(14);
            successor.LockVersion++;
        }

        return relation;
    }

    public async Task<RemoteRelation> UpdateRelationAsync(int id, string type, int lag, CancellationToken cancellation = default)
    {
        await Task.Yield();
        Write("relation " + type);
        RemoteRelation relation = Relations.Single(r => r.Id == id);
        relation.Type = type;
        relation.Lag = lag;
        return relation;
    }

    private WriteResult Apply(RemoteWorkPackage wp, DesiredWorkPackage desired, int? parentId)
    {
        int? oldParent = wp.ParentId;
        wp.Subject = desired.Subject;
        wp.TypeId = desired.TypeId;
        wp.ParentId = parentId;
        if (!desired.IsSummary && desired.SendsSchedule)
        {
            wp.StartDate = desired.StartDate;
            wp.DueDate = desired.DueDate;
            wp.ScheduleManually = desired.ScheduleManually;
            wp.IgnoreNonWorkingDays = desired.IgnoreNonWorkingDays;
        }

        if (desired.EstimatedHours != null || desired.ClearsEffort)
        {
            wp.EstimatedHours = desired.EstimatedHours;
        }

        if (desired.Assignee != null || desired.ClearsAssignee)
        {
            wp.AssigneeId = desired.Assignee?.Id;
        }

        // Parents change with their children.
        foreach (int id in new[] { oldParent, parentId }.Where(p => p != null && oldParent != parentId).Select(p => p!.Value))
        {
            WorkPackages[id].ScheduleManually = false;
            WorkPackages[id].LockVersion++;
        }

        return new WriteResult(Copy(wp), Array.Empty<string>());
    }

    private static RemoteWorkPackage Copy(RemoteWorkPackage w) => new()
    {
        Id = w.Id, LockVersion = w.LockVersion, Subject = w.Subject, TypeId = w.TypeId, ParentId = w.ParentId,
        StartDate = w.StartDate, DueDate = w.DueDate, ScheduleManually = w.ScheduleManually,
        IgnoreNonWorkingDays = w.IgnoreNonWorkingDays, MspGuid = w.MspGuid,
        EstimatedHours = w.EstimatedHours, AssigneeId = w.AssigneeId,
    };

    public Task<ServerInfo> TestConnectionAsync(CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyList<ProjectInfo>> GetProjectsAsync(CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyList<TypeInfo>> GetTypesAsync(int projectId, CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyList<StatusInfo>> GetStatusesAsync(CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<TypeCheck> CheckTypeAsync(int projectId, int typeId, CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyList<RemotePrincipal>> GetAssigneesAsync(int projectId, CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyList<ViewInfo>> GetViewsAsync(int projectId, CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyList<int>> GetViewOrderAsync(int queryId, CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<IReadOnlyDictionary<int, int>> CountByAssigneeAsync(int projectId, CancellationToken cancellation = default) => throw new NotSupportedException();
    public Task<RemoteSnapshot> LoadAsync(ProjectRef project, DateTime from, DateTime to, CancellationToken cancellation = default, IProgress<LoadProgress>? progress = null) => throw new NotSupportedException();
}
