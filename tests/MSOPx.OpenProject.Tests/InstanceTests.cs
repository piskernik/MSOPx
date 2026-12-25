using System.Globalization;
using MSOPx.Core;
using Xunit.Abstractions;

namespace MSOPx.OpenProject.Tests;

/// <summary>
/// Runs only if the test instance is configured. The project must be named explicitly, because this test
/// creates work packages on every run and never deletes them.
/// </summary>
public sealed class InstanceFactAttribute : FactAttribute
{
    public static readonly string[] Variables = ["MSOPX_TEST_URL", "MSOPX_TEST_TOKEN", "MSOPX_TEST_PROJECT"];

    public InstanceFactAttribute()
    {
        if (Variables.Any(v => string.IsNullOrEmpty(Environment.GetEnvironmentVariable(v))))
        {
            Skip = "Needs " + string.Join(", ", Variables);
        }
    }
}

public class InstanceTests(ITestOutputHelper output) : IPlanStore
{
    private readonly PlanSnapshot _plan = new();
    private readonly string _run = "Client " + DateTime.Now.ToString("HHmmss", CultureInfo.InvariantCulture);

    /// <summary>March 2027: the 1st is a Monday.</summary>
    private static DateTime Day(int day) => new(2027, 3, day);

    [InstanceFact]
    public async Task Plan_with_three_levels_milestone_and_relations_arrives()
    {
        string[] settings = InstanceFactAttribute.Variables.Select(v => Environment.GetEnvironmentVariable(v)!).ToArray();
        using var client = new OpenProjectClient(settings[0], settings[1]);

        ServerInfo server = await client.TestConnectionAsync();
        output.WriteLine($"Version: {server.Version ?? "not disclosed"}");
        int projectId = (await client.GetProjectsAsync()).Single(p => p.Identifier == settings[2]).Id;
        Assert.Contains(await client.GetStatusesAsync(), s => s.IsClosed);

        IReadOnlyList<TypeInfo> all = await client.GetTypesAsync(projectId);
        TypeInfo[] normal = all.Where(t => !t.IsMilestone).ToArray();
        var types = new TypeMapping(normal[0].Id, all.First(t => t.IsMilestone).Id, normal[1].Id);
        string? guidField = null;
        foreach (int type in new[] { types.TaskTypeId, types.MilestoneTypeId, types.SummaryTypeId })
        {
            TypeCheck check = await client.CheckTypeAsync(projectId, type);
            Assert.True(check.IsUsable, $"Type {type}: {check.GuidFieldState}, {check.Blockers.Count} blockers");
            guidField = check.GuidField;
        }

        await Assert.ThrowsAsync<OpenProjectException>(() => client.CheckTypeAsync(projectId, 999999));
        var project = new ProjectRef(projectId, guidField!);

        PlanTask level1 = Add("Phase", null, 1, 26, summary: true);
        PlanTask level2 = Add("Teilphase", level1, 1, 12, summary: true);
        PlanTask a = Add("A", level2, 1, 3);
        PlanTask b = Add("B", level2, 4, 9);
        PlanTask weekend = Add("Wochenende", level2, 6, 7);
        PlanTask milestone = Add("Meilenstein", level1, 12, 12, milestone: true);
        PlanTask c = Add("C", level1, 15, 26);
        Link(a, b, 480);
        PlanLink changing = Link(b, weekend, -960);
        Link(b, milestone, 0);
        Link(milestone, c, 0);
        PlanLink parallel = Link(a, c, 0);
        parallel.Type = LinkType.StartToStart;

        SyncPlan first = await SendAsync(client, project, types);
        Assert.Equal((7, 5), (first.Items.Count(i => i.WritesToOpenProject), first.Relations.Count));
        RemoteSnapshot remote = await AssertInSyncAsync(client, project, types);

        RemoteWorkPackage Wp(PlanTask task) => remote.WorkPackages.Single(w => w.MspGuid == SyncState.FormatGuid(task.Guid));
        Assert.Equal(Wp(level1).Id, Wp(level2).ParentId);
        Assert.Equal(Wp(level2).Id, Wp(a).ParentId);
        Assert.Equal((Day(12), Day(12)), (Wp(milestone).StartDate, Wp(milestone).DueDate));
        Assert.Equal((Day(6), Day(7)), (Wp(weekend).StartDate, Wp(weekend).DueDate));
        Assert.Equal((Day(1), Day(26)), (Wp(level1).StartDate, Wp(level1).DueDate));
        Assert.Equal(Wp(a).Id, Assert.Single(await client.FindByTaskGuidAsync(project, a.Guid)).Id);

        // Change something of every kind and send again.
        a.Name += " neu";
        c.Finish = Day(24);
        weekend.ParentGuid = level1.Guid;
        changing.Lag = 0;
        parallel.Type = LinkType.FinishToStart;
        SyncPlan second = await SendAsync(client, project, types);
        Assert.Equal((3, 2), (second.Items.Count(i => i.WritesToOpenProject), second.Relations.Count));
        Assert.DoesNotContain(second.Items, i => i.Action == SyncAction.Conflict);
        await AssertInSyncAsync(client, project, types);

        // An outdated lock version must not overwrite anything.
        DesiredWorkPackage desired = second.Desired[a.Guid];
        var conflict = await Assert.ThrowsAsync<OpenProjectException>(() =>
            client.UpdateWorkPackageAsync(project, Wp(a).Id, 0, a.Guid, desired, Wp(a).ParentId));
        Assert.Equal(OpenProjectErrorKind.Conflict, conflict.Kind);

        var duplicate = await Assert.ThrowsAsync<OpenProjectException>(() =>
            client.CreateRelationAsync(Wp(b).Id, Wp(a).Id, RemoteRelation.Follows, 0));
        Assert.Equal(OpenProjectErrorKind.Validation, duplicate.Kind);

        using var stranger = new OpenProjectClient(settings[0], "wrong");
        var rejected = await Assert.ThrowsAsync<OpenProjectException>(() => stranger.TestConnectionAsync());
        Assert.Equal(OpenProjectErrorKind.Authentication, rejected.Kind);
    }

    private static async Task<RemoteSnapshot> LoadAsync(OpenProjectClient client, ProjectRef project) =>
        await client.LoadAsync(project, Day(1).AddYears(-1), Day(1).AddYears(1));

    private async Task<RemoteSnapshot> AssertInSyncAsync(OpenProjectClient client, ProjectRef project, TypeMapping types)
    {
        RemoteSnapshot remote = await LoadAsync(client, project);
        SyncPlan plan = SyncDiff.Compute(_plan, remote, types);
        Assert.False(plan.HasChanges, string.Join("; ", plan.Items.Where(i => i.WritesToOpenProject)
            .Select(i => i.Subject + ": " + string.Join(", ", i.Changes.Select(c => $"{c.Field} {c.OldValue}->{c.NewValue}")))));
        Assert.Empty(plan.StateUpdates);
        return remote;
    }

    private async Task<SyncPlan> SendAsync(OpenProjectClient client, ProjectRef project, TypeMapping types)
    {
        RemoteSnapshot remote = await LoadAsync(client, project);
        SyncPlan plan = SyncDiff.Compute(_plan, remote, types);
        SendReport report = await new PlanSender(client, project, this)
            .SendAsync(_plan, remote, plan, plan.Items, plan.Relations, null, CancellationToken.None);
        Assert.True(report.IsComplete, string.Join("; ", report.Results.Select(r => $"{r.Status} {r.Error?.Message}")));
        return plan;
    }

    void IPlanStore.Store(Guid taskGuid, int workPackageId, string syncState)
    {
        PlanTask task = _plan.Tasks.Single(t => t.Guid == taskGuid);
        task.WorkPackageIdText = workPackageId.ToString(CultureInfo.InvariantCulture);
        task.SyncStateText = syncState;
    }

    private PlanTask Add(string name, PlanTask? parent, int start, int finish, bool summary = false, bool milestone = false)
    {
        var task = new PlanTask
        {
            Guid = Guid.NewGuid(), ParentGuid = parent?.Guid, Name = $"{_run} {name}", IsSummary = summary,
            IsMilestone = milestone, Start = Day(start).AddHours(8), Finish = Day(finish).AddHours(17),
        };
        _plan.Tasks.Add(task);
        return task;
    }

    private PlanLink Link(PlanTask predecessor, PlanTask successor, double lagMinutes)
    {
        var link = new PlanLink { PredecessorGuid = predecessor.Guid, SuccessorGuid = successor.Guid, Lag = lagMinutes };
        _plan.Links.Add(link);
        return link;
    }
}
