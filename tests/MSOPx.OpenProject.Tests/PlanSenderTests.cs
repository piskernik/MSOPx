using MSOPx.Core;

namespace MSOPx.OpenProject.Tests;

public class PlanSenderTests
{
    private readonly MemoryClient _client = new();
    private readonly PlanSnapshot _plan = new();
    private readonly CancellationTokenSource _cancel = new();
    private Func<SyncItem, bool> _items = _ => true;
    private Func<RelationItem, bool> _relations = _ => true;

    private sealed class Store(PlanSnapshot plan) : IPlanStore
    {
        void IPlanStore.Store(Guid taskGuid, int workPackageId, string syncState)
        {
            PlanTask task = plan.Tasks.Single(t => t.Guid == taskGuid);
            task.WorkPackageIdText = workPackageId.ToString();
            task.SyncStateText = syncState;
        }
    }

    private sealed class Progress(Action<SendProgress> action) : IProgress<SendProgress>
    {
        public void Report(SendProgress value) => action(value);
    }

    private PlanTask Add(string name, PlanTask? parent = null, int day = 1)
    {
        var task = new PlanTask
        {
            Guid = Guid.NewGuid(), Name = name, ParentGuid = parent?.Guid,
            Start = new DateTime(2027, 3, day, 8, 0, 0), Finish = new DateTime(2027, 3, day + 1, 17, 0, 0),
        };
        if (parent != null)
        {
            parent.IsSummary = true;
        }

        _plan.Tasks.Add(task);
        return task;
    }

    private PlanLink Link(PlanTask from, PlanTask to)
    {
        var link = new PlanLink { PredecessorGuid = from.Guid, SuccessorGuid = to.Guid };
        _plan.Links.Add(link);
        return link;
    }

    private SyncPlan Diff() => SyncDiff.Compute(_plan, _client.Snapshot(), new TypeMapping(1, 2, 3));

    private Task<SendReport> Send(Action<SendProgress>? progress = null, Action? afterLoad = null)
    {
        RemoteSnapshot remote = _client.Snapshot();
        SyncPlan sync = SyncDiff.Compute(_plan, remote, new TypeMapping(1, 2, 3));
        _client.Log.Clear();
        afterLoad?.Invoke();
        return new PlanSender(_client, new ProjectRef(8, "customField4"), new Store(_plan)).SendAsync(_plan, remote, sync,
            sync.Items.Where(_items).ToList(), sync.Relations.Where(_relations).ToList(),
            new Progress(progress ?? (_ => { })), _cancel.Token);
    }

    private static SendStatus StatusOf(SendReport report, PlanTask task) =>
        report.Results.Single(r => r.Item?.TaskGuid == task.Guid).Status;

    [Fact]
    public async Task Second_send_has_nothing_to_do()
    {
        PlanTask phase = Add("P"), a = Add("A", phase), b = Add("B", phase, 8);
        Link(a, b);

        SendReport report = await Send();

        Assert.True(report.IsComplete);
        Assert.All(report.Results, r => Assert.Equal(SendStatus.Sent, r.Status));
        Assert.Equal(new DateTime(2027, 3, 8), _client.WorkPackages.Values.Single(w => w.Subject == "B").StartDate);
        SyncPlan second = Diff();
        Assert.False(second.HasChanges);
        Assert.Empty(second.StateUpdates);
    }

    [Fact]
    public async Task Children_of_a_deselected_new_parent_are_skipped_at_every_level()
    {
        PlanTask phase = Add("P"), sub = Add("S", phase), a = Add("A", sub), other = Add("O");
        _items = i => i.TaskGuid != phase.Guid;

        SendReport report = await Send();

        Assert.Equal(["create O"], _client.Log);
        Assert.Equal(SendStatus.ParentMissing, StatusOf(report, sub));
        Assert.Equal(SendStatus.ParentMissing, StatusOf(report, a));
        Assert.Equal(SendStatus.Sent, StatusOf(report, other));
        Assert.DoesNotContain(report.Results, r => r.Item?.TaskGuid == phase.Guid);
    }

    [Fact]
    public async Task Children_of_a_failed_parent_are_skipped_and_the_rest_continues()
    {
        PlanTask phase = Add("P"), a = Add("A", phase), other = Add("O");
        _client.Before = e => { if (e == "create P") throw new OpenProjectException(OpenProjectErrorKind.Validation, "no", 422); };

        SendReport report = await Send();

        Assert.Equal((SendStatus.Failed, SendStatus.ParentMissing, SendStatus.Sent),
            (StatusOf(report, phase), StatusOf(report, a), StatusOf(report, other)));
        Assert.Equal("no", report.Results[0].Error!.Message);
        Assert.Null(report.StoppedBy);
        Assert.False(report.IsComplete);
    }

    [Fact]
    public async Task Existing_work_package_is_linked_instead_of_created_twice()
    {
        PlanTask phase = Add("P"), a = Add("A", phase);
        SendReport report = await Send(afterLoad: () => _client.WorkPackages[7] = new RemoteWorkPackage
        {
            Id = 7, Subject = "Old", TypeId = 3, MspGuid = SyncState.FormatGuid(phase.Guid),
        });

        Assert.Equal(SendStatus.AlreadyExists, StatusOf(report, phase));
        Assert.Equal("7", phase.WorkPackageIdText);
        Assert.Equal(7, _client.WorkPackages.Values.Single(w => w.Subject == "A").ParentId);
        Assert.Equal(SyncAction.Update, Assert.Single(Diff().Items).Action);
    }

    [Theory]
    [InlineData(OpenProjectErrorKind.Timeout)]
    [InlineData(OpenProjectErrorKind.Network)]
    [InlineData(OpenProjectErrorKind.Authentication)]
    [InlineData(OpenProjectErrorKind.Permission)]
    [InlineData(OpenProjectErrorKind.Server)]
    [InlineData(OpenProjectErrorKind.UnexpectedResponse)]
    public async Task General_failures_stop_the_run_without_retry(OpenProjectErrorKind kind)
    {
        PlanTask a = Add("A"), b = Add("B"), c = Add("C");
        int attempts = 0;
        _client.Before = e => { if (e == "create B") { attempts++; throw new OpenProjectException(kind, "x"); } };

        SendReport report = await Send();

        Assert.Equal(1, attempts);
        Assert.Equal(kind, report.StoppedBy!.Kind);
        Assert.Equal((SendStatus.Sent, SendStatus.Failed, SendStatus.NotReached),
            (StatusOf(report, a), StatusOf(report, b), StatusOf(report, c)));
        Assert.NotNull(a.WorkPackageIdText);
    }

    [Fact]
    public async Task Cancelling_keeps_what_was_sent_and_restores_moved_successors()
    {
        PlanTask a = Add("A"), b = Add("B", day: 8), c = Add("C", day: 15);
        Link(a, b);
        Link(b, c);

        SendReport report = await Send(p => { if (p.Done == 4) _cancel.Cancel(); });

        Assert.True(report.WasCancelled);
        Assert.Equal([SendStatus.Sent, SendStatus.NotReached], report.Results.Where(r => r.Relation != null).Select(r => r.Status));
        Assert.Equal(new DateTime(2027, 3, 8), _client.WorkPackages.Values.Single(w => w.Subject == "B").StartDate);
        SyncPlan next = Diff();
        Assert.Empty(next.Items);
        Assert.Single(next.Relations);
    }

    [Fact]
    public async Task Restoring_gives_up_after_the_connection_is_lost()
    {
        PlanTask a = Add("A"), b = Add("B", day: 8), c = Add("C", day: 15);
        Link(a, b);
        Link(a, c);
        int updates = 0;
        _client.Before = e =>
        {
            if (e.StartsWith("update"))
            {
                updates++;
                throw new OpenProjectException(OpenProjectErrorKind.Timeout, "x");
            }
        };

        SendReport report = await Send();

        Assert.Equal(1, updates);
        Assert.Equal(OpenProjectErrorKind.Timeout, report.StoppedBy!.Kind);
        Assert.True(report.RestoreErrors.Keys.ToHashSet().SetEquals([b.Guid, c.Guid]));
    }

    [Fact]
    public async Task Lock_version_raised_by_this_run_is_no_conflict()
    {
        PlanTask p1 = Add("P1"), p2 = Add("P2"), moving = Add("M", p2), stays = Add("S", p2);
        PlanTask other = Add("X", p1);
        await Send();

        // The child leaves P2 before P2 itself is written.
        _plan.Tasks.Remove(p2);
        _plan.Tasks.Add(p2);
        _plan.Tasks.Remove(moving);
        _plan.Tasks.Insert(1, moving);
        moving.ParentGuid = p1.Guid;
        p2.Name = "P2 new";

        SendReport report = await Send();

        Assert.True(report.IsComplete, string.Join(", ", report.Results.Select(r => r.Status)));
        Assert.False(Diff().HasChanges);
        Assert.NotNull(stays.WorkPackageIdText);
        Assert.NotNull(other.WorkPackageIdText);
    }

    [Fact]
    public async Task Changes_made_in_OpenProject_after_the_preview_are_not_overwritten()
    {
        PlanTask a = Add("A");
        await Send();
        a.Name = "A new";
        RemoteWorkPackage wp = Assert.Single(_client.WorkPackages.Values);

        SendReport report = await Send(afterLoad: () => { wp.Subject = "Edited"; wp.LockVersion++; });

        Assert.Equal(SendStatus.Failed, StatusOf(report, a));
        Assert.Equal(OpenProjectErrorKind.Conflict, report.Results[0].Error!.Kind);
        Assert.Null(report.StoppedBy);
        Assert.Equal("Edited", wp.Subject);
        Assert.Equal(SyncAction.Conflict, Assert.Single(Diff().Items).Action);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Effort_or_assignee_edited_after_the_preview_is_not_overwritten(bool effort)
    {
        PlanTask a = Add("A");
        a.WorkMinutes = 480;
        await Send();
        Assert.False(Diff().HasChanges);
        Assert.Empty(Diff().StateUpdates);
        a.Name = "A2";
        RemoteWorkPackage wp = _client.WorkPackages.Values.Single();
        SendReport report = await Send(afterLoad: () =>
        {
            wp.EstimatedHours = effort ? 20 : wp.EstimatedHours;
            wp.AssigneeId = effort ? null : 21;
            wp.LockVersion++;
        });

        Assert.Equal(OpenProjectErrorKind.Conflict, report.Results[0].Error!.Kind);
        Assert.Equal("A", wp.Subject);
    }

    [Fact]
    public async Task Relations_need_both_ends()
    {
        PlanTask a = Add("A"), b = Add("B", day: 8);
        Link(a, b);
        _items = i => i.TaskGuid != a.Guid;

        SendReport report = await Send();

        Assert.Equal(["create B"], _client.Log);
        Assert.Equal(SendStatus.EndpointMissing, report.Results.Single(r => r.Relation != null).Status);
    }

    [Fact]
    public async Task Relation_waits_if_the_change_of_its_successor_was_deselected()
    {
        PlanTask a = Add("A"), b = Add("B", day: 8);
        await Send();
        Link(a, b);
        b.Finish = b.Finish!.Value.AddDays(1);
        _items = _ => false;

        // Creating it would move B, and putting B back would send the deselected dates.
        SendReport report = await Send();

        Assert.Empty(_client.Log);
        Assert.Equal(SendStatus.SuccessorNotSent, Assert.Single(report.Results).Status);
    }

    [Fact]
    public async Task Outdated_states_are_stored_without_writing_to_OpenProject()
    {
        PlanTask a = Add("A");
        await Send();
        string? state = a.SyncStateText;
        a.SyncStateText = null;

        await Send();

        Assert.Empty(_client.Log);
        Assert.Equal(state, a.SyncStateText);
    }

    [Fact]
    public async Task Progress_counts_every_selected_row()
    {
        PlanTask a = Add("A"), b = Add("B", day: 8);
        Link(a, b);
        var seen = new List<SendProgress>();
        await Send(seen.Add);
        Assert.Equal([0, 1, 2, 3], seen.Select(p => p.Done));
        Assert.All(seen, p => Assert.Equal(3, p.Total));
    }
}
