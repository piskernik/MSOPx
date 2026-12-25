using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 7: the resource with the most work becomes the assignee.</summary>
public class AssigneeTests
{
    private const int UserA = 20, UserB = 21;
    private static readonly Guid A = Guid.NewGuid(), B = Guid.NewGuid(), Unmapped = Guid.NewGuid();

    private readonly World _w = new();
    private readonly PlanTask _task;

    public AssigneeTests()
    {
        _w.Remote.Assignees = [new RemotePrincipal(UserA, "User A", "users"), new RemotePrincipal(UserB, "Team B", "groups")];
        _w.Options.Assignees[A] = UserA;
        _w.Options.Assignees[B] = UserB;
        _task = _w.Task("Task", 4, 5);
    }

    private static void Assign(PlanTask task, params (Guid Resource, double Work)[] resources)
    {
        task.Assignments.Clear();
        task.Assignments.AddRange(resources.Select(r => new PlanAssignment(r.Resource, r.Work)));
    }

    private bool Warns(WarningCode code) => _w.Diff().Warnings.Any(x => x.Code == code && x.TaskGuid == _task.Guid);

    [Fact]
    public void Mapped_resource_becomes_the_assignee()
    {
        Assign(_task, (A, 480));
        Assert.Contains(Assert.Single(_w.Diff().Items).Changes, c => c.Field == SyncField.Assignee && c.NewValue == "20");
        _w.Send();

        Assert.Equal(UserA, _w.Wp(_task).AssigneeId);
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(_w.Diff().StateUpdates);
        Assert.Empty(_w.Diff().Warnings);
    }

    [Fact]
    public void Groups_keep_their_kind()
    {
        Assign(_task, (B, 480));
        Assert.Equal("groups", _w.Diff().Desired[_task.Guid].Assignee!.Kind);
    }

    [Theory]
    [InlineData(100, 200, UserB)]
    [InlineData(200, 100, UserA)]
    [InlineData(100, 100, UserA)]
    [InlineData(0, 0, UserA)]
    public void Most_work_wins_and_the_order_in_the_plan_decides_a_tie(double a, double b, int expected)
    {
        Assign(_task, (A, a), (B, b));
        Assert.Equal(expected, _w.Diff().Desired[_task.Guid].Assignee!.Id);
        Assert.True(Warns(WarningCode.SeveralResources));
    }

    [Fact]
    public void Unmapped_resource_warns_and_changes_nothing()
    {
        _w.Send();
        _w.Wp(_task).AssigneeId = UserB;
        Assign(_task, (Unmapped, 480), (A, 100));

        Assert.False(_w.Diff().HasChanges);
        Assert.True(Warns(WarningCode.ResourceNotMapped));
    }

    [Fact]
    public void Without_any_mapping_there_are_no_warnings()
    {
        _w.Options.Assignees.Clear();
        Assign(_task, (A, 480), (B, 480));
        Assert.Empty(_w.Diff().Warnings);
        _w.Send();
        Assert.Null(_w.Wp(_task).AssigneeId);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void User_who_cannot_be_assigned_warns_and_changes_nothing(bool listKnown)
    {
        // OpenProject would refuse the whole work package.
        _w.Remote.Assignees = listKnown ? [] : null;
        Assign(_task, (A, 480));
        _w.Send();

        Assert.Null(_w.Wp(_task).AssigneeId);
        Assert.False(_w.Diff().HasChanges);
        Assert.True(Warns(WarningCode.AssigneeNotAvailable));
    }

    [Fact]
    public void Assignee_changed_in_openproject_is_a_conflict()
    {
        Assign(_task, (A, 480));
        _w.Send();
        _w.Wp(_task).AssigneeId = UserB;
        SyncItem item = Assert.Single(_w.Diff().Items);

        Assert.Equal(SyncAction.Conflict, item.Action);
        FieldChange change = Assert.Single(item.Changes);
        Assert.Equal((SyncField.Assignee, "21", "20"), (change.Field, change.OldValue, change.NewValue));
    }

    [Fact]
    public void Assignee_set_in_openproject_before_the_first_mapping_is_a_conflict()
    {
        _w.Send();
        _w.Wp(_task).AssigneeId = UserB;
        Assign(_task, (A, 480));
        Assert.Equal(SyncAction.Conflict, Assert.Single(_w.Diff().Items).Action);
    }

    [Fact]
    public void Removed_resource_clears_only_the_assignee_sent_before()
    {
        Assign(_task, (A, 480));
        _w.Send();
        Assign(_task);
        FieldChange change = Assert.Single(Assert.Single(_w.Diff().Items).Changes);
        Assert.Equal((SyncField.Assignee, "20", null), (change.Field, change.OldValue, change.NewValue));

        _w.Wp(_task).AssigneeId = UserB;
        Assert.False(_w.Diff().HasChanges);
        _w.Wp(_task).AssigneeId = UserA;
        _w.Send();
        Assert.Null(_w.Wp(_task).AssigneeId);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Removed_mapping_does_not_clear_the_assignee()
    {
        Assign(_task, (A, 480));
        _w.Send();
        _w.Options.Assignees.Remove(A);
        Assert.False(_w.Diff().HasChanges);
        _w.Options.Assignees.Clear();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Resources_of_summaries_are_ignored()
    {
        PlanTask summary = _w.Summary("Summary");
        _w.Task("Child", 4, 5, summary);
        Assign(summary, (A, 480));
        _w.Send();
        Assert.Null(_w.Wp(summary).AssigneeId);
    }

    [Fact]
    public void Warnings_do_not_name_the_resource() =>
        // The log and the preview get a code, names stay in the plan.
        Assert.DoesNotContain(typeof(SyncWarning).GetProperties(), p => p.PropertyType == typeof(string));
}
