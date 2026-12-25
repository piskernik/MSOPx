using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 12: new tasks get effort and person from OpenProject.</summary>
public class ImportEffortTests
{
    private const int User = 20;
    private static readonly Guid Resource = Guid.NewGuid();

    private readonly PlanSnapshot _plan = new();
    private readonly RemoteSnapshot _remote = new();
    private readonly SyncOptions _options = new();
    private readonly RemoteWorkPackage _wp = new()
    {
        Id = 5, Subject = "New", TypeId = World.TaskType, StartDate = World.Day(4), DueDate = World.Day(5),
        EstimatedHours = 8, AssigneeId = User,
    };

    public ImportEffortTests()
    {
        _remote.WorkPackages.Add(_wp);
        _options.Assignees[Resource] = User;
        _plan.Resources[Resource] = "Resource";
    }

    private ImportRow Row() => ImportPlan.ComputeMissing(_plan, _remote, new TypeMapping(1, 2, 3), new HashSet<int> { 2 }, _options)
        .Rows.Single(r => r.WorkPackage == _wp);

    private ImportRow First() => ImportPlan.Compute(_remote, new TypeMapping(1, 2, 3), new HashSet<int> { 2 }, _plan, _options)
        .Rows.Single(r => r.WorkPackage == _wp);

    [Fact]
    public void Effort_and_person_are_taken_over()
    {
        foreach (ImportRow row in new[] { Row(), First() })
        {
            Assert.Equal((8m, (Guid?)Resource), (row.EstimatedHours, row.ResourceGuid));
            Assert.Empty(row.Notices);
        }
    }

    [Fact]
    public void Person_without_resource_gets_a_notice_but_stays_selected()
    {
        _options.Assignees.Clear();
        ImportRow row = Row();
        Assert.Null(row.ResourceGuid);
        Assert.Equal([ImportNotice.PersonNotMapped], row.Notices);
        Assert.True(row.SelectedByDefault);
    }

    [Fact]
    public void Switched_off_fields_are_left_out()
    {
        _options.Settings.Off.UnionWith([PlanField.Effort, PlanField.Assignee]);
        ImportRow row = Row();
        Assert.Null(row.EstimatedHours);
        Assert.Null(row.ResourceGuid);
        Assert.Empty(row.Notices);
    }

    [Fact]
    public void Summary_gets_neither()
    {
        _remote.WorkPackages.Add(new RemoteWorkPackage { Id = 6, Subject = "Child", TypeId = 1, ParentId = 5 });
        ImportRow row = Row();
        Assert.Null(row.EstimatedHours);
        Assert.Null(row.ResourceGuid);
        Assert.DoesNotContain(ImportNotice.PersonNotMapped, row.Notices);
    }

    [Fact]
    public void Person_without_effort_is_left_to_the_user()
    {
        // Project would set an effort of its own, and the next send would offer it.
        _wp.EstimatedHours = null;
        ImportRow row = Row();
        Assert.Null(row.ResourceGuid);
        Assert.Equal([ImportNotice.PersonNeedsEffort], row.Notices);
        Assert.True(row.SelectedByDefault);
    }

    [Fact]
    public void Milestone_gets_the_person_but_no_effort()
    {
        _wp.TypeId = World.MilestoneType;
        ImportRow row = Row();
        Assert.Null(row.EstimatedHours);
        Assert.Equal(Resource, row.ResourceGuid);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void State_tells_what_was_taken_over(bool mapped)
    {
        if (!mapped)
        {
            _options.Assignees.Clear();
        }

        ImportRow row = First();
        var task = new PlanTask
        {
            Guid = Guid.NewGuid(), Name = "New", Start = World.Day(4).AddHours(8), Finish = World.Day(5).AddHours(17),
            WorkMinutes = 480, WorkPackageIdText = "5",
        };
        task.SyncStateText = row.StateFor(task).ToString();
        if (mapped)
        {
            task.Assignments.Add(new PlanAssignment(Resource, 480));
        }

        _plan.Tasks.Add(task);
        _options.Assignees[Resource] = User;
        _remote.Assignees = [new RemotePrincipal(User, "User", "users")];
        SyncPlan diff = SyncDiff.Compute(_plan, _remote, new TypeMapping(1, 2, 3), _options);
        Assert.False(diff.HasChanges);
        Assert.Empty(diff.StateUpdates);

        // Once the person is mapped, it can still be taken over.
        IReadOnlyList<PullChange> changes = PullDiff.ComputeChanges(_plan, _remote, _options);
        if (mapped)
        {
            Assert.Empty(changes);
        }
        else
        {
            Assert.Equal((PlanField.Assignee, true), (Assert.Single(changes).Field, changes[0].SelectedByDefault));
        }
    }
}
