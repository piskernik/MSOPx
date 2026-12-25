using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 12: values led by Project that were changed in OpenProject.</summary>
public class PullChangeTests
{
    private const int UserA = 20, UserB = 21, Stranger = 22;
    private static readonly Guid A = Guid.NewGuid(), B = Guid.NewGuid(), Unmapped = Guid.NewGuid();

    private readonly World _w = new();
    private readonly PlanTask _task;

    public PullChangeTests()
    {
        _w.Remote.Assignees = [new(UserA, "User A", "users"), new(UserB, "Team B", "groups"), new(Stranger, "Stranger", "users")];
        (_w.Options.Assignees[A], _w.Options.Assignees[B]) = (UserA, UserB);
        foreach (Guid resource in new[] { A, B, Unmapped })
        {
            _w.Plan.Resources[resource] = "Resource";
        }

        _task = _w.Task("Task", 4, 5);
        _task.WorkMinutes = 480;
        Assign(A);
        _w.Send();
    }

    private RemoteWorkPackage Wp => _w.Wp(_task);

    private IReadOnlyList<PullChange> Pull() => PullDiff.ComputeChanges(_w.Plan, _w.Remote, _w.Options);

    private void Assign(params Guid[] resources)
    {
        _task.Assignments.Clear();
        _task.Assignments.AddRange(resources.Select(r => new PlanAssignment(r, 480)));
    }

    private void ChangeRemote(PlanField field)
    {
        Wp.LockVersion++;
        switch (field)
        {
            case PlanField.Name: Wp.Subject = "Renamed"; break;
            case PlanField.Dates: (Wp.StartDate, Wp.DueDate) = (World.Day(6), World.Day(8)); break;
            case PlanField.Effort: Wp.EstimatedHours = 12.5m; break;
            case PlanField.Assignee: Wp.AssigneeId = UserB; break;
        }
    }

    private void ChangePlan(PlanField field)
    {
        switch (field)
        {
            case PlanField.Name: _task.Name = "Other"; break;
            case PlanField.Dates: _task.Finish = World.Day(7).AddHours(17); break;
            case PlanField.Effort: _task.WorkMinutes = 60; break;
            case PlanField.Assignee: Assign(Unmapped); break;
        }
    }

    /// <summary>What the add-in does in Project.</summary>
    private void Take(PullChange change)
    {
        Assert.True(change.CanApply);
        switch (change.Field)
        {
            case PlanField.Name: _task.Name = change.NewName; break;
            case PlanField.Dates:
                (_task.Start, _task.Finish) = (change.NewStart!.Value.AddHours(8), change.NewFinish!.Value.AddHours(17));
                break;
            case PlanField.Effort: _task.WorkMinutes = (double)(change.NewHours ?? 0) * 60; break;
            case PlanField.Assignee: Assign(change.NewResource is Guid resource ? [resource] : []); break;
        }

        _task.SyncStateText = PullDiff.StateAfter(_task, [change]);
    }

    public static TheoryData<PlanField> Fields => [PlanField.Name, PlanField.Dates, PlanField.Effort, PlanField.Assignee];

    [Fact]
    public void Nothing_changed_means_nothing_to_take() => Assert.Empty(Pull());

    [Theory, MemberData(nameof(Fields))]
    public void Change_in_openproject_is_offered_and_leaves_nothing_behind(PlanField field)
    {
        ChangeRemote(field);
        PullChange change = Assert.Single(Pull());

        Assert.Equal((_task.Guid, field, false, true), (change.Task.Guid, change.Field, change.IsConflict, change.CanApply));
        Assert.Equal(field != PlanField.Dates, change.SelectedByDefault);
        Take(change);
        Assert.Empty(Pull());
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(_w.Diff().StateUpdates);
    }

    [Theory, MemberData(nameof(Fields))]
    public void Later_change_in_the_plan_is_no_conflict(PlanField field)
    {
        ChangeRemote(field);
        Take(Pull().Single());
        ChangePlan(field);

        Assert.Empty(Pull());
        Assert.DoesNotContain(_w.Diff().Items, i => i.Action == SyncAction.Conflict);
    }

    [Theory, MemberData(nameof(Fields))]
    public void Change_in_the_plan_alone_is_not_offered(PlanField field)
    {
        ChangePlan(field);
        Assert.Empty(Pull());
    }

    [Theory, MemberData(nameof(Fields))]
    public void Change_on_both_sides_is_a_conflict_and_not_selected(PlanField field)
    {
        ChangeRemote(field);
        ChangePlan(field);
        PullChange change = Assert.Single(Pull());

        Assert.Equal((true, true, false), (change.IsConflict, change.CanApply, change.SelectedByDefault));
        Take(change);
        Assert.False(_w.Diff().HasChanges);
    }

    [Theory, MemberData(nameof(Fields))]
    public void Same_change_on_both_sides_is_not_offered(PlanField field)
    {
        ChangeRemote(field);
        PullChange change = Pull().Single();
        string? state = _task.SyncStateText;
        Take(change);
        _task.SyncStateText = state;
        Assert.Empty(Pull());
    }

    [Theory, MemberData(nameof(Fields))]
    public void Field_switched_off_is_not_offered(PlanField field)
    {
        ChangeRemote(field);
        _w.Options.Settings.Off.Add(field);
        Assert.Empty(Pull());
    }

    [Theory, MemberData(nameof(Fields))]
    public void Value_kept_in_openproject_stays_on_offer(PlanField field)
    {
        _w.Options.Settings.OpenProjectWins.Add(field);
        ChangeRemote(field);
        _task.SpentHours = 1;
        _w.Send();
        Assert.Equal(field, Assert.Single(Pull()).Field);
    }

    [Theory, MemberData(nameof(Fields))]
    public void Taking_one_field_keeps_what_is_known_of_the_others(PlanField field)
    {
        foreach (PlanField f in new[] { PlanField.Name, PlanField.Dates, PlanField.Effort, PlanField.Assignee })
        {
            ChangeRemote(f);
        }

        Assert.Equal(4, Pull().Count);
        Take(Pull().Single(c => c.Field == field));
        Assert.Equal(3, Pull().Count(c => !c.IsConflict));
    }

    [Fact]
    public void All_changes_at_once_leave_nothing_to_send()
    {
        foreach (PlanField f in new[] { PlanField.Name, PlanField.Dates, PlanField.Effort, PlanField.Assignee })
        {
            ChangeRemote(f);
        }

        IReadOnlyList<PullChange> changes = Pull();
        string state = PullDiff.StateAfter(_task, changes);
        foreach (PullChange change in changes)
        {
            Take(change);
        }

        Assert.Equal(state, _task.SyncStateText);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Without_a_state_there_is_no_evidence()
    {
        ChangeRemote(PlanField.Name);
        _task.SyncStateText = null;
        Assert.Empty(Pull());
    }

    [Fact]
    public void State_of_an_old_version_cannot_tell_who_changed_it()
    {
        _task.SyncStateText = _w.OldState(_task);
        Assert.Empty(Pull());
        ChangeRemote(PlanField.Name);
        PullChange change = Assert.Single(Pull());

        Assert.True(change.IsConflict);
        Take(change);
        Assert.Empty(Pull());
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Control_characters_do_not_reach_the_plan()
    {
        Wp.Subject = " New\tname ";
        Assert.Equal("New name", Assert.Single(Pull()).NewName);
    }

    [Fact]
    public void Summary_gets_the_name_only()
    {
        PlanTask summary = _w.Summary("Summary");
        _task.ParentGuid = summary.Guid;
        _w.Send();
        RemoteWorkPackage wp = _w.Wp(summary);
        (wp.Subject, wp.StartDate, wp.EstimatedHours, wp.AssigneeId) = ("New", World.Day(11), 5, UserB);

        PullChange change = Assert.Single(Pull());
        Assert.Equal((summary.Guid, PlanField.Name), (change.Task.Guid, change.Field));
    }

    [Fact]
    public void Dates_of_started_tasks_are_only_reported()
    {
        ChangeRemote(PlanField.Dates);
        _task.HasStarted = true;
        PullChange change = Assert.Single(Pull());
        Assert.Equal((PullObstacle.HasStarted, false, false), (change.Obstacle, change.CanApply, change.SelectedByDefault));
    }

    [Fact]
    public void Missing_dates_are_only_reported()
    {
        Wp.StartDate = null;
        Assert.Equal(PullObstacle.DatesMissing, Assert.Single(Pull()).Obstacle);
    }

    [Fact]
    public void Milestone_needs_a_milestone()
    {
        ChangeRemote(PlanField.Dates);
        _task.IsMilestone = true;
        Assert.Equal(PullObstacle.MilestoneDiffers, Pull().Single(c => c.Field == PlanField.Dates).Obstacle);
    }

    [Fact]
    public void Switching_the_scheduling_mode_alone_is_no_new_date()
    {
        Wp.ScheduleManually = false;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Several_resources_are_only_reported()
    {
        Assign(A, B);
        Assert.Empty(Pull());
        Wp.AssigneeId = Stranger;
        PullChange change = Assert.Single(Pull());
        Assert.Equal(PullObstacle.SeveralResources, change.Obstacle);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Person_without_a_single_resource_is_only_reported(bool isAmbiguous)
    {
        Wp.AssigneeId = Stranger;
        if (isAmbiguous)
        {
            _w.Options.Assignees[B] = _w.Options.Assignees[Unmapped] = Stranger;
        }

        Assert.Equal(PullObstacle.PersonNotMapped, Assert.Single(Pull()).Obstacle);
    }

    [Fact]
    public void Resource_missing_in_the_plan_does_not_count()
    {
        ChangeRemote(PlanField.Assignee);
        _w.Plan.Resources.Remove(B);
        Assert.Equal(PullObstacle.PersonNotMapped, Assert.Single(Pull()).Obstacle);
    }

    [Fact]
    public void Without_any_mapping_people_are_not_compared()
    {
        ChangeRemote(PlanField.Assignee);
        _w.Options.Assignees.Clear();
        Assert.Empty(Pull());
    }

    [Fact]
    public void Person_and_effort_removed_in_openproject_can_be_removed_here()
    {
        (Wp.AssigneeId, Wp.EstimatedHours) = (null, null);
        IReadOnlyList<PullChange> changes = Pull();

        Assert.Equal([PlanField.Effort, PlanField.Assignee], changes.Select(c => c.Field));
        Assert.All(changes, c => Assert.True(c.SelectedByDefault));
        Assert.Null(changes[0].NewHours);
        Assert.Null(changes[1].NewResource);
        _task.SyncStateText = PullDiff.StateAfter(_task, changes);
        _task.WorkMinutes = 0;
        Assign();
        Assert.Empty(Pull());
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Values_never_exchanged_fill_an_empty_task()
    {
        // As imported by version 0.14: the plan knows neither effort nor person.
        PlanTask task = _w.Task("Imported", 4, 5);
        _w.Send();
        (_w.Wp(task).EstimatedHours, _w.Wp(task).AssigneeId) = (8, UserB);
        Assert.All(Pull(), c => Assert.True(c.SelectedByDefault));
        Assert.Equal(2, Pull().Count);
        task.WorkMinutes = 60;
        Assert.True(Pull().Single(c => c.Field == PlanField.Effort).IsConflict);
    }

    [Fact]
    public void Person_without_effort_lets_project_set_one()
    {
        PlanTask task = _w.Task("Imported", 4, 5);
        _w.Send();
        _w.Wp(task).AssigneeId = UserB;
        PullChange change = Assert.Single(Pull());
        Assert.Equal((true, true, false), (change.AddsEffort, change.CanApply, change.SelectedByDefault));

        _w.Wp(task).EstimatedHours = 4;
        Assert.All(Pull(), c => Assert.Equal((false, true), (c.AddsEffort, c.SelectedByDefault)));
    }

    [Fact]
    public void Effort_cannot_be_removed_while_a_resource_is_assigned()
    {
        // Project would turn the task into a milestone.
        Wp.EstimatedHours = null;
        Assert.Equal(PullObstacle.EffortNeeded, Assert.Single(Pull()).Obstacle);
        Assign();
        Assert.Null(Pull().Single(c => c.Field == PlanField.Effort).Obstacle);
    }

    [Fact]
    public void No_effort_and_zero_are_the_same()
    {
        _w.Task("Other", 4, 5);
        _w.Send();
        _w.Remote.WorkPackages.Last().EstimatedHours = 0;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Milestone_gets_the_person_but_no_effort()
    {
        // With an effort it would become a task.
        PlanTask milestone = _w.Milestone("Milestone", 5);
        _w.Send();
        (_w.Wp(milestone).EstimatedHours, _w.Wp(milestone).AssigneeId) = (8, UserB);
        PullChange change = Assert.Single(Pull());
        Assert.Equal((PlanField.Assignee, false, true), (change.Field, change.AddsEffort, change.SelectedByDefault));
    }

    [Fact]
    public void Other_parent_is_only_reported()
    {
        PlanTask summary = _w.Summary("Summary");
        _w.Task("Child", 4, 5, summary);
        _w.Send();
        Wp.ParentId = _w.Wp(summary).Id;
        PullChange change = Assert.Single(Pull());
        Assert.Equal((PlanField.Outline, PullObstacle.OutlineOfPlan), (change.Field, change.Obstacle));
    }

    [Fact]
    public void Task_moved_in_the_plan_is_not_reported()
    {
        PlanTask summary = _w.Summary("Summary");
        _w.Send();
        _task.ParentGuid = summary.Guid;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Dates_project_did_not_accept_are_found()
    {
        ChangeRemote(PlanField.Dates);
        PullChange change = Assert.Single(Pull());
        Assert.Equal([change], PullDiff.FindUnreachable([change], _w.Plan));
        (_task.Start, _task.Finish) = (World.Day(6).AddHours(8), World.Day(8).AddHours(17));
        Assert.Empty(PullDiff.FindUnreachable([change], _w.Plan));
    }

    [Fact]
    public void Tasks_moved_along_are_found()
    {
        PlanTask summary = _w.Summary("Summary");
        PlanTask pushed = _w.Task("Pushed", 6, 7, summary);
        _w.Task("Other", 6, 7, summary);
        _w.Send();
        ChangeRemote(PlanField.Dates);
        var after = new PlanSnapshot();
        after.Tasks.AddRange(_w.Plan.Tasks.Select(t => new PlanTask { Guid = t.Guid, IsSummary = t.IsSummary, Name = t.Name, Start = t.Start, Finish = t.Finish }));
        foreach (PlanTask task in after.Tasks.Where(t => t.Name != "Other"))
        {
            task.Finish = World.Day(12).AddHours(17);
        }

        // Neither the task the user has chosen nor the summary above.
        PlanMove move = Assert.Single(PullDiff.FindPushed(Pull(), _w.Plan, after));
        Assert.Equal(("Pushed", World.Day(7), World.Day(12)), (move.Name, move.OldFinish, move.NewFinish));
        Assert.Equal((pushed.Start!.Value.Date, World.Day(6)), (move.OldStart, move.NewStart));
    }

    [Fact]
    public void Successor_of_an_unreachable_date_is_not_to_blame()
    {
        PlanTask successor = _w.Task("Successor", 11, 12);
        _w.Link(_task, successor);
        _w.Send();
        ChangeRemote(PlanField.Dates);
        (_w.Wp(successor).StartDate, _w.Wp(successor).DueDate) = (World.Day(13), World.Day(14));
        IReadOnlyList<PullChange> changes = Pull();
        Assert.Equal(2, changes.Count);
        Assert.Equal(_task.Guid, Assert.Single(PullDiff.FindUnreachable(changes, _w.Plan)).Task.Guid);
    }

    [Fact]
    public void Effort_and_person_that_moved_dates_are_found()
    {
        ChangeRemote(PlanField.Name);
        ChangeRemote(PlanField.Effort);
        IReadOnlyList<PullChange> changes = Pull();
        Assert.Empty(PullDiff.FindCulprits(changes, new HashSet<Guid>()));
        Assert.Equal(PlanField.Effort, Assert.Single(PullDiff.FindCulprits(changes, new HashSet<Guid> { _task.Guid })).Field);
        Assert.Equal(PlanField.Effort, Assert.Single(PullDiff.FindCulprits(changes, new HashSet<Guid> { Guid.NewGuid() })).Field);
    }

    private int ToPullFirst() => PullDiff.CountToPullFirst(_w.Plan, _w.Remote, _w.Options);

    [Theory, MemberData(nameof(Fields))]
    public void Task_changed_in_openproject_counts_once_before_sending(PlanField field)
    {
        Assert.Equal(0, ToPullFirst());
        ChangePlan(field);
        Assert.Equal(0, ToPullFirst());
        ChangeRemote(field);
        Wp.Subject = "Renamed as well";
        Assert.Equal(1, ToPullFirst());
    }

    [Theory, MemberData(nameof(Fields))]
    public void Fields_that_sending_leaves_alone_do_not_count(PlanField field)
    {
        ChangeRemote(field);
        _w.Options.Settings.OpenProjectWins.Add(field);
        Assert.Equal(0, ToPullFirst());
        _w.Options.Settings.OpenProjectWins.Clear();
        _w.Options.Settings.Off.Add(field);
        Assert.Equal(0, ToPullFirst());
    }

    [Fact]
    public void Effort_that_cannot_be_sent_does_not_count()
    {
        ChangeRemote(PlanField.Effort);
        _w.Options.SendEffort = false;
        Assert.Equal(0, ToPullFirst());
    }

    [Fact]
    public void Changes_that_can_only_be_reported_do_not_count()
    {
        ChangeRemote(PlanField.Dates);
        _task.HasStarted = true;
        Assert.False(Assert.Single(Pull()).CanApply);
        Assert.Equal(0, ToPullFirst());
    }
}
