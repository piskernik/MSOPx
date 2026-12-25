using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan section 5: link state and special cases.</summary>
public class LinkingTests
{
    private readonly World _w = new();

    [Fact]
    public void Second_diff_after_sending_a_full_plan_is_empty()
    {
        PlanTask root = _w.Summary("Root");
        PlanTask phase = _w.Summary("Phase", root);
        PlanTask a = _w.Task("A", 4, 8, phase);
        PlanTask b = _w.Task("B", 11, 12, phase);
        PlanTask weekend = _w.Task("Weekend", 16, 17, phase);
        PlanTask done = _w.Milestone("Done", 17, root);
        _w.Link(a, b, 480);
        _w.Link(b, weekend, -480);
        _w.Link(weekend, done, type: LinkType.FinishToFinish);
        _w.Link(phase, done);

        Assert.Equal(6, _w.Send().Items.Count);
        SyncPlan second = _w.Diff();

        Assert.False(second.HasChanges);
        Assert.Empty(second.Items);
        Assert.Empty(second.Relations);
        Assert.Empty(second.StateUpdates);
    }

    [Fact]
    public void Sync_state_round_trips()
    {
        var guid = Guid.NewGuid();
        var state = new SyncState(guid, 7, "abc");

        Assert.Equal($"v1|{guid.ToString("D").ToUpperInvariant()}|7|abc", state.ToString());
        Assert.True(SyncState.TryParse(state.ToString(), out SyncState? parsed));
        Assert.Equal((guid, 7, "abc"), (parsed!.TaskGuid, parsed.LockVersion, parsed.Hash));
    }

    [Theory]
    [InlineData(10.33, 20, "10.33|20")]
    [InlineData(16.0, null, "16|")]
    [InlineData(null, 20, "|20")]
    public void Sync_state_with_effort_or_assignee_round_trips(double? hours, int? assignee, string expected)
    {
        var state = new SyncState(Guid.NewGuid(), 7, "abc", (decimal?)hours, assignee);

        Assert.StartsWith("v2|", state.ToString());
        Assert.EndsWith("|abc|" + expected, state.ToString());
        Assert.True(SyncState.TryParse(state.ToString(), out SyncState? parsed));
        Assert.Equal(((decimal?)hours, assignee), (parsed!.EstimatedHours, parsed.AssigneeId));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("my own text")]
    [InlineData("v2|x|1|abc")]
    [InlineData("v1|not-a-guid|1|abc")]
    public void Foreign_text_is_not_a_sync_state(string? text)
    {
        Assert.False(SyncState.TryParse(text, out _));
    }

    [Fact]
    public void Sync_state_fits_into_a_project_text_field()
    {
        PlanTask task = _w.Task(new string('x', 255), 4, 5);
        _w.Send();

        Assert.True(task.SyncStateText!.Length <= 255);
    }

    [Fact]
    public void Copied_task_is_new_and_leaves_the_original_alone()
    {
        PlanTask original = _w.Task("Original", 4, 5);
        _w.Send();
        PlanTask copy = _w.Task("Copy", 4, 5);
        copy.WorkPackageIdText = original.WorkPackageIdText;
        copy.SyncStateText = original.SyncStateText;

        SyncItem item = Assert.Single(_w.Diff().Items);
        Assert.Equal((SyncAction.Create, (Guid?)copy.Guid), (item.Action, item.TaskGuid));
        _w.Send();
        Assert.NotEqual(original.WorkPackageIdText, copy.WorkPackageIdText);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Interrupted_create_is_found_again_by_guid()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        string id = task.WorkPackageIdText!;
        task.WorkPackageIdText = task.SyncStateText = null;
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Items);
        Assert.Equal(task.Guid, Assert.Single(plan.StateUpdates));
        _w.Send();
        Assert.Equal(id, task.WorkPackageIdText);
        Assert.Single(_w.Remote.WorkPackages);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Interrupted_create_with_id_but_without_state_is_completed()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.SyncStateText = null;
        task.Name = "Renamed";

        Assert.Equal(SyncAction.Update, Assert.Single(_w.Diff().Items).Action);
    }

    [Theory]
    [InlineData("{0:B}")]
    [InlineData("{0:D}")]
    public void Remote_guid_is_read_in_any_notation(string format)
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).MspGuid = string.Format(format, task.Guid);
        task.WorkPackageIdText = task.SyncStateText = null;

        Assert.Empty(_w.Diff().Items);
    }

    [Fact]
    public void Unverifiable_id_is_not_trusted()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Remote.WorkPackages.Add(new RemoteWorkPackage { Id = 42, Subject = "Somebody else's", TypeId = 1 });
        task.WorkPackageIdText = "42";
        SyncPlan plan = _w.Diff();

        Assert.Equal(SyncAction.Create, Assert.Single(plan.Items).Action);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.LinkNotTrusted);
    }

    [Fact]
    public void Task_deleted_in_project_is_an_orphan_and_nothing_else()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        int id = _w.Wp(task).Id;
        _w.Plan.Tasks.Clear();
        SyncPlan plan = _w.Diff();

        SyncItem item = Assert.Single(plan.Items);
        Assert.Equal((SyncAction.Orphan, (int?)id), (item.Action, item.WorkPackageId));
        Assert.False(plan.HasChanges);
    }

    [Fact]
    public void Only_a_linked_task_has_a_work_package_to_open()
    {
        PlanTask task = _w.Task("Task", 4, 5), copy = _w.Task("Copy", 4, 5);
        Assert.Null(WorkPackageLink.IdOf(task));
        _w.Send();
        copy.WorkPackageIdText = task.WorkPackageIdText;
        copy.SyncStateText = task.SyncStateText;

        Assert.Equal(_w.Wp(task).Id, WorkPackageLink.IdOf(task));
        Assert.Null(WorkPackageLink.IdOf(copy));
    }

    [Fact]
    public void Manually_created_work_package_is_no_orphan()
    {
        _w.Remote.WorkPackages.Add(new RemoteWorkPackage { Id = 42, Subject = "By hand", TypeId = 1 });

        Assert.Empty(_w.Diff().Items);
    }

    [Fact]
    public void Work_package_deleted_in_openproject_is_reported_not_recreated()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        int id = _w.Wp(task).Id;
        _w.Remote.WorkPackages.Clear();
        SyncPlan plan = _w.Diff();

        SyncItem item = Assert.Single(plan.Items);
        Assert.Equal((SyncAction.RemoteMissing, (int?)id), (item.Action, item.WorkPackageId));
        Assert.False(plan.HasChanges);
    }

    [Fact]
    public void Missing_parent_does_not_change_an_existing_child()
    {
        PlanTask summary = _w.Summary("Summary");
        PlanTask child = _w.Task("Child", 4, 5, summary);
        _w.Send();
        _w.Remote.WorkPackages.Remove(_w.Wp(summary));
        _w.Wp(child).ParentId = null;

        Assert.Equal(SyncAction.RemoteMissing, Assert.Single(_w.Diff().Items).Action);
    }

    [Fact]
    public void Copy_made_in_openproject_warns_and_keeps_the_linked_one()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        RemoteWorkPackage original = _w.Wp(task);
        _w.Remote.WorkPackages.Insert(0, new RemoteWorkPackage
        {
            Id = 7, Subject = "Task", TypeId = 1, MspGuid = original.MspGuid,
        });
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Items);
        Assert.Equal(original.Id, plan.LinkedIds[task.Guid]);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.DuplicateMspGuid && x.WorkPackageId == 7);
    }

    [Fact]
    public void Change_in_project_only_is_an_update()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.Name = "Renamed";
        SyncItem item = Assert.Single(_w.Diff().Items);
        FieldChange change = Assert.Single(item.Changes);

        Assert.Equal(SyncAction.Update, item.Action);
        Assert.Equal((SyncField.Subject, "Task", "Renamed"), (change.Field, change.OldValue, change.NewValue));
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Leading_field_changed_in_openproject_is_a_conflict_and_project_wins()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).DueDate = World.Day(8);
        _w.Wp(task).LockVersion++;
        SyncPlan plan = _w.Diff();
        SyncItem item = Assert.Single(plan.Items);

        Assert.Equal(SyncAction.Conflict, item.Action);
        Assert.Equal(SyncField.DueDate, Assert.Single(item.Changes).Field);
        Assert.True(plan.HasChanges);
        _w.Send();
        Assert.Equal(World.Day(5), _w.Wp(task).DueDate);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Other_changes_in_openproject_are_no_conflict()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).PercentageDone = 50;
        _w.Wp(task).StatusName = "In progress";
        _w.Wp(task).LockVersion++;

        Assert.False(_w.Diff().HasChanges);
        task.Name = "Renamed";
        Assert.Equal(SyncAction.Update, Assert.Single(_w.Diff().Items).Action);
    }

    [Fact]
    public void Same_change_on_both_sides_only_refreshes_the_state()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.Name = _w.Wp(task).Subject = "Renamed";
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Items);
        Assert.Equal(task.Guid, Assert.Single(plan.StateUpdates));
        _w.Send();
        task.Name = "Renamed again";
        Assert.Equal(SyncAction.Update, Assert.Single(_w.Diff().Items).Action);
    }

    [Fact]
    public void Task_turning_into_a_summary_is_an_update_not_a_conflict()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.IsSummary = true;
        _w.Task("Child", 4, 5, task);

        Assert.Equal(new[] { SyncAction.Update, SyncAction.Create }, _w.Diff().Items.Select(i => i.Action));
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Automatic_scheduling_switched_on_in_openproject_is_reset()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).ScheduleManually = false;

        Assert.Equal(SyncField.ScheduleManually, Assert.Single(Assert.Single(_w.Diff().Items).Changes).Field);
    }
}
