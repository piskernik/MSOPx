using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 7: planned effort, led by Project.</summary>
public class EffortTests
{
    private readonly World _w = new();

    private PlanTask Task(double workMinutes, string name = "Task")
    {
        PlanTask task = _w.Task(name, 4, 5);
        task.WorkMinutes = workMinutes;
        return task;
    }

    private SyncItem SingleItem() => Assert.Single(_w.Diff().Items);

    private FieldChange Change(SyncField field) => Assert.Single(SingleItem().Changes, c => c.Field == field);

    [Theory]
    [InlineData(960, "16")]
    [InlineData(630, "10.5")]
    [InlineData(620, "10.33")]
    [InlineData(37, "0.62")]
    [InlineData(0.3, "0.01")]
    public void Work_becomes_effort_in_hundredths_of_an_hour(double minutes, string hours)
    {
        Task(minutes);
        Assert.Equal(hours, Change(SyncField.EstimatedTime).NewValue);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(_w.Diff().StateUpdates);
    }

    [Fact]
    public void Task_without_work_leaves_the_effort_alone()
    {
        PlanTask task = Task(0);
        _w.Send();
        _w.Wp(task).EstimatedHours = 8;

        Assert.False(_w.Diff().HasChanges);
        task.Name = "Renamed";
        SyncItem item = SingleItem();
        Assert.Equal((SyncAction.Update, 1), (item.Action, item.Changes.Count));
        _w.Send();
        Assert.Equal(8, _w.Wp(task).EstimatedHours);
    }

    [Fact]
    public void Work_of_summaries_is_not_sent()
    {
        PlanTask summary = _w.Summary("Summary");
        summary.WorkMinutes = 960;
        PlanTask child = _w.Task("Child", 4, 5, summary);
        child.WorkMinutes = 960;
        _w.Send();

        Assert.Null(_w.Wp(summary).EstimatedHours);
        Assert.Equal(16, _w.Wp(child).EstimatedHours);
    }

    [Fact]
    public void Removed_work_clears_the_effort_sent_before()
    {
        PlanTask task = Task(960);
        _w.Send();
        task.WorkMinutes = 0;
        FieldChange change = Change(SyncField.EstimatedTime);

        Assert.Equal(("16", null), (change.OldValue, change.NewValue));
        _w.Send();
        Assert.Null(_w.Wp(task).EstimatedHours);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Removed_work_keeps_an_effort_changed_in_openproject()
    {
        PlanTask task = Task(960);
        _w.Send();
        task.WorkMinutes = 0;
        _w.Wp(task).EstimatedHours = 20;

        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Task_that_became_a_summary_clears_its_own_effort()
    {
        // OpenProject would add it to the sum of the children.
        PlanTask task = Task(960);
        _w.Send();
        task.IsSummary = true;
        _w.Task("Child", 4, 5, task).WorkMinutes = 960;
        _w.Send();

        Assert.Null(_w.Wp(task).EstimatedHours);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Effort_changed_in_openproject_is_a_conflict()
    {
        PlanTask task = Task(960);
        _w.Send();
        _w.Wp(task).EstimatedHours = 20;

        Assert.Equal(SyncAction.Conflict, SingleItem().Action);
        Assert.Equal("20", Change(SyncField.EstimatedTime).OldValue);
    }

    [Fact]
    public void Plan_from_an_older_version_gets_the_effort_as_a_normal_change()
    {
        PlanTask task = Task(0);
        _w.Send();
        task.SyncStateText = World.OldState(task);
        Assert.Empty(_w.Diff().StateUpdates);
        task.WorkMinutes = 960;

        Assert.Equal(SyncAction.Update, SingleItem().Action);
        Assert.Equal(SyncField.EstimatedTime, Assert.Single(SingleItem().Changes).Field);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Older_state_still_detects_conflicts()
    {
        PlanTask task = Task(0);
        _w.Send();
        task.SyncStateText = World.OldState(task);
        _w.Wp(task).Subject = "Changed in OpenProject";

        Assert.Equal(SyncAction.Conflict, SingleItem().Action);
    }

    [Fact]
    public void Different_effort_entered_in_openproject_before_the_first_send_is_a_conflict()
    {
        PlanTask task = Task(0);
        _w.Send();
        _w.Wp(task).EstimatedHours = 8;
        task.WorkMinutes = 960;

        Assert.Equal(SyncAction.Conflict, SingleItem().Action);
    }

    [Fact]
    public void Same_effort_entered_on_both_sides_only_updates_the_state()
    {
        PlanTask task = Task(0);
        _w.Send();
        _w.Wp(task).EstimatedHours = 16;
        task.WorkMinutes = 960;
        SyncPlan plan = _w.Diff();

        Assert.False(plan.HasChanges);
        Assert.Equal(task.Guid, Assert.Single(plan.StateUpdates));
        _w.Send();
        Assert.Empty(_w.Diff().StateUpdates);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void First_effort_carries_the_progress_openproject_does_not_have_yet(bool exists)
    {
        // With an effort OpenProject insists on a progress and would set 0 %, which "Get" would then bring back.
        PlanTask task = Task(0);
        if (exists)
        {
            _w.Send();
        }

        task.WorkMinutes = 960;
        task.PercentComplete = 30;
        Assert.Equal("30", Change(SyncField.PercentageDone).NewValue);
        _w.Send();

        Assert.Equal(30, _w.Wp(task).PercentageDone);
        Assert.Empty(PullDiff.Compute(_w.Plan, _w.Remote));
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Progress_known_to_openproject_is_never_overwritten()
    {
        PlanTask task = Task(0);
        _w.Send();
        _w.Wp(task).PercentageDone = 0;
        task.WorkMinutes = 960;
        task.PercentComplete = 30;

        Assert.DoesNotContain(SingleItem().Changes, c => c.Field == SyncField.PercentageDone);
        Assert.Null(_w.Diff().Desired[task.Guid].InitialPercentageDone);
    }

    [Fact]
    public void Progress_is_left_out_where_openproject_derives_it_from_the_status()
    {
        _w.Options.CanWriteProgress = false;
        Task(960).PercentComplete = 30;
        Assert.DoesNotContain(SingleItem().Changes, c => c.Field == SyncField.PercentageDone);
    }

    [Fact]
    public void Effort_is_left_out_if_the_field_cannot_be_written()
    {
        _w.Options.SendEffort = false;
        PlanTask task = Task(960);
        Assert.DoesNotContain(SingleItem().Changes, c => c.Field == SyncField.EstimatedTime);
        _w.Send();
        Assert.Null(_w.Wp(task).EstimatedHours);
        Assert.False(_w.Diff().HasChanges);
    }
}
