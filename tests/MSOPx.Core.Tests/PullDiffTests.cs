using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan section 4: fields led by OpenProject.</summary>
public class PullDiffTests
{
    private readonly World _w = new();

    private IReadOnlyList<PullItem> Pull() => PullDiff.Compute(_w.Plan, _w.Remote);

    [Fact]
    public void Progress_and_status_come_from_openproject()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        task.PercentComplete = 10;
        _w.Send();
        _w.Wp(task).PercentageDone = 40;
        _w.Wp(task).StatusName = "In progress";
        PullItem item = Assert.Single(Pull());

        Assert.Equal((task.Guid, 10, 40), (item.TaskGuid, item.OldPercent, item.NewPercent));
        Assert.Equal("In progress", item.NewStatus);
        task.PercentComplete = item.NewPercent;
        task.StatusText = item.NewStatus;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Plan_without_linked_tasks_is_recognized()
    {
        Assert.False(PullDiff.HasLinkedTasks(_w.Plan, _w.Remote));
        _w.Task("Task", 4, 5);
        Assert.False(PullDiff.HasLinkedTasks(_w.Plan, _w.Remote));
        _w.Send();
        Assert.True(PullDiff.HasLinkedTasks(_w.Plan, _w.Remote));
        _w.Remote.WorkPackages.Clear();
        Assert.False(PullDiff.HasLinkedTasks(_w.Plan, _w.Remote));
    }

    [Fact]
    public void Progress_is_never_sent()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.PercentComplete = 80;

        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Missing_progress_keeps_the_value_in_project()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        task.PercentComplete = 30;
        _w.Send();

        Assert.Empty(Pull());
    }

    [Fact]
    public void Summary_gets_the_status_but_not_the_progress()
    {
        // Project spreads the progress of a summary over its children.
        PlanTask summary = _w.Summary("Summary");
        _w.Task("Child", 4, 5, summary);
        _w.Send();
        _w.Wp(summary).PercentageDone = 50;
        _w.Wp(summary).StatusName = "New";
        PullItem item = Assert.Single(Pull());

        Assert.Equal(0, item.NewPercent);
        Assert.Equal("New", item.NewStatus);
    }

    [Fact]
    public void Spent_time_comes_from_openproject_for_tasks_and_summaries()
    {
        PlanTask summary = _w.Summary("Summary"), task = _w.Task("Child", 4, 5, summary);
        _w.Send();
        (summary.SpentHours, task.SpentHours) = (0, 1.5);
        _w.Wp(summary).SpentHours = 3.83m;
        _w.Wp(task).SpentHours = 1.5m;
        PullItem item = Assert.Single(Pull());

        Assert.Equal((summary.Guid, 0.0, 3.83), (item.TaskGuid, item.OldSpentHours, item.NewSpentHours));
        summary.SpentHours = item.NewSpentHours;
        Assert.Empty(Pull());
    }

    [Theory]
    [InlineData(null, 2.0)]
    [InlineData(1.0, null)]
    public void Spent_time_is_skipped_without_a_field_or_without_permission(double? plan, double? remote)
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.SpentHours = plan;
        _w.Wp(task).SpentHours = (decimal?)remote;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Copied_task_pulls_nothing_from_the_original()
    {
        PlanTask original = _w.Task("Original", 4, 5);
        _w.Send();
        _w.Wp(original).PercentageDone = 40;
        PlanTask copy = _w.Task("Copy", 4, 5);
        copy.WorkPackageIdText = original.WorkPackageIdText;
        copy.SyncStateText = original.SyncStateText;

        Assert.Equal(original.Guid, Assert.Single(Pull()).TaskGuid);
    }

    [Fact]
    public void Tasks_that_moved_are_to_blame()
    {
        (PullItem started, PullItem other) = TwoItems();

        // The successor moved as well, but it is not part of the pull.
        Assert.Equal([started.TaskGuid], PullDiff.FindCulprits([started, other], new HashSet<Guid> { started.TaskGuid, Guid.NewGuid() }));
    }

    [Fact]
    public void Without_a_direct_culprit_all_progress_changes_are_to_blame()
    {
        (PullItem started, PullItem statusOnly) = TwoItems();
        Assert.Equal([started.TaskGuid], PullDiff.FindCulprits([started, statusOnly], new HashSet<Guid> { Guid.NewGuid() }));
    }

    [Fact]
    public void No_moved_task_means_no_culprit()
    {
        (PullItem started, PullItem other) = TwoItems();
        Assert.Empty(PullDiff.FindCulprits([started, other], new HashSet<Guid>()));
    }

    private (PullItem, PullItem) TwoItems()
    {
        PlanTask started = _w.Task("Started", 4, 5), statusOnly = _w.Task("Status", 6, 7);
        started.PercentComplete = 50;
        _w.Send();
        _w.Wp(started).PercentageDone = 0;
        _w.Wp(statusOnly).StatusName = "New";
        IReadOnlyList<PullItem> items = Pull();
        return (items[0], items[1]);
    }
}
