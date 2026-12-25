using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan section 4, fields.</summary>
public class FieldMappingTests
{
    private readonly World _w = new();

    private DesiredWorkPackage Desired(PlanTask task) => _w.Diff().Desired[task.Guid];

    [Fact]
    public void Name_becomes_trimmed_subject()
    {
        Assert.Equal("Design", Desired(_w.Task(" Design ", 4, 5)).Subject);
    }

    [Theory]
    [InlineData(255, false)]
    [InlineData(256, true)]
    public void Subject_is_limited_to_255_characters_with_warning(int length, bool warns)
    {
        PlanTask task = _w.Task(new string('x', length), 4, 5);
        SyncPlan plan = _w.Diff();

        Assert.Equal(255, plan.Desired[task.Guid].Subject.Length);
        Assert.Equal(warns, plan.Warnings.Any(x => x.Code == WarningCode.SubjectTruncated && x.TaskGuid == task.Guid));
    }

    [Fact]
    public void Truncation_does_not_split_a_surrogate_pair()
    {
        PlanTask task = _w.Task(new string('x', 254) + "😀", 4, 5);

        Assert.Equal(new string('x', 254), Desired(task).Subject);
    }

    [Fact]
    public void Task_without_name_is_skipped_and_children_move_to_the_next_ancestor()
    {
        PlanTask root = _w.Summary("Root");
        PlanTask unnamed = _w.Summary(" ", root);
        PlanTask child = _w.Task("Child", 4, 5, unnamed);
        SyncPlan plan = _w.Diff();

        Assert.DoesNotContain(plan.Items, i => i.TaskGuid == unnamed.Guid);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.EmptyName && x.TaskGuid == unnamed.Guid);
        Assert.Equal(root.Guid, plan.Desired[child.Guid].ParentTaskGuid);
    }

    [Fact]
    public void Inactive_task_is_not_sent()
    {
        PlanTask task = _w.Task("Inactive", 4, 5);
        task.IsActive = false;
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Items);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.InactiveTask);
    }

    [Fact]
    public void Task_that_becomes_inactive_is_neither_changed_nor_orphaned()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        task.IsActive = false;
        task.Name = "Changed";

        Assert.Empty(_w.Diff().Items);
    }

    [Fact]
    public void Parents_are_created_before_children_whatever_the_input_order()
    {
        PlanTask root = _w.Summary("Root");
        PlanTask middle = _w.Summary("Middle", root);
        PlanTask leaf = _w.Task("Leaf", 4, 5, middle);
        _w.Plan.Tasks.Reverse();

        Assert.Equal(new Guid?[] { root.Guid, middle.Guid, leaf.Guid }, _w.Diff().Items.Select(i => i.TaskGuid));
    }

    [Fact]
    public void Moving_a_task_changes_the_parent()
    {
        PlanTask a = _w.Summary("A");
        PlanTask b = _w.Summary("B");
        _w.Task("Keeps A a summary", 4, 5, a);
        _w.Task("Keeps B a summary", 4, 5, b);
        PlanTask task = _w.Task("Task", 4, 5, a);
        _w.Send();
        task.ParentGuid = b.Guid;

        SyncItem item = Assert.Single(_w.Diff().Items);
        Assert.Equal(SyncAction.Update, item.Action);
        Assert.Equal(SyncField.Parent, Assert.Single(item.Changes).Field);
        _w.Send();
        Assert.Equal(_w.Wp(b).Id, _w.Wp(task).ParentId);
    }

    [Fact]
    public void Type_follows_the_kind_of_task()
    {
        PlanTask summary = _w.Summary("Summary");
        PlanTask task = _w.Task("Task", 4, 5, summary);
        PlanTask milestone = _w.Milestone("Milestone", 8, summary);
        SyncPlan plan = _w.Diff();

        Assert.Equal(World.SummaryType, plan.Desired[summary.Guid].TypeId);
        Assert.Equal(World.TaskType, plan.Desired[task.Guid].TypeId);
        Assert.Equal(World.MilestoneType, plan.Desired[milestone.Guid].TypeId);
    }

    [Fact]
    public void Summary_marked_as_milestone_stays_a_summary()
    {
        // OpenProject rejects children below a milestone (422).
        PlanTask summary = _w.Summary("Summary");
        summary.IsMilestone = true;

        Assert.Equal(World.SummaryType, Desired(summary).TypeId);
        Assert.False(Desired(summary).IsMilestone);
    }

    [Fact]
    public void Dates_lose_their_time()
    {
        DesiredWorkPackage desired = Desired(_w.Task("Task", 4, 8));

        Assert.Equal(World.Day(4), desired.StartDate);
        Assert.Equal(World.Day(8), desired.DueDate);
        Assert.True(desired.ScheduleManually);
    }

    [Fact]
    public void Task_without_dates_is_sent_without_dates()
    {
        PlanTask task = _w.Task("Task", 4, 8);
        task.Start = task.Finish = null;

        Assert.Null(Desired(task).StartDate);
        Assert.Null(Desired(task).DueDate);
    }

    [Fact]
    public void Milestone_uses_its_finish_as_single_date()
    {
        PlanTask milestone = _w.Milestone("Milestone", 15);
        milestone.Start = World.Day(14);
        DesiredWorkPackage desired = Desired(milestone);

        Assert.True(desired.IsMilestone);
        Assert.Equal(World.Day(15), desired.StartDate);
        Assert.Equal(World.Day(15), desired.DueDate);
    }

    [Fact]
    public void Summary_dates_are_never_sent_or_compared()
    {
        PlanTask summary = _w.Summary("Summary");
        _w.Task("Task", 4, 5, summary);
        Assert.Null(Desired(summary).StartDate);
        Assert.Null(Desired(summary).DueDate);

        _w.Send();
        _w.Wp(summary).StartDate = World.Day(4);
        _w.Wp(summary).DueDate = World.Day(5);
        summary.Finish = World.Day(20);

        Assert.False(_w.Diff().HasChanges);
    }

    [Theory]
    [InlineData(8, 11, false)] // Friday to Monday spans a weekend but touches only working days
    [InlineData(9, 11, true)]
    [InlineData(8, 10, true)]
    public void Non_working_start_or_finish_ignores_the_calendar(int start, int finish, bool expected)
    {
        Assert.Equal(expected, Desired(_w.Task("Task", start, finish)).IgnoreNonWorkingDays);
    }

    [Fact]
    public void Holidays_count_as_non_working()
    {
        _w.Remote.Calendar.Holidays.Add(World.Day(6));

        Assert.True(Desired(_w.Task("Task", 5, 6)).IgnoreNonWorkingDays);
    }

    [Fact]
    public void Weekend_dates_survive_sending()
    {
        PlanTask task = _w.Task("Weekend", 9, 10);
        _w.Send();

        Assert.Equal(World.Day(9), _w.Wp(task).StartDate);
        Assert.False(_w.Diff().HasChanges);
    }
}
