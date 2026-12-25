namespace MSOPx.Core.Tests;

public class PreviewTests
{
    private readonly World _world = new();

    private IReadOnlyList<PreviewRow> Rows() => Preview.Build(_world.Plan, _world.Diff());

    [Fact]
    public void Writing_rows_are_selected_and_relations_name_both_tasks()
    {
        PlanTask a = _world.Task("A", 4, 5), b = _world.Task("B", 6, 7);
        _world.Link(a, b);

        IReadOnlyList<PreviewRow> rows = Rows();

        Assert.Equal(["A", "B", "B"], rows.Select(r => r.Title));
        Assert.All(rows, r => Assert.True(r.CanSelect));
        Assert.Equal("A", rows[2].PredecessorTitle);
        Assert.NotNull(rows[2].Relation);
    }

    [Fact]
    public void Deleted_and_missing_work_packages_cannot_be_selected()
    {
        PlanTask a = _world.Task("A", 4, 5), b = _world.Task("B", 6, 7);
        _world.Send();
        _world.Plan.Tasks.Remove(a);
        _world.Remote.WorkPackages.Remove(_world.Wp(b));

        IReadOnlyList<PreviewRow> rows = Rows();

        Assert.Equal([SyncAction.RemoteMissing, SyncAction.DeletedInPlan], rows.Select(r => r.Item!.Action));
        Assert.All(rows, r => Assert.False(r.CanSelect));
    }

    [Fact]
    public void Warnings_are_shown_at_the_task_or_in_a_row_of_their_own()
    {
        PlanTask a = _world.Task(new string('x', 300), 4, 5), inactive = _world.Task("Off", 6, 7);
        inactive.IsActive = false;

        IReadOnlyList<PreviewRow> rows = Rows();

        Assert.Equal(WarningCode.SubjectTruncated, Assert.Single(rows[0].Warnings).Code);
        Assert.Equal(a.Guid, rows[0].Item!.TaskGuid);
        Assert.Equal(("Off", false), (rows[1].Title, rows[1].CanSelect));
        Assert.Equal(WarningCode.InactiveTask, Assert.Single(rows[1].Warnings).Code);
        Assert.Equal(2, rows.Count);
    }

    [Fact]
    public void Work_packages_without_a_task_come_last()
    {
        PlanTask old = _world.Task("Old", 4, 5);
        _world.Send();
        _world.Plan.Tasks.Remove(old);
        PlanTask a = _world.Task("A", 4, 5), b = _world.Task("B", 6, 7);
        _world.Link(a, b);
        _world.Task("Off", 6, 7).IsActive = false;

        Assert.Equal(["A", "B", "B", "Off", "Old"], Rows().Select(r => r.Title));
    }

    [Fact]
    public void Only_work_packages_without_a_task_are_outside_the_plan()
    {
        PlanTask old = _world.Task("Old", 4, 5);
        _world.Send();
        _world.Plan.Tasks.Remove(old);
        _world.Task("A", 4, 5);

        Assert.Equal([false, true], Rows().Select(r => r.IsOutsidePlan));
    }

    [Fact]
    public void Work_package_taken_over_by_another_plan_is_not_selected()
    {
        PlanTask a = _world.Task("A", 4, 5), b = _world.Task("B", 6, 7), c = _world.Task("C", 6, 7);
        _world.Send();
        TakeOver(a);
        a.Name = "A2";
        _world.Link(a, b);
        c.Name = "Changed";

        IReadOnlyList<PreviewRow> rows = Rows();

        Assert.All(rows, r => Assert.True(r.CanSelect));
        Assert.Equal([("A2", false), ("Changed", true), ("B", false)], rows.Select(r => (r.Title, r.SelectedByDefault)));
        Assert.Equal(WarningCode.LinkTakenOver, Assert.Single(rows[0].Warnings).Code);
    }

    [Fact]
    public void Taking_a_work_package_back_is_possible()
    {
        PlanTask a = _world.Task("A", 4, 5);
        _world.Send();
        TakeOver(a);
        a.Name = "A2";

        _world.Send();

        Assert.Equal(SyncState.FormatGuid(a.Guid), _world.Wp(a).MspGuid);
        Assert.Empty(Rows());
    }

    [Fact]
    public void Older_guid_in_an_unchanged_work_package_is_no_other_plan()
    {
        PlanTask a = _world.Task("A", 4, 5);
        _world.Send();
        _world.Wp(a).MspGuid = SyncState.FormatGuid(Guid.NewGuid());
        Assert.Empty(Rows());
        a.Name = "A2";

        PreviewRow row = Assert.Single(Rows());

        Assert.True(row.SelectedByDefault);
        Assert.Empty(row.Warnings);
    }

    [Fact]
    public void Emptied_guid_is_no_other_plan()
    {
        PlanTask a = _world.Task("A", 4, 5);
        _world.Send();
        _world.Wp(a).MspGuid = null;
        _world.Wp(a).LockVersion++;
        a.Name = "A2";

        Assert.True(Assert.Single(Rows()).SelectedByDefault);
    }

    private void TakeOver(PlanTask task)
    {
        _world.Wp(task).MspGuid = SyncState.FormatGuid(Guid.NewGuid());
        _world.Wp(task).LockVersion++;
    }

    [Fact]
    public void Nothing_to_do_gives_no_rows()
    {
        _world.Task("A", 4, 5);
        _world.Send();
        Assert.Empty(Rows());
    }
}
