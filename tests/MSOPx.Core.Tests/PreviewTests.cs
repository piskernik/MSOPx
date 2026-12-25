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
    public void Orphans_and_missing_work_packages_cannot_be_selected()
    {
        PlanTask a = _world.Task("A", 4, 5), b = _world.Task("B", 6, 7);
        _world.Send();
        _world.Plan.Tasks.Remove(a);
        _world.Remote.WorkPackages.Remove(_world.Wp(b));

        IReadOnlyList<PreviewRow> rows = Rows();

        Assert.Equal([SyncAction.RemoteMissing, SyncAction.Orphan], rows.Select(r => r.Item!.Action));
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
    public void Work_packages_of_other_plans_come_last()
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
    public void Nothing_to_do_gives_no_rows()
    {
        _world.Task("A", 4, 5);
        _world.Send();
        Assert.Empty(Rows());
    }
}
