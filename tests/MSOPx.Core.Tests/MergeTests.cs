using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 11: work packages without a task are added to a plan that already has some.</summary>
public class MergeTests
{
    private readonly World _w = new();
    private readonly PlanTask _phase, _old;
    private int _nextId = 1000;

    public MergeTests()
    {
        _phase = _w.Summary("Phase");
        _old = _w.Task("Old", 4, 8, _phase);
        _w.Send();
    }

    private RemoteWorkPackage New(string subject, int start = 5, int due = 6, PlanTask? under = null, int? parentId = null, int type = World.TaskType)
    {
        var wp = new RemoteWorkPackage
        {
            Id = _nextId++, Subject = subject, TypeId = type, ParentId = under == null ? parentId : _w.Wp(under).Id,
            StartDate = World.Day(start), DueDate = World.Day(due), ScheduleManually = true,
        };
        _w.Remote.WorkPackages.Add(wp);
        return wp;
    }

    private ImportPlan Merge() => ImportPlan.ComputeMissing(_w.Plan, _w.Remote, _w.Types, new HashSet<int> { World.MilestoneType });

    private ImportRow Row(RemoteWorkPackage wp) => Merge().Rows.Single(r => r.WorkPackage == wp);

    [Fact]
    public void Nothing_is_offered_if_every_work_package_has_a_task() => Assert.Empty(Merge().Rows);

    [Fact]
    public void New_work_packages_are_placed_below_the_task_of_their_parent()
    {
        RemoteWorkPackage top = New("Top"), child = New("Child", under: _phase);
        Assert.Equal((null, 1), (Row(top).ParentTaskGuid, Row(top).Level));
        Assert.Equal((_phase.Guid, 1), (Row(child).ParentTaskGuid, Row(child).Level));
        Assert.All(Merge().Rows, r => Assert.True(r.SelectedByDefault));
        Assert.All(Merge().Rows, r => Assert.Empty(r.Notices));
        Assert.All(Merge().Rows, r => Assert.Equal(SyncAction.NewInOpenProject, r.Reason));
    }

    [Fact]
    public void New_parent_and_child_belong_together()
    {
        RemoteWorkPackage parent = New("Parent", under: _phase, type: World.SummaryType), child = New("Child", parentId: parent.Id);
        ImportPlan plan = Merge();
        Assert.Equal(new[] { (parent.Id, 1, true), (child.Id, 2, false) }, plan.Rows.Select(r => (r.WorkPackage.Id, r.Level, r.IsSummary)));
        Assert.Null(plan.Rows[1].ParentTaskGuid);
        Assert.Empty(plan.Importable(new[] { child.Id }));
        Assert.Equal(2, plan.Importable(new[] { parent.Id, child.Id }).Count);
    }

    [Fact]
    public void A_task_that_would_become_a_summary_is_announced()
    {
        ImportRow row = Row(New("Child", under: _old));
        Assert.Equal((_old.Guid, false), (row.ParentTaskGuid, row.SelectedByDefault));
        Assert.Equal(ImportNotice.ParentBecomesSummary, Assert.Single(row.Notices));
    }

    [Fact]
    public void Inactive_parent_counts_as_missing()
    {
        RemoteWorkPackage wp = New("Child", under: _phase);
        _phase.IsActive = false;
        Assert.Equal((null, false), (Row(wp).ParentTaskGuid, Row(wp).SelectedByDefault));
        Assert.Equal(ImportNotice.ParentElsewhere, Assert.Single(Row(wp).Notices));
    }

    [Fact]
    public void Same_name_as_a_task_not_sent_yet_may_be_a_duplicate()
    {
        _w.Task("Draft", 5, 6);
        Assert.Equal((false, ImportNotice.SameName), (Row(New(" draft ")).SelectedByDefault, Row(_w.Remote.WorkPackages[^1]).Notices.First(n => n == ImportNotice.SameName)));
        Assert.Empty(Row(New("Old")).Notices);
    }

    [Fact]
    public void Deleted_and_foreign_ones_are_extra_and_not_recommended()
    {
        RemoteWorkPackage deleted = _w.Wp(_old), foreign = New("Foreign");
        foreign.MspGuid = SyncState.FormatGuid(Guid.NewGuid());
        _w.Plan.Tasks.Remove(_old);

        Assert.Equal((SyncAction.DeletedInPlan, true, false), (Row(deleted).Reason!.Value, Row(deleted).IsExtra, Row(deleted).SelectedByDefault));
        Assert.Equal(ImportNotice.DeletedInPlan, Assert.Single(Row(deleted).Notices));
        Assert.Equal((SyncAction.Orphan, true, false), (Row(foreign).Reason!.Value, Row(foreign).IsExtra, Row(foreign).SelectedByDefault));
        Assert.Equal(ImportNotice.BelongsToPlan, Assert.Single(Row(foreign).Notices));
    }

    [Fact]
    public void Deleted_parent_is_shown_with_its_new_child()
    {
        RemoteWorkPackage deleted = _w.Wp(_old), child = New("Child", under: _old);
        _w.Plan.Tasks.Remove(_old);
        Assert.False(Row(deleted).IsExtra);
        Assert.False(Row(child).IsExtra);
        Assert.False(Row(child).SelectedByDefault);
    }

    [Fact]
    public void Links_to_tasks_in_the_plan_are_kept_apart()
    {
        RemoteWorkPackage a = New("A", 11, 12), b = New("B", 13, 14);
        RemoteWorkPackage old = _w.Wp(_old);
        _w.Relate(a, old, RemoteRelation.Follows, 0, null);
        _w.Relate(b, a, RemoteRelation.Follows, 0, null);
        _w.Relate(old, b, RemoteRelation.Follows, 0, null);
        _w.Relate(old, _w.Wp(_phase), RemoteRelation.Follows, 0, null);

        ImportPlan plan = Merge();
        Assert.Equal(new[] { (old.Id, a.Id), (a.Id, b.Id), (b.Id, old.Id) }, plan.Links.Select(l => (l.PredecessorId, l.SuccessorId)));
        Assert.Equal(_old.Guid, plan.TasksInPlan[old.Id]);
        Assert.All(plan.Rows, r => Assert.Empty(r.Notices));
    }

    [Fact]
    public void Starting_before_the_end_of_a_predecessor_in_the_plan_needs_manual_scheduling()
    {
        RemoteWorkPackage wp = New("A", 5, 6);
        _w.Relate(wp, _w.Wp(_old), RemoteRelation.Follows, 0, null);
        Assert.Equal(ImportNotice.ManualScheduling, Assert.Single(Row(wp).Notices));
    }

    [Fact]
    public void Copied_task_does_not_count_as_deviating()
    {
        RemoteWorkPackage wp = New("A", 5, 6);
        PlanTask copy = _w.Task("Copy", 11, 12);
        copy.WorkPackageIdText = wp.Id.ToString();
        copy.SyncStateText = _old.SyncStateText;
        Assert.Empty(Merge().FindDeviations(_w.Plan));
    }

    [Fact]
    public void Rows_outside_the_dates_of_their_phase_are_the_first_suspects()
    {
        _phase.Finish = World.Day(8).AddHours(17);
        RemoteWorkPackage inside = New("Inside", 5, 6, _phase), late = New("Late", 11, 12, _phase), top = New("Top", 11, 12);
        ImportPlan plan = Merge();
        Assert.Equal(new[] { late.Id }, plan.FindCulprits(plan.Rows, _w.Plan).Select(r => r.WorkPackage.Id));

        IReadOnlyList<ImportRow> others = plan.Importable(new[] { inside.Id, top.Id });
        Assert.Equal(new[] { inside.Id }, plan.FindCulprits(others, _w.Plan).Select(r => r.WorkPackage.Id));
        Assert.Equal(new[] { top.Id }, plan.FindCulprits(plan.Importable(new[] { top.Id }), _w.Plan).Select(r => r.WorkPackage.Id));
    }

    [Fact]
    public void Nested_culprit_names_its_whole_branch()
    {
        _phase.Finish = World.Day(8).AddHours(17);
        RemoteWorkPackage parent = New("Parent", 5, 12, _phase, type: World.SummaryType), child = New("Child", 11, 12, parentId: parent.Id);
        ImportPlan plan = Merge();
        Assert.Equal(new[] { parent.Id, child.Id }, plan.FindCulprits(plan.Rows, _w.Plan).Select(r => r.WorkPackage.Id));
    }

    [Fact]
    public void Nothing_is_left_to_send_after_taking_over()
    {
        RemoteWorkPackage wp = New("A", 5, 6, _phase);
        ImportTests.Imported(_w.Task("A", 5, 6, _phase), wp);
        _w.Plan.Ledger.Add(wp);
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(Merge().Rows);
    }
}
