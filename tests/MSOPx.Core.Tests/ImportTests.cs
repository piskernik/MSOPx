using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 6: one-time import into an empty plan.</summary>
public class ImportTests
{
    private const int BugType = 9, OtherMilestoneType = 8;
    private readonly World _w = new();
    private int _nextId = 1;

    private RemoteWorkPackage Wp(string subject, int? start, int? due, int? parent = null, int type = World.TaskType)
    {
        var wp = new RemoteWorkPackage
        {
            Id = _nextId++, Subject = subject, TypeId = type, ParentId = parent,
            StartDate = start is int s ? World.Day(s) : null, DueDate = due is int d ? World.Day(d) : null,
        };
        _w.Remote.WorkPackages.Add(wp);
        return wp;
    }

    private ImportPlan Import() => ImportPlan.Compute(_w.Remote, _w.Types, new HashSet<int> { World.MilestoneType, OtherMilestoneType });

    private ImportRow Row(RemoteWorkPackage wp) => Import().Rows.Single(r => r.WorkPackage == wp);

    [Fact]
    public void Rows_follow_the_outline_and_then_the_id()
    {
        RemoteWorkPackage child = Wp("Child of B", 4, 5, parent: 3);
        RemoteWorkPackage a = Wp("A", 4, 5);
        RemoteWorkPackage b = Wp("B", 4, 5, type: World.SummaryType);
        RemoteWorkPackage second = Wp("Second child", 4, 5, parent: 3);

        IReadOnlyList<ImportRow> rows = Import().Rows;
        Assert.Equal(new[] { a, b, child, second }, rows.Select(r => r.WorkPackage));
        Assert.Equal(new[] { 1, 1, 2, 2 }, rows.Select(r => r.Level));
        Assert.Equal(new[] { false, true, false, false }, rows.Select(r => r.IsSummary));
        Assert.All(rows, r => Assert.True(r.SelectedByDefault));
        Assert.All(rows, r => Assert.Empty(r.Notices));
    }

    [Theory]
    [InlineData("Tab\tand\r\nline", "Tab and  line", true)]
    [InlineData("  edges  ", "edges", true)]
    [InlineData("a; b, [c]", "a; b, [c]", false)]
    public void Names_are_made_acceptable_for_project(string subject, string name, bool changes)
    {
        RemoteWorkPackage wp = Wp(subject, 4, 5);
        Assert.Equal((name, changes), (Row(wp).Name, Row(wp).Notices.Contains(ImportNotice.NameWillChange)));
    }

    [Fact]
    public void Circular_parents_are_left_out()
    {
        Wp("A", 4, 5, parent: 2);
        Wp("B", 4, 5, parent: 1);
        Assert.Empty(Import().Rows);
    }

    [Fact]
    public void Work_packages_of_another_plan_are_not_selected()
    {
        RemoteWorkPackage wp = Wp("Taken", 4, 5);
        wp.MspGuid = SyncState.FormatGuid(Guid.NewGuid());
        Assert.False(Row(wp).SelectedByDefault);
        Assert.Contains(ImportNotice.BelongsToPlan, Row(wp).Notices);
    }

    [Fact]
    public void Missing_dates()
    {
        RemoteWorkPackage none = Wp("None", null, null), start = Wp("Start", 4, null), due = Wp("Due", null, 5);
        RemoteWorkPackage summary = Wp("Summary", null, null, type: World.SummaryType);
        Wp("Child", 4, 5, parent: summary.Id);

        Assert.Equal((false, ImportNotice.NoDates), (Row(none).SelectedByDefault, Assert.Single(Row(none).Notices)));
        Assert.Equal((true, ImportNotice.OneDateMissing), (Row(start).SelectedByDefault, Assert.Single(Row(start).Notices)));
        Assert.Equal((World.Day(4), World.Day(4)), (Row(start).Start, Row(start).Finish));
        Assert.Equal((World.Day(5), World.Day(5)), (Row(due).Start, Row(due).Finish));
        Assert.Empty(Row(summary).Notices);
    }

    [Fact]
    public void Types_that_sending_would_change_are_announced()
    {
        RemoteWorkPackage bug = Wp("Bug", 4, 5, type: BugType), other = Wp("Other", 4, 4, type: OtherMilestoneType);
        RemoteWorkPackage emptyPhase = Wp("Phase without children", 4, 5, type: World.SummaryType);
        RemoteWorkPackage milestone = Wp("Milestone", 4, 4, type: World.MilestoneType);

        Assert.Equal(ImportNotice.TypeWillChange, Assert.Single(Row(bug).Notices));
        Assert.Equal(ImportNotice.TypeWillChange, Assert.Single(Row(other).Notices));
        Assert.Equal(ImportNotice.TypeWillChange, Assert.Single(Row(emptyPhase).Notices));
        Assert.True(Row(other).IsMilestone);
        Assert.True(Row(milestone).IsMilestone);
        Assert.Empty(Row(milestone).Notices);
    }

    [Fact]
    public void Parent_outside_the_project()
    {
        RemoteWorkPackage wp = Wp("Child", 4, 5, parent: 77);
        Assert.Equal((1, false), (Row(wp).Level, Row(wp).SelectedByDefault));
        Assert.Equal(ImportNotice.ParentElsewhere, Assert.Single(Row(wp).Notices));
    }

    [Fact]
    public void Follows_becomes_a_link_in_either_notation()
    {
        RemoteWorkPackage a = Wp("A", 4, 5), b = Wp("B", 7, 8), c = Wp("C", 11, 11);
        _w.Relate(b, a, RemoteRelation.Follows, 1, null);
        _w.Relate(b, c, RemoteRelation.Precedes, 0, null);

        Assert.Equal(new[] { (a.Id, b.Id, 1), (b.Id, c.Id, 0) },
            Import().Links.Select(l => (l.PredecessorId, l.SuccessorId, l.LagDays)));
        Assert.Empty(Row(b).Notices);
    }

    [Fact]
    public void Other_relations_are_announced()
    {
        RemoteWorkPackage a = Wp("A", 4, 5), b = Wp("B", 6, 7);
        _w.Relate(b, a, "blocks", 0, null);
        Assert.Empty(Import().Links);
        Assert.Equal(ImportNotice.RelationNotImported, Assert.Single(Row(b).Notices));
    }

    [Theory]
    [InlineData(6, 7, 0, false)]
    [InlineData(5, 7, 0, true)]
    [InlineData(6, 7, 1, true)]
    [InlineData(5, 7, -1, false)]
    public void Start_before_the_predecessor_allows_it_needs_manual_scheduling(int start, int due, int lag, bool manual)
    {
        RemoteWorkPackage a = Wp("A", 4, 5), b = Wp("B", start, due);
        _w.Relate(b, a, RemoteRelation.Follows, lag, null);
        Assert.Equal(manual, Row(b).Notices.Contains(ImportNotice.ManualScheduling));
    }

    [Fact]
    public void Milestone_may_be_on_the_day_its_predecessor_ends()
    {
        RemoteWorkPackage a = Wp("A", 4, 5), m = Wp("M", 5, 5, type: World.MilestoneType);
        _w.Relate(m, a, RemoteRelation.Follows, 0, null);
        Assert.Empty(Row(m).Notices);
    }

    [Fact]
    public void Dates_on_a_weekend_need_manual_scheduling()
    {
        Assert.Contains(ImportNotice.ManualScheduling, Row(Wp("Sat", 9, 12)).Notices);
        Assert.Contains(ImportNotice.ManualScheduling, Row(Wp("Sun", 7, 10)).Notices);
        Assert.Empty(Row(Wp("Across", 8, 11)).Notices);
    }

    [Fact]
    public void Children_are_imported_only_together_with_all_parents()
    {
        RemoteWorkPackage a = Wp("A", null, null, type: World.SummaryType);
        RemoteWorkPackage b = Wp("B", null, null, parent: a.Id, type: World.SummaryType);
        RemoteWorkPackage c = Wp("C", 4, 5, parent: b.Id);
        RemoteWorkPackage d = Wp("D", 4, 5);

        ImportPlan plan = Import();
        Assert.Equal(new[] { d.Id }, plan.Importable(new[] { b.Id, c.Id, d.Id }).Select(r => r.WorkPackage.Id));
        Assert.Equal(4, plan.Importable(new[] { a.Id, b.Id, c.Id, d.Id }).Count);
    }

    [Fact]
    public void After_the_import_only_the_link_is_left_to_send()
    {
        RemoteWorkPackage phase = Wp("Phase", 4, 8, type: World.SummaryType);
        phase.ScheduleManually = false;
        RemoteWorkPackage a = Wp("A", 4, 5, parent: phase.Id), b = Wp("B", 7, 8, parent: phase.Id);
        b.ScheduleManually = false;
        _w.Relate(b, a, RemoteRelation.Follows, 1, null);
        PlanTask p = Imported(_w.Summary("Phase"), phase);
        PlanTask ta = Imported(_w.Task("A", 4, 5, p), a), tb = Imported(_w.Task("B", 7, 8, p), b);
        _w.Link(ta, tb, lag: 480);

        SyncPlan sync = _w.Diff();
        Assert.Equal(3, sync.Items.Count);
        Assert.All(sync.Items, i => Assert.Equal((SyncAction.Update, true), (i.Action, i.IsLinkOnly)));
        Assert.Empty(sync.Relations);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
        Assert.Equal(SyncState.FormatGuid(ta.Guid), a.MspGuid);
    }

    [Fact]
    public void Real_changes_are_not_link_only()
    {
        RemoteWorkPackage a = Wp("A", 4, 5);
        Imported(_w.Task("Renamed", 4, 5), a);
        Assert.False(Assert.Single(_w.Diff().Items).IsLinkOnly);
    }

    [Fact]
    public void Deviations_name_the_cause_before_its_successors()
    {
        RemoteWorkPackage a = Wp("A", 5, 6), b = Wp("B", 7, 8), c = Wp("C", 11, 12);
        PlanTask ta = Imported(_w.Task("A", 6, 7), a), tb = Imported(_w.Task("B", 8, 11), b);
        Imported(_w.Task("C", 11, 12), c);
        _w.Link(ta, tb);

        Assert.Equal(new[] { ta.Guid }, Import().FindDeviations(_w.Plan));
        ta.Start = World.Day(5).AddHours(8);
        ta.Finish = World.Day(6).AddHours(17);
        Assert.Equal(new[] { tb.Guid }, Import().FindDeviations(_w.Plan));
    }

    private static PlanTask Imported(PlanTask task, RemoteWorkPackage wp)
    {
        task.WorkPackageIdText = wp.Id.ToString();
        task.SyncStateText = SyncState.For(task, wp, null).ToString();
        return task;
    }
}
