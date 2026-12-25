using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan section 4, relations.</summary>
public class RelationTests
{
    private readonly World _w = new();
    private readonly PlanTask _a;
    private readonly PlanTask _b;

    public RelationTests()
    {
        _a = _w.Task("A", 4, 8);
        _b = _w.Task("B", 11, 12);
    }

    private bool Warned(WarningCode code) => _w.Diff().Warnings.Any(x => x.Code == code);

    [Fact]
    public void Finish_to_start_becomes_follows()
    {
        _w.Link(_a, _b, lag: 960);
        SyncPlan plan = _w.Diff();
        RelationItem item = Assert.Single(plan.Relations);

        Assert.Equal(RelationAction.Create, item.Action);
        Assert.Equal(RemoteRelation.Follows, item.Type);
        Assert.Equal(_b.Guid, item.SuccessorGuid);
        Assert.Equal(_a.Guid, item.PredecessorGuid);
        Assert.Equal(2, item.Lag);
        Assert.Empty(plan.Warnings);
    }

    [Theory]
    [InlineData(480, 1, false)]
    [InlineData(-960, -2, false)]
    [InlineData(240, 1, true)]
    [InlineData(120, 0, true)]
    [InlineData(-600, -1, true)]
    public void Working_lag_is_converted_to_days_and_rounding_warns(double minutes, int days, bool warns)
    {
        _w.Link(_a, _b, minutes);

        Assert.Equal(days, Assert.Single(_w.Diff().Relations).Lag);
        Assert.Equal(warns, Warned(WarningCode.LagRounded));
    }

    [Fact]
    public void Working_lag_uses_the_hours_per_day_of_the_plan()
    {
        _w.Plan.MinutesPerDay = 420;
        _w.Link(_a, _b, 840);

        Assert.Equal(2, Assert.Single(_w.Diff().Relations).Lag);
    }

    [Theory]
    [InlineData(2, 0)]   // Friday + 2 elapsed days = Sunday, successor starts Monday
    [InlineData(3, 1)]   // Monday evening, successor starts Tuesday
    [InlineData(7, 5)]
    [InlineData(-1, -1)]
    [InlineData(-7, -5)]
    public void Elapsed_lag_counts_the_working_days_it_spans(int elapsedDays, int days)
    {
        _w.Link(_a, _b, elapsedDays * 1440, LagKind.Elapsed);

        Assert.Equal(days, Assert.Single(_w.Diff().Relations).Lag);
        Assert.False(Warned(WarningCode.LagRounded));
    }

    [Fact]
    public void Elapsed_lag_without_predecessor_date_is_skipped_with_warning()
    {
        _a.Finish = null;
        _w.Link(_a, _b, 1440, LagKind.Elapsed);

        Assert.Empty(_w.Diff().Relations);
        Assert.True(Warned(WarningCode.LagNotConvertible));
    }

    [Theory]
    [InlineData(40, 2, false)]
    [InlineData(50, 3, true)] // 2.5 days
    public void Percent_lag_refers_to_the_predecessor_duration(double percent, int days, bool warns)
    {
        _w.Link(_a, _b, percent, LagKind.Percent);

        Assert.Equal(days, Assert.Single(_w.Diff().Relations).Lag);
        Assert.Equal(warns, Warned(WarningCode.LagRounded));
    }

    [Theory]
    [InlineData(LinkType.StartToStart)]
    [InlineData(LinkType.FinishToFinish)]
    [InlineData(LinkType.StartToFinish)]
    public void Other_link_types_become_relates_with_warning(LinkType type)
    {
        _w.Link(_a, _b, 480, type: type);
        RelationItem item = Assert.Single(_w.Diff().Relations);

        Assert.Equal(RemoteRelation.Relates, item.Type);
        Assert.Equal(0, item.Lag);
        Assert.True(Warned(WarningCode.LinkTypeNotSupported));
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void External_predecessor_is_skipped_with_warning()
    {
        _w.Plan.Links.Add(new PlanLink { SuccessorGuid = _b.Guid, IsExternal = true });

        Assert.Empty(_w.Diff().Relations);
        Assert.True(Warned(WarningCode.ExternalPredecessor));
    }

    [Fact]
    public void Link_to_a_task_that_is_not_sent_is_skipped_with_warning()
    {
        _a.IsActive = false;
        _w.Link(_a, _b);

        Assert.Empty(_w.Diff().Relations);
        Assert.True(Warned(WarningCode.LinkEndpointNotSynced));
    }

    [Fact]
    public void Link_to_an_ancestor_is_skipped_with_warning()
    {
        PlanTask root = _w.Summary("Root");
        PlanTask middle = _w.Summary("Middle", root);
        PlanTask child = _w.Task("Child", 4, 5, middle);
        _w.Link(root, child);

        Assert.Empty(_w.Diff().Relations);
        Assert.True(Warned(WarningCode.LinkToAncestor));
    }

    [Fact]
    public void Links_from_and_to_summaries_are_sent_but_summaries_are_not_restored()
    {
        PlanTask summary = _w.Summary("Summary");
        _w.Task("Child", 18, 19, summary);
        _w.Link(_a, summary);
        SyncPlan plan = _w.Diff();

        Assert.Single(plan.Relations);
        Assert.Empty(plan.SuccessorsToRestore);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Successor_dates_are_restored_after_creating_follows()
    {
        _w.Send();
        _w.Link(_a, _b, 4800);

        Assert.Equal(_b.Guid, Assert.Single(_w.Diff().SuccessorsToRestore));
        _w.Send();
        Assert.Equal(World.Day(11), _w.Wp(_b).StartDate);
        Assert.True(_w.Wp(_b).ScheduleManually);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Changed_lag_updates_the_own_relation()
    {
        PlanLink link = _w.Link(_a, _b);
        _w.Send();
        link.Lag = 480;
        RelationItem item = Assert.Single(_w.Diff().Relations);

        Assert.Equal(RelationAction.Update, item.Action);
        Assert.Equal(_w.Remote.Relations[0].Id, item.RelationId);
        Assert.Equal(1, item.Lag);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Changed_link_type_updates_the_own_relation()
    {
        PlanLink link = _w.Link(_a, _b);
        _w.Send();
        link.Type = LinkType.StartToStart;
        RelationItem item = Assert.Single(_w.Diff().Relations);

        Assert.Equal(RelationAction.Update, item.Action);
        Assert.Equal(RemoteRelation.Relates, item.Type);
    }

    [Fact]
    public void Update_from_relates_to_follows_restores_the_successor()
    {
        PlanLink link = _w.Link(_a, _b, type: LinkType.StartToStart);
        _w.Send();
        link.Type = LinkType.FinishToStart;

        Assert.Equal(_b.Guid, Assert.Single(_w.Diff().SuccessorsToRestore));
    }

    [Fact]
    public void Manual_relation_is_never_changed()
    {
        _w.Send();
        _w.Relate(_w.Wp(_b), _w.Wp(_a), RemoteRelation.Follows, 5, "by hand");
        _w.Link(_a, _b);
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Relations);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.RelationBlocked);
    }

    [Fact]
    public void Matching_manual_relation_is_accepted_silently_even_as_precedes()
    {
        _w.Send();
        _w.Relate(_w.Wp(_a), _w.Wp(_b), RemoteRelation.Precedes, 1, null);
        _w.Link(_a, _b, 480);
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Relations);
        Assert.Empty(plan.Warnings);
    }

    [Fact]
    public void Own_relation_without_link_is_reported_but_not_removed()
    {
        _w.Link(_a, _b);
        _w.Send();
        _w.Plan.Links.Clear();
        SyncPlan plan = _w.Diff();

        Assert.False(plan.HasChanges);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.StaleRelation);
    }

    [Fact]
    public void Manual_relation_without_link_is_not_mentioned()
    {
        _w.Send();
        _w.Relate(_w.Wp(_b), _w.Wp(_a), "blocks", 0, null);

        Assert.Empty(_w.Diff().Warnings);
    }

    [Fact]
    public void Reversed_link_is_blocked_by_the_old_own_relation()
    {
        PlanLink link = _w.Link(_a, _b);
        _w.Send();
        (link.PredecessorGuid, link.SuccessorGuid) = (link.SuccessorGuid, link.PredecessorGuid);
        SyncPlan plan = _w.Diff();

        Assert.Empty(plan.Relations);
        Assert.Contains(plan.Warnings, x => x.Code == WarningCode.RelationBlocked);
    }
}
