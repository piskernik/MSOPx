using System.Globalization;
using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Phase 13: actual costs from booked time, and the progress for the earned value.</summary>
public class ActualCostTests
{
    private const int Anna = 7, Ben = 8;
    private static readonly Guid AnnaResource = Guid.NewGuid(), BenResource = Guid.NewGuid();

    private readonly World _w = new();
    private readonly PlanTask _task;

    public ActualCostTests()
    {
        _w.Options.Settings.EarnedValue = true;
        _w.Options.Assignees[AnnaResource] = Anna;
        _w.Options.Assignees[BenResource] = Ben;
        _w.Plan.Resources[AnnaResource] = "Anna";
        _w.Plan.Resources[BenResource] = "Ben";
        _w.Plan.Rates[AnnaResource] = new List<PlanRate> { new(0, DateTime.MinValue, 50) };
        _w.Plan.Rates[BenResource] = new List<PlanRate> { new(0, DateTime.MinValue, 80) };
        _w.Plan.StatusDate = World.Day(8).AddHours(17);
        _w.Plan.CanWriteCosts = true;
        _w.Remote.TimeEntries = new List<TimeEntry>();
        _task = _w.Task("Task", 4, 5);
        _task.WorkMinutes = 600;
        _task.Assignments.Add(new PlanAssignment(AnnaResource, 600));
        _task.Costs = new PlanCosts { Baseline = 500, HasBaseline = true };
        _w.Send();
        (_w.Wp(_task).SpentHours, _w.Wp(_task).PercentageDone) = (0, null);
    }

    private void Book(PlanTask task, int user, int day, double hours)
    {
        RemoteWorkPackage wp = _w.Wp(task);
        _w.Remote.TimeEntries!.Add(new TimeEntry(wp.Id, user, World.Day(day), hours));
        wp.SpentHours = RemoteWorkPackage.RoundHours((double)(wp.SpentHours ?? 0) + hours);
    }

    private IReadOnlyList<PullItem> Pull() =>
        PullDiff.Compute(_w.Plan, _w.Remote, _w.Options.Settings, _w.Options, World.Day(20));

    /// <summary>What Project holds after writing, as measured.</summary>
    private static void Take(PullItem item, PlanTask task)
    {
        PlanCosts costs = task.Costs!;
        if (item.NewCosts != null)
        {
            costs.Actual = costs.Performed = item.NewCost!.Value;
        }

        if (item.NewPhysicalPercent is int percent)
        {
            (costs.PhysicalPercent, costs.UsesPhysicalPercent) = (percent, true);
            costs.Earned = costs.Baseline * percent / 100;
        }

        (task.PercentComplete, task.StatusText) = (item.NewPercent, item.NewStatus);
    }

    [Fact]
    public void Booked_hours_are_valued_with_the_rate_and_a_second_pull_is_empty()
    {
        Book(_task, Anna, 4, 5);
        Book(_task, Anna, 5, 3);
        _w.Wp(_task).PercentageDone = 50;
        PullItem item = Assert.Single(Pull());

        Assert.Equal((0m, 400m, 50), (item.OldCost, item.NewCost, item.NewPhysicalPercent));
        Assert.Equal(new[] { (World.Day(4), 250m), (World.Day(5), 150m) }, item.NewCosts!.Select(c => (c.Day, c.Cost)));
        Take(item, _task);
        Assert.Empty(Pull());
    }

    [Fact]
    public void Switched_off_nothing_changes()
    {
        Book(_task, Anna, 4, 5);
        _w.Options.Settings.EarnedValue = false;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Time_booked_after_the_status_date_does_not_count()
    {
        Book(_task, Anna, 8, 1);
        Book(_task, Anna, 9, 5);
        Assert.Equal(50, Assert.Single(Pull()).NewCost);
        _w.Plan.StatusDate = null;
        Assert.Equal(300, Assert.Single(Pull()).NewCost);
    }

    [Fact]
    public void The_rate_of_the_booked_day_counts_and_the_table_of_the_assignment()
    {
        _w.Plan.Rates[AnnaResource].Add(new PlanRate(0, World.Day(5), 70));
        _w.Plan.Rates[AnnaResource].Add(new PlanRate(1, DateTime.MinValue, 10));
        Book(_task, Anna, 4, 1);
        Book(_task, Anna, 5, 1);
        Assert.Equal(120, Assert.Single(Pull()).NewCost);
        _task.Assignments[0] = new PlanAssignment(AnnaResource, 600, 1);
        Assert.Equal(20, Assert.Single(Pull()).NewCost);
    }

    [Fact]
    public void Somebody_who_is_not_assigned_counts_with_the_own_rate()
    {
        Book(_task, Anna, 4, 1);
        Book(_task, Ben, 4, 1);
        PullItem item = Assert.Single(Pull());
        Assert.Equal(130, item.NewCost);
        Assert.Equal(new[] { AnnaResource, BenResource }.ToHashSet(), item.NewCosts!.Select(c => c.Resource).ToHashSet());
    }

    [Fact]
    public void Without_person_or_rate_the_costs_stay()
    {
        Book(_task, Anna, 4, 1);
        Book(_task, 99, 4, 2);
        PullItem item = Assert.Single(Pull());
        Assert.Equal((CostObstacle.PersonNotMapped, 2.0), (item.Obstacle, item.ObstacleHours));
        Assert.Null(item.NewCosts);
        Assert.False(item.HasChanges);

        _w.Options.Assignees[BenResource] = 99;
        _w.Plan.Rates[BenResource].Clear();
        Assert.Equal(CostObstacle.RateMissing, Assert.Single(Pull()).Obstacle);
        _w.Plan.Rates[BenResource].Add(new PlanRate(0, DateTime.MinValue, 0));
        Assert.Equal(CostObstacle.RateMissing, Assert.Single(Pull()).Obstacle);
    }

    [Fact]
    public void Two_resources_of_one_person_need_the_assignment_or_the_same_rate()
    {
        _w.Options.Assignees[BenResource] = Anna;
        Book(_task, Anna, 4, 1);
        Assert.Equal(50, Assert.Single(Pull()).NewCost);
        _task.Assignments.Clear();
        Assert.Equal(CostObstacle.PersonAmbiguous, Assert.Single(Pull()).Obstacle);
        _w.Plan.Rates[BenResource] = _w.Plan.Rates[AnnaResource];
        Assert.Equal(50, Assert.Single(Pull()).NewCost);
    }

    [Fact]
    public void Other_costs_are_not_overwritten()
    {
        (_task.Costs!.HasOtherCosts, _task.Costs.Actual) = (true, 100);
        Assert.Empty(Pull());
        Book(_task, Anna, 4, 1);
        Assert.Equal(CostObstacle.OtherCosts, Assert.Single(Pull()).Obstacle);
    }

    [Fact]
    public void Time_booked_on_a_summary_is_reported()
    {
        PlanTask summary = _w.Summary("Summary");
        summary.Costs = new PlanCosts();
        _w.Task("Child", 4, 5, summary).Costs = new PlanCosts();
        _w.Send();
        Book(summary, Anna, 4, 2);
        PullItem item = Assert.Single(Pull());
        Assert.Equal((CostObstacle.Summary, 2.0, false), (item.Obstacle, item.ObstacleHours, item.HasChanges));
    }

    [Fact]
    public void Entries_that_cannot_be_seen_do_not_lower_the_costs()
    {
        _task.Costs!.Actual = _task.Costs.Performed = 400;
        _w.Wp(_task).SpentHours = 8;
        Assert.Equal(CostObstacle.EntriesMissing, Assert.Single(Pull()).Obstacle);
        _w.Wp(_task).SpentHours = null;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Costs_project_calculates_itself_are_not_written()
    {
        _w.Plan.CanWriteCosts = false;
        Book(_task, Anna, 4, 1);
        Assert.Empty(Pull());
    }

    [Fact]
    public void Costs_that_do_not_count_yet_are_written_again()
    {
        Book(_task, Anna, 4, 1);
        (_task.Costs!.Actual, _task.Costs.Performed) = (50, 0);
        Assert.NotNull(Assert.Single(Pull()).NewCosts);

        // Without an assignment Project spreads the costs itself.
        _task.Assignments.Clear();
        Assert.Empty(Pull());
    }

    [Fact]
    public void Earned_value_is_written_again_after_the_status_date_went_back()
    {
        _w.Wp(_task).PercentageDone = 50;
        PullItem first = Assert.Single(Pull());
        Assert.Equal(((int?)null, false), (first.OldPhysicalPercent, first.RepeatsEarnedValue));
        Take(first, _task);
        Assert.Empty(Pull());
        _task.Costs!.Earned = 70;
        PullItem item = Assert.Single(Pull());
        Assert.True(item.HasChanges);
        Assert.Equal((50, true), (item.NewPhysicalPercent, item.RepeatsEarnedValue));
    }

    [Fact]
    public void Missing_progress_keeps_the_method()
    {
        _w.Wp(_task).PercentageDone = null;
        Assert.Empty(Pull());
    }

    [Fact]
    public void Requirements_are_named()
    {
        Assert.Empty(EarnedValueCheck.Compute(_w.Plan, _w.Remote, _w.Options, World.Day(8)));
        _task.Costs = new PlanCosts();
        _w.Plan.StatusDate = null;
        _w.Plan.CanWriteCosts = false;
        _w.Plan.Rates[BenResource].Clear();
        _w.Wp(_task).SpentHours = null;
        Assert.Equal(new[]
        {
            (EarnedValueIssue.CostsCalculated, 1), (EarnedValueIssue.TimeNotVisible, 1), (EarnedValueIssue.NoBaseline, 1),
            (EarnedValueIssue.RateMissing, 1), (EarnedValueIssue.NoStatusDate, 1),
        }, EarnedValueCheck.Compute(_w.Plan, _w.Remote, _w.Options, World.Day(8)).Select(i => (i.Key, i.Value)));

        _w.Plan.StatusDate = World.Day(7);
        _task.Costs.HasBaseline = true;
        var issues = EarnedValueCheck.Compute(_w.Plan, _w.Remote, _w.Options, World.Day(8)).Select(i => i.Key).ToList();
        Assert.Contains(EarnedValueIssue.StatusDatePast, issues);
        Assert.Contains(EarnedValueIssue.NoBaselineCost, issues);
        Assert.DoesNotContain(EarnedValueIssue.NoBaseline, issues);
    }

    [Theory]
    [InlineData("50,50 €/Std.", "€", "de-DE", 50.5)]
    [InlineData("€ 1.234,50/Std.", "€", "de-DE", 1234.5)]
    [InlineData("$50.00/h", "$", "en-US", 50.0)]
    [InlineData("Fr. 1'234.50/Std.", "Fr.", "de-CH", 1234.5)]
    [InlineData("", "€", "de-DE", null)]
    [InlineData("viel €/Std.", "€", "de-DE", null)]
    public void Rates_are_read_in_the_format_of_windows(string text, string symbol, string culture, double? expected)
    {
        var format = (CultureInfo)CultureInfo.GetCultureInfo(culture).Clone();
        if (culture == "de-CH")
        {
            format.NumberFormat.NumberGroupSeparator = "'";
        }

        Assert.Equal((decimal?)expected, PlanRate.Parse(text, symbol, format));
    }

    [Fact]
    public void Switch_is_stored_and_unknown_parts_are_refused()
    {
        var settings = new SyncSettings { EarnedValue = true };
        Assert.False(settings.IsDefault);
        Assert.Equal("1;Off=;OpenProject=;EarnedValue", settings.ToString());
        Assert.True(SyncSettings.TryParse(settings.ToString(), out SyncSettings parsed));
        Assert.True(parsed.EarnedValue);
        Assert.False(SyncSettings.TryParse("1;Off=;OpenProject=;Other", out _));
        Assert.Equal("", new SyncSettings().ToString());
    }
}
