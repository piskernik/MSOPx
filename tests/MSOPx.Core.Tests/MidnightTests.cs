namespace MSOPx.Core.Tests;

/// <summary>With a 24-hour calendar tasks may finish at 0:00, which still means the day before.</summary>
public class MidnightTests
{
    private readonly World _world = new();

    [Fact]
    public void Finish_at_midnight_belongs_to_the_day_before()
    {
        PlanTask task = _world.Task("A", 4, 6);
        task.Finish = World.Day(7);
        Assert.Equal(World.Day(6), _world.Diff().Desired[task.Guid].DueDate);
    }

    [Fact]
    public void Finish_at_midnight_is_never_before_the_start()
    {
        PlanTask task = _world.Task("A", 4, 4);
        task.Start = task.Finish = World.Day(4);
        Assert.Equal(World.Day(4), _world.Diff().Desired[task.Guid].DueDate);
    }

    [Fact]
    public void Milestones_at_midnight_keep_their_day()
    {
        PlanTask milestone = _world.Milestone("M", 7);
        milestone.Start = milestone.Finish = World.Day(7);
        Assert.Equal(World.Day(7), _world.Diff().Desired[milestone.Guid].DueDate);
    }

    [Fact]
    public void Elapsed_lags_count_from_the_day_before_as_well()
    {
        // Finishes at the end of Friday the 8th. Two elapsed days cover the weekend only.
        PlanTask a = _world.Task("A", 4, 8), b = _world.Task("B", 11, 12);
        a.Finish = World.Day(9);
        _world.Link(a, b, 2 * 1440, LagKind.Elapsed);
        Assert.Equal(0, Assert.Single(_world.Diff().Relations).Lag);

        a.Finish = World.Day(8);
        Assert.Equal(1, Assert.Single(_world.Diff().Relations).Lag);
    }
}
