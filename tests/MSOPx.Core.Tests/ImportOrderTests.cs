using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 15: the import follows the order of a view in OpenProject.</summary>
public class ImportOrderTests
{
    private readonly World _w = new();

    private void Wp(int id, int? parent = null) => _w.Remote.WorkPackages.Add(new RemoteWorkPackage
    {
        Id = id, Subject = "WP " + id, TypeId = World.TaskType, ParentId = parent, StartDate = World.Day(4), DueDate = World.Day(5),
    });

    private ImportPlan Import(params int[]? view) =>
        ImportPlan.Compute(_w.Remote, _w.Types, new HashSet<int> { World.MilestoneType }, viewOrder: view);

    private int[] Order(params int[]? view) => Import(view).Rows.Select(r => r.WorkPackage.Id).ToArray();

    [Fact]
    public void Siblings_follow_the_view()
    {
        Wp(1);
        Wp(2);
        Wp(3);
        Assert.Equal([3, 1, 2], Order(3, 1, 2));
    }

    [Fact]
    public void The_outline_wins_over_the_view()
    {
        Wp(1);
        Wp(2);
        Wp(3, parent: 1);
        Wp(4, parent: 1);

        // A sorted view may list children before their parents.
        Assert.Equal([2, 1, 4, 3], Order(4, 2, 3, 1));
    }

    [Fact]
    public void A_parent_outside_the_view_takes_the_place_of_its_first_child()
    {
        Wp(1);
        Wp(2);
        Wp(3, parent: 1);
        Wp(4, parent: 3);
        Wp(5);
        Assert.Equal([5, 1, 3, 4, 2], Order(5, 4, 2));
    }

    [Fact]
    public void Children_do_not_move_a_grandparent_past_a_parent_in_the_view()
    {
        Wp(1);
        Wp(2, parent: 1);
        Wp(3, parent: 2);
        Wp(4);

        // OpenProject shows 1 where 2 is, not where 3 is.
        Assert.Equal([4, 1, 2, 3], Order(3, 4, 2));
    }

    [Fact]
    public void Work_packages_outside_the_view_come_last_on_their_level_and_stay_selected()
    {
        Wp(1);
        Wp(2);
        Wp(3, parent: 2);
        Wp(4, parent: 2);
        ImportPlan import = Import(2, 4);
        Assert.Equal([2, 4, 3, 1], import.Rows.Select(r => r.WorkPackage.Id));
        Assert.Equal([3, 1], import.Rows.Where(r => r.Notices.Contains(ImportNotice.NotInView)).Select(r => r.WorkPackage.Id));
        Assert.All(import.Rows, r => Assert.True(r.SelectedByDefault));
    }

    [Fact]
    public void Work_packages_of_other_projects_are_ignored()
    {
        Wp(1);
        Wp(2);
        Assert.Equal([2, 1], Order(99, 2, 98, 1));
    }

    [Fact]
    public void Without_a_view_nothing_changes()
    {
        Wp(2);
        Wp(1);
        ImportPlan import = Import(null);
        Assert.Equal([1, 2], import.Rows.Select(r => r.WorkPackage.Id));
        Assert.All(import.Rows, r => Assert.Empty(r.Notices));
    }

    [Fact]
    public void An_empty_view_contains_nothing()
    {
        Wp(1);
        Assert.Contains(ImportNotice.NotInView, Assert.Single(Import().Rows).Notices);
    }

    [Fact]
    public void Circular_parents_do_not_hang()
    {
        Wp(1, parent: 2);
        Wp(2, parent: 1);
        Assert.Empty(Order(1));
    }
}
