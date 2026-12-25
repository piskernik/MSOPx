using System.Collections.Generic;
namespace MSOPx.Core.Tests;

/// <summary>E40 and E41: links without a GUID in OpenProject, and what happens to tasks and work packages without a partner.</summary>
public class LedgerTests
{
    private readonly World _w = new();

    private RemoteWorkPackage ByHand(int id, string? guid = null)
    {
        var wp = new RemoteWorkPackage { Id = id, Subject = "By hand", TypeId = 1, MspGuid = guid };
        _w.Remote.WorkPackages.Add(wp);
        return wp;
    }

    private static string OtherGuid() => SyncState.FormatGuid(Guid.NewGuid());

    [Theory]
    [InlineData(new[] { 5 }, "5")]
    [InlineData(new[] { 7, 5, 6, 9 }, "5-7,9")]
    [InlineData(new[] { 1, 2, 4, 5 }, "1-2,4-5")]
    [InlineData(new int[0], "")]
    public void Ids_are_stored_as_ranges(int[] ids, string expected)
    {
        var ledger = new LinkLedger();
        foreach (int id in ids)
        {
            ledger.Add(id);
        }

        Assert.Equal(expected, ledger.ToString());
        LinkLedger read = LinkLedger.Parse(expected);
        Assert.All(ids, id => Assert.True(read.Contains(id)));
        Assert.False(read.Contains(8));
        Assert.Equal(expected, read.ToString());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("x,-,3-,-4,9-8,5:zz,1-2000000000")]
    public void Nonsense_in_the_plan_is_ignored(string? text) => Assert.Equal("", LinkLedger.Parse(text).ToString());

    [Fact]
    public void Foreign_guid_seen_at_the_import_is_remembered()
    {
        RemoteWorkPackage old = ByHand(6, OtherGuid()), plain = ByHand(5);
        var ledger = new LinkLedger();
        ledger.Add(plain);
        ledger.Add(old);
        LinkLedger read = LinkLedger.Parse(ledger.ToString());

        Assert.True(read.Contains(5) && read.Contains(6));
        Assert.True(read.HasSeenGuidOf(old));
        old.MspGuid = OtherGuid();
        Assert.False(read.HasSeenGuidOf(old));
        Assert.False(read.HasSeenGuidOf(plain));
    }

    [Fact]
    public void Missing_guid_alone_is_no_change_but_goes_along_with_the_next_one()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).MspGuid = null;
        Assert.Empty(_w.Diff().Items);
        Assert.Empty(_w.Diff().StateUpdates);

        task.Name = "Renamed";
        SyncItem item = Assert.Single(_w.Diff().Items);

        Assert.Equal(SyncField.Subject, Assert.Single(item.Changes).Field);
        _w.Send();
        Assert.Equal(SyncState.FormatGuid(task.Guid), _w.Wp(task).MspGuid);
    }

    [Fact]
    public void Edited_on_both_sides_is_a_conflict_without_any_guid()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        RemoteWorkPackage wp = _w.Wp(task);
        wp.MspGuid = null;
        wp.Subject = "From OpenProject";
        wp.LockVersion++;
        task.Name = "From Project";

        Assert.Equal(SyncAction.Conflict, Assert.Single(_w.Diff().Items).Action);
    }

    [Fact]
    public void Deleted_in_project_is_recognised_without_a_guid()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).MspGuid = null;
        _w.Wp(task).Subject = "Changed meanwhile";
        _w.Plan.Tasks.Clear();

        SyncPlan plan = _w.Diff();

        Assert.Equal((SyncAction.DeletedInPlan, "Changed meanwhile"), (Assert.Single(plan.Items).Action, plan.Items[0].Subject));
        Assert.False(plan.HasChanges);
    }

    [Fact]
    public void Created_in_openproject_is_reported_as_new()
    {
        ByHand(42);

        SyncPlan plan = _w.Diff();

        Assert.Equal((SyncAction.NewInOpenProject, (int?)42), (Assert.Single(plan.Items).Action, plan.Items[0].WorkPackageId));
        Assert.False(plan.HasChanges);
    }

    [Fact]
    public void Unknown_work_package_with_a_guid_belongs_to_another_plan()
    {
        ByHand(42, OtherGuid());
        Assert.Equal(SyncAction.Orphan, Assert.Single(_w.Diff().Items).Action);
    }

    [Fact]
    public void Deleted_on_both_sides_leaves_nothing()
    {
        _w.Task("Task", 4, 5);
        _w.Send();
        _w.Plan.Tasks.Clear();
        _w.Remote.WorkPackages.Clear();
        Assert.Empty(_w.Diff().Items);
    }

    [Fact]
    public void Inactive_task_keeps_its_work_package()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).MspGuid = null;
        task.IsActive = false;
        Assert.Empty(_w.Diff().Items);
    }

    [Fact]
    public void Old_guid_known_from_the_import_is_no_other_plan_even_after_changes_in_openproject()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        _w.Wp(task).MspGuid = OtherGuid();
        _w.Plan.Ledger.Add(_w.Wp(task));
        _w.Wp(task).LockVersion++;
        task.Name = "Renamed";

        PreviewRow row = Assert.Single(Preview.Build(_w.Plan, _w.Diff()));

        Assert.True(row.SelectedByDefault);
        Assert.Empty(row.Warnings);
    }

    [Fact]
    public void Rows_outside_the_plan_come_last_and_new_ones_first()
    {
        PlanTask gone = _w.Task("Gone", 4, 5);
        _w.Send();
        _w.Plan.Tasks.Remove(gone);
        ByHand(7, OtherGuid());
        ByHand(8);
        _w.Task("A", 4, 5);

        IReadOnlyList<PreviewRow> rows = Preview.Build(_w.Plan, _w.Diff());

        Assert.Equal([SyncAction.Create, SyncAction.NewInOpenProject, SyncAction.DeletedInPlan, SyncAction.Orphan],
            rows.Select(r => r.Item!.Action));
        Assert.Equal([false, true, true, true], rows.Select(r => r.IsOutsidePlan));
    }

    [Fact]
    public void Pull_counts_new_work_packages()
    {
        _w.Task("Task", 4, 5);
        _w.Send();
        ByHand(42);
        ByHand(43, OtherGuid());
    }

    [Fact]
    public void Long_text_is_split_between_entries_and_nothing_is_lost()
    {
        var ledger = new LinkLedger();
        for (int id = 10001; id < 20000; id += 2)
        {
            ledger.Add(id);
        }

        IReadOnlyList<string> parts = LongText.Split(ledger.ToString(), 1000);

        Assert.True(parts.Count > 1);
        Assert.All(parts, part => Assert.InRange(part.Length, 1, 1000));
        Assert.Equal(ledger.ToString(), string.Join(",", parts));
        Assert.Equal(ledger.ToString(), LinkLedger.Parse(string.Join(",", parts)).ToString());
    }

    [Fact]
    public void Short_text_is_one_part() => Assert.Equal(new[] { "" }, LongText.Split("", 1000));
}
