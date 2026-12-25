using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>
/// "Save as" gives all tasks new GUIDs and keeps their unique ids. Cut and paste does the opposite.
/// Measured with Project 16.0.20729.
/// </summary>
public class SavedCopyTests
{
    private readonly World _w = new();
    private readonly PlanTask _a, _b;
    private LinkNumbers _numbers = new();

    public SavedCopyTests()
    {
        _a = _w.Task("A", 4, 5);
        _b = _w.Task("B", 6, 7);
        for (int i = 0; i < _w.Plan.Tasks.Count; i++)
        {
            _w.Plan.Tasks[i].UniqueId = i + 1;
        }

        _w.Send();
        _numbers.Restore(_w.Plan);
    }

    private void SaveAs()
    {
        _numbers = LinkNumbers.Parse(_numbers.ToString());
        foreach (PlanTask task in _w.Plan.Tasks)
        {
            task.Guid = Guid.NewGuid();
        }
    }

    private PlanTask Copy(PlanTask task, int uniqueId)
    {
        PlanTask copy = _w.Task(task.Name + " copy", 4, 5);
        (copy.UniqueId, copy.WorkPackageIdText, copy.SyncStateText) = (uniqueId, task.WorkPackageIdText, task.SyncStateText);
        return copy;
    }

    [Fact]
    public void Without_restoring_everything_would_be_created_twice()
    {
        SaveAs();
        Assert.Equal(2, _w.Diff().Items.Count(i => i.Action == SyncAction.Create));
    }

    [Fact]
    public void Links_survive_save_as()
    {
        SaveAs();
        Assert.True(_numbers.Restore(_w.Plan));
        Assert.False(_w.Diff().HasChanges);
        Assert.Equal(_a.UniqueId, _numbers.UniqueIdOf(WorkPackageLink.IdOf(_a)!.Value));
    }

    [Fact]
    public void Links_survive_repeated_save_as_and_sending_in_between()
    {
        SaveAs();
        _numbers.Restore(_w.Plan);
        _a.Name = "A2";
        SyncPlan sent = _w.Send();
        Assert.Equal(SyncAction.Update, Assert.Single(sent.Items).Action);
        Assert.Empty(sent.Warnings);
        SaveAs();
        SaveAs();
        _numbers.Restore(_w.Plan);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void Change_in_openproject_after_save_as_does_not_look_like_another_plan()
    {
        SaveAs();
        _numbers.Restore(_w.Plan);
        _w.Wp(_a).Subject = "Changed there";
        _w.Wp(_a).LockVersion++;
        SyncPlan sync = _w.Diff();
        Assert.Equal(SyncAction.Conflict, Assert.Single(sync.Items).Action);
        Assert.DoesNotContain(sync.Warnings, w => w.Code == WarningCode.LinkTakenOver);
    }

    [Fact]
    public void Copied_task_stays_new_after_save_as()
    {
        PlanTask copy = Copy(_a, 9);
        _numbers.Restore(_w.Plan);
        SaveAs();
        _numbers.Restore(_w.Plan);
        Assert.Equal(copy.Guid, Assert.Single(_w.Diff().Items).TaskGuid);
    }

    [Fact]
    public void Task_moved_by_cut_and_paste_before_save_as_keeps_its_link()
    {
        _a.UniqueId = 9;
        SaveAs();
        _numbers.Restore(_w.Plan);
        Assert.False(_w.Diff().HasChanges);
        Assert.Equal(9, _numbers.UniqueIdOf(_w.Wp(_a).Id));
    }

    [Fact]
    public void Tasks_pasted_into_another_plan_are_new()
    {
        SaveAs();
        _numbers = new LinkNumbers();
        Assert.False(_numbers.Restore(_w.Plan));
        Assert.Equal(2, _w.Diff().Items.Count(i => i.Action == SyncAction.Create));
    }

    [Fact]
    public void Copy_alone_is_no_sign_of_save_as()
    {
        PlanTask copy = Copy(_a, 9);
        _w.Plan.Tasks.Remove(_a);
        Assert.False(_numbers.Restore(_w.Plan));
        Assert.Contains(_w.Diff().Items, i => i.TaskGuid == copy.Guid && i.Action == SyncAction.Create);
    }

    [Fact]
    public void Older_plans_need_a_question()
    {
        Assert.False(LinkNumbers.LooksLikeSavedCopy(_w.Plan));
        SaveAs();
        Copy(_a, 9);
        Assert.True(LinkNumbers.LooksLikeSavedCopy(_w.Plan));

        _numbers = LinkNumbers.Assume(_w.Plan);
        Assert.True(_numbers.Restore(_w.Plan));
        Assert.Equal("A copy", Assert.Single(_w.Diff().Items).Changes.First(c => c.Field == SyncField.Subject).NewValue);
        Assert.False(LinkNumbers.LooksLikeSavedCopy(new World().Plan));
    }

    [Fact]
    public void Text_is_read_back_and_nonsense_is_left_out()
    {
        Assert.Equal("100=1,101=2", _numbers.ToString());
        Assert.Equal("7=3", LinkNumbers.Parse("-,x=1,7=3,8,9=,=4").ToString());
        Assert.Equal("", LinkNumbers.Parse(null).ToString());
    }

    [Theory]
    [InlineData("v1|{0}|3|ABC")]
    [InlineData("v2|{0}|3|ABC|8|5")]
    public void Older_states_are_restored_too(string state)
    {
        _a.SyncStateText = string.Format(state, SyncState.FormatGuid(_a.Guid));
        SaveAs();
        _numbers.Restore(_w.Plan);
        Assert.Equal(string.Format(state, SyncState.FormatGuid(_a.Guid)), _a.SyncStateText);
    }
}
