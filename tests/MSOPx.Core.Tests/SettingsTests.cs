using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 8: which fields are compared and who wins a conflict.</summary>
public class SettingsTests
{
    private readonly World _w = new();

    private SyncSettings Settings => _w.Options.Settings;

    private static readonly PlanField[] Leading =
        [PlanField.Name, PlanField.Type, PlanField.Outline, PlanField.Dates, PlanField.Effort, PlanField.Assignee];

    public static TheoryData<PlanField> LeadingFields => new(Leading);

    private static readonly Guid Resource = Guid.NewGuid();

    /// <summary>A linked task below a summary, with every field set.</summary>
    private PlanTask Linked()
    {
        _w.Options.Assignees[Resource] = 20;
        _w.Remote.Assignees = [new RemotePrincipal(20, "A", "users"), new RemotePrincipal(21, "B", "users")];
        _w.Remote.WorkPackages.Add(new RemoteWorkPackage { Id = 99, Subject = "Other parent", TypeId = World.SummaryType });
        PlanTask parent = _w.Summary("Parent"), task = _w.Task("Task", 4, 5, parent);
        task.WorkMinutes = 960;
        task.Assignments.Add(new PlanAssignment(Resource, 960));
        _w.Send();
        return task;
    }

    private static void ChangeInProject(PlanTask task, PlanField field)
    {
        switch (field)
        {
            case PlanField.Name: task.Name = "Project"; break;
            case PlanField.Type: (task.IsMilestone, task.Start) = (true, task.Finish); break;
            case PlanField.Outline: task.ParentGuid = null; break;
            case PlanField.Dates: task.Finish = World.Day(6).AddHours(17); break;
            case PlanField.Effort: task.WorkMinutes = 480; break;
            case PlanField.Assignee: task.Assignments.Clear(); break;
        }
    }

    private static void ChangeInOpenProject(RemoteWorkPackage wp, PlanField field)
    {
        wp.LockVersion++;
        switch (field)
        {
            case PlanField.Name: wp.Subject = "OpenProject"; break;
            case PlanField.Type: wp.TypeId = 9; break;
            case PlanField.Outline: wp.ParentId = 99; break;
            case PlanField.Dates: wp.DueDate = World.Day(8); break;
            case PlanField.Effort: wp.EstimatedHours = 40; break;
            case PlanField.Assignee: wp.AssigneeId = 21; break;
        }
    }

    private static object?[] Values(RemoteWorkPackage w) =>
        [w.Subject, w.TypeId, w.ParentId, w.StartDate, w.DueDate, w.ScheduleManually, w.EstimatedHours, w.AssigneeId];

    /// <summary>Without "Other parent", which has no task.</summary>
    private SyncItem[] TaskItems() => _w.Diff().Items.Where(i => i.TaskGuid != null).ToArray();

    private SyncWarning[] Kept() => _w.Diff().Warnings.Where(x => x.Code == WarningCode.KeptInOpenProject).ToArray();

    [Fact]
    public void Defaults_compare_everything_and_project_wins()
    {
        Assert.True(new SyncSettings().IsDefault);
        Assert.All(Enum.GetValues<PlanField>(), f => Assert.True(new SyncSettings().IsSynced(f)));
        Assert.Empty(new SyncSettings().OpenProjectWins);
        Assert.Equal("", new SyncSettings().ToString());
    }

    [Theory]
    [MemberData(nameof(LeadingFields))]
    public void Field_switched_off_keeps_its_value_in_openproject(PlanField field)
    {
        PlanTask task = Linked();
        Settings.Off.Add(field);
        Assert.False(_w.Diff().HasChanges);
        ChangeInProject(task, field);
        if (field != PlanField.Type)
        {
            // A milestone has a single date, so the dates change along with the type.
            Assert.False(_w.Diff().HasChanges);
        }

        ChangeInOpenProject(_w.Wp(task), field);
        object?[] before = Values(_w.Wp(task));
        if (field != PlanField.Name)
        {
            task.Name = "Other change";
            before[0] = "Other change";
        }

        if (field == PlanField.Type)
        {
            (task.IsMilestone, task.Start) = (false, World.Day(4).AddHours(8));
        }

        _w.Send();
        Assert.Equal(before, Values(_w.Wp(task)));
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(_w.Diff().StateUpdates);
        Assert.Empty(Kept());
    }

    [Theory]
    [MemberData(nameof(LeadingFields))]
    public void Switching_off_and_on_again_causes_no_false_conflict(PlanField field)
    {
        PlanTask task = Linked();
        Settings.Off.Add(field);
        PlanField other = field == PlanField.Name ? PlanField.Dates : PlanField.Name;
        ChangeInProject(task, other);
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
        _w.Send();
        Settings.Off.Clear();
        Assert.False(_w.Diff().HasChanges);
        ChangeInProject(task, field);
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
    }

    [Theory]
    [MemberData(nameof(LeadingFields))]
    public void Change_made_while_switched_off_is_a_conflict_afterwards(PlanField field)
    {
        PlanTask task = Linked();
        Settings.Off.Add(field);
        ChangeInOpenProject(_w.Wp(task), field);
        ChangeInProject(task, field == PlanField.Name ? PlanField.Dates : PlanField.Name);
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
        _w.Send();
        Settings.Off.Clear();
        Assert.Equal(SyncAction.Conflict, Assert.Single(TaskItems()).Action);
    }

    [Theory]
    [MemberData(nameof(LeadingFields))]
    public void OpenProject_wins_only_for_the_field_in_conflict(PlanField field)
    {
        PlanTask task = Linked();
        Settings.OpenProjectWins.Add(field);
        ChangeInOpenProject(_w.Wp(task), field);
        object?[] before = Values(_w.Wp(task));
        SyncPlan plan = _w.Diff();

        Assert.False(plan.HasChanges);
        Assert.Equal((task.Guid, field), (Assert.Single(Kept()).TaskGuid, Kept()[0].Field));

        PlanField other = field == PlanField.Name ? PlanField.Effort : PlanField.Name;
        ChangeInProject(task, other);
        SyncItem item = Assert.Single(TaskItems());
        Assert.Equal((SyncAction.Update, 1), (item.Action, item.Changes.Count));
        _w.Send();
        before[other == PlanField.Name ? 0 : 6] = other == PlanField.Name ? "Project" : 8m;
        Assert.Equal(before, Values(_w.Wp(task)));

        // Still kept after another send, until both sides agree.
        Assert.False(_w.Diff().HasChanges);
        Assert.Single(Kept());
        Settings.OpenProjectWins.Clear();
        Assert.Equal(SyncAction.Conflict, Assert.Single(TaskItems()).Action);
    }

    [Theory]
    [MemberData(nameof(LeadingFields))]
    public void Change_in_project_only_is_sent_whoever_wins_conflicts(PlanField field)
    {
        PlanTask task = Linked();
        Settings.OpenProjectWins.UnionWith(Leading);
        ChangeInProject(task, field);
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
        _w.Send();
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(_w.Diff().Warnings);
    }

    [Fact]
    public void Conflict_in_one_field_does_not_mark_another_as_changed()
    {
        PlanTask task = Linked();
        _w.Wp(task).Subject = task.Name = "Same on both sides";
        task.Finish = World.Day(6).AddHours(17);
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
    }

    [Fact]
    public void Automatic_scheduling_chosen_in_openproject_can_win()
    {
        PlanTask task = Linked();
        Settings.OpenProjectWins.Add(PlanField.Dates);
        _w.Wp(task).ScheduleManually = false;
        Assert.False(_w.Diff().HasChanges);
        task.Name = "Renamed";
        _w.Send();
        Assert.False(_w.Wp(task).ScheduleManually);
    }

    [Fact]
    public void New_work_packages_get_name_type_and_parent_even_if_switched_off()
    {
        Settings.Off.UnionWith([PlanField.Name, PlanField.Type, PlanField.Outline]);
        PlanTask task = Linked();
        Assert.Equal(("Task", World.TaskType), (_w.Wp(task).Subject, _w.Wp(task).TypeId));
        Assert.NotNull(_w.Wp(task).ParentId);
        Assert.False(_w.Diff().HasChanges);
    }

    [Fact]
    public void New_work_packages_get_no_dates_effort_or_assignee_if_switched_off()
    {
        Settings.Off.UnionWith([PlanField.Dates, PlanField.Effort, PlanField.Assignee]);
        PlanTask task = Linked();
        RemoteWorkPackage wp = _w.Wp(task);
        Assert.Equal((null, null, null, null), (wp.StartDate, wp.DueDate, wp.EstimatedHours, wp.AssigneeId));
        Assert.False(_w.Diff().HasChanges);
        Assert.Empty(_w.Diff().Warnings);
        Settings.Off.Clear();
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
        _w.Send();
        Assert.Equal((World.Day(4), World.Day(5), 16m, 20), (wp.StartDate, wp.DueDate, wp.EstimatedHours, wp.AssigneeId));
    }

    [Theory]
    [InlineData(PlanField.Relations)]
    [InlineData(PlanField.Dates)]
    public void Relations_need_to_be_on_and_need_dates(PlanField off)
    {
        // A relation moves its successor in OpenProject, and without dates nothing would put it back.
        PlanTask a = _w.Task("A", 4, 5), b = _w.Task("B", 6, 7);
        _w.Link(a, b);
        _w.Link(a, b, type: LinkType.StartToStart);
        Settings.Off.Add(off);
        Assert.False(Settings.IsSynced(PlanField.Relations));
        SyncPlan plan = _w.Send();
        Assert.Empty(plan.Relations);
        Assert.Empty(plan.Warnings);
        Assert.Equal(off == PlanField.Dates, Settings.RelationsLackDates);
    }

    [Fact]
    public void Successor_with_kept_dates_goes_back_to_the_dates_of_openproject()
    {
        PlanTask a = _w.Task("A", 4, 5), b = _w.Task("B", 6, 7);
        _w.Send();
        Settings.OpenProjectWins.Add(PlanField.Dates);
        _w.Wp(b).DueDate = World.Day(11);
        _w.Link(a, b);
        _w.Send();
        Assert.Equal((World.Day(6), World.Day(11), true), (_w.Wp(b).StartDate, _w.Wp(b).DueDate, _w.Wp(b).ScheduleManually));
    }

    [Theory]
    [InlineData(PlanField.Progress, 0, "New")]
    [InlineData(PlanField.Status, 40, null)]
    public void Fields_led_by_openproject_can_be_switched_off(PlanField off, int percent, string? status)
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        (_w.Wp(task).PercentageDone, _w.Wp(task).StatusName) = (40, "New");
        Settings.Off.Add(off);
        PullItem item = Assert.Single(PullDiff.Compute(_w.Plan, _w.Remote, Settings));
        Assert.Equal((percent, status), (item.NewPercent, item.NewStatus));
        Settings.Off.UnionWith([PlanField.Progress, PlanField.Status]);
        Assert.Empty(PullDiff.Compute(_w.Plan, _w.Remote, Settings));
    }

    [Fact]
    public void Progress_switched_off_is_not_sent_as_a_starting_value()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        (task.WorkMinutes, task.PercentComplete) = (480, 30);
        Settings.Off.Add(PlanField.Progress);
        Assert.Null(_w.Diff().Desired[task.Guid].InitialPercentageDone);
    }

    [Fact]
    public void Milestone_in_project_keeps_the_type_chosen_in_openproject_with_matching_dates()
    {
        PlanTask task = _w.Task("Task", 4, 5);
        _w.Send();
        Settings.Off.Add(PlanField.Type);
        (_w.Wp(task).TypeId, _w.Wp(task).IsMilestone) = (World.MilestoneType, true);
        (_w.Wp(task).StartDate, _w.Wp(task).DueDate) = (World.Day(5), World.Day(5));
        DesiredWorkPackage desired = _w.Diff().Desired[task.Guid];

        Assert.True(desired.IsMilestone);
        Assert.Equal(World.Day(5), desired.StartDate);
        Assert.False(_w.Diff().HasChanges);
    }

    [Theory]
    [MemberData(nameof(LeadingFields))]
    public void State_of_an_older_version_works_with_switched_off_fields(PlanField field)
    {
        PlanTask task = Linked();
        task.SyncStateText = _w.OldState(task);
        Assert.Empty(TaskItems());
        Assert.Empty(_w.Diff().StateUpdates);
        Settings.Off.Add(field);
        ChangeInProject(task, field == PlanField.Name ? PlanField.Effort : PlanField.Name);
        _w.Send();
        Assert.StartsWith("v3|", task.SyncStateText);
        Settings.Off.Clear();
        ChangeInProject(task, field);
        Assert.Equal(SyncAction.Update, Assert.Single(TaskItems()).Action);
    }

    [Fact]
    public void Settings_round_trip_as_text()
    {
        var settings = new SyncSettings { Off = { PlanField.Status, PlanField.Dates }, OpenProjectWins = { PlanField.Name } };
        Assert.Equal("1;Off=Dates,Status;OpenProject=Name", settings.ToString());
        Assert.True(SyncSettings.TryParse(settings.ToString(), out SyncSettings parsed));
        Assert.True(parsed.Off.SetEquals(settings.Off));
        Assert.True(parsed.OpenProjectWins.SetEquals(settings.OpenProjectWins));
        var all = new SyncSettings();
        all.Off.UnionWith(Enum.GetValues<PlanField>());
        all.OpenProjectWins.UnionWith(Enum.GetValues<PlanField>());
        Assert.True(all.ToString().Length <= 255);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void Missing_settings_are_the_defaults(string? text)
    {
        Assert.True(SyncSettings.TryParse(text, out SyncSettings settings));
        Assert.True(settings.IsDefault);
    }

    [Theory]
    [InlineData("2;Off=;OpenProject=")]
    [InlineData("1;Off=Colour;OpenProject=")]
    [InlineData("1;Off=3;OpenProject=")]
    [InlineData("1;Off=Name")]
    [InlineData("nonsense")]
    public void Settings_of_a_newer_version_are_refused_instead_of_ignored(string text) =>
        Assert.False(SyncSettings.TryParse(text, out _));
}
