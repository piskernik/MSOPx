using System.Security.Cryptography;
using System.Text;
using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>
/// A plan plus a simulated OpenProject. <see cref="Send"/> imitates the server behaviour
/// measured against OpenProject 17.1.0 in phase 0.
/// </summary>
internal sealed class World
{
    public const int TaskType = 1, MilestoneType = 2, SummaryType = 3;

    private int _nextId = 100;
    private int _nextRelationId = 1;

    public PlanSnapshot Plan { get; } = new();
    public RemoteSnapshot Remote { get; } = new();
    public TypeMapping Types { get; } = new(TaskType, MilestoneType, SummaryType);

    /// <summary>January 2027: the 4th is a Monday, the 9th and 10th are a weekend.</summary>
    public static DateTime Day(int day) => new(2027, 1, day);

    public PlanTask Task(string name, int start, int finish, PlanTask? parent = null) => Add(new PlanTask
    {
        Name = name,
        Start = Day(start).AddHours(8),
        Finish = Day(finish).AddHours(17),
        DurationMinutes = (finish - start + 1) * 480,
    }, parent);

    public PlanTask Milestone(string name, int day, PlanTask? parent = null) => Add(new PlanTask
    {
        Name = name,
        IsMilestone = true,
        Start = Day(day).AddHours(17),
        Finish = Day(day).AddHours(17),
    }, parent);

    public PlanTask Summary(string name, PlanTask? parent = null) => Add(new PlanTask
    {
        Name = name,
        IsSummary = true,
        Start = Day(4),
        Finish = Day(29),
    }, parent);

    public PlanLink Link(PlanTask predecessor, PlanTask successor, double lag = 0,
        LagKind kind = LagKind.Working, LinkType type = LinkType.FinishToStart)
    {
        var link = new PlanLink
        {
            PredecessorGuid = predecessor.Guid,
            SuccessorGuid = successor.Guid,
            Type = type,
            Lag = lag,
            LagKind = kind,
        };
        Plan.Links.Add(link);
        return link;
    }

    public SyncOptions Options { get; } = new();

    public SyncPlan Diff() => SyncDiff.Compute(Plan, Remote, Types, Options);

    /// <summary>The state as written by version 0.11, or up to 0.10 if neither effort nor assignee was sent.</summary>
    public string OldState(PlanTask task)
    {
        RemoteWorkPackage wp = Wp(task);
        string dates = task.IsSummary ? "summary" : $"{wp.StartDate:yyyy-MM-dd}/{wp.DueDate:yyyy-MM-dd}";
        string hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes($"{wp.TypeId}|{wp.ParentId}|{dates}|{wp.Subject}")));
        string common = $"|{SyncState.FormatGuid(task.Guid)}|{wp.LockVersion}|{hash}";
        SyncState.TryParse(task.SyncStateText, out SyncState? state);
        return state!.EstimatedHours == null && state.AssigneeId == null ? "v1" + common
            : FormattableString.Invariant($"v2{common}|{state.EstimatedHours}|{state.AssigneeId}");
    }

    public RemoteWorkPackage Wp(PlanTask task) =>
        Remote.WorkPackages.Single(w => w.Id.ToString() == task.WorkPackageIdText);

    public RemoteRelation Relate(RemoteWorkPackage from, RemoteWorkPackage to, string type, int lag, string? description)
    {
        var relation = new RemoteRelation
        {
            Id = _nextRelationId++, FromId = from.Id, ToId = to.Id, Type = type, Lag = lag, Description = description,
        };
        Remote.Relations.Add(relation);
        return relation;
    }

    /// <summary>Executes the plan in the order fixed by E12.</summary>
    public SyncPlan Send()
    {
        SyncPlan plan = Diff();
        var ids = plan.LinkedIds.ToDictionary(p => p.Key, p => p.Value);
        var touched = new HashSet<Guid>(plan.StateUpdates);

        foreach (SyncItem item in plan.Items)
        {
            if (item.Action is not (SyncAction.Create or SyncAction.Update or SyncAction.Conflict))
            {
                continue;
            }

            Guid guid = item.TaskGuid!.Value;
            DesiredWorkPackage desired = plan.Desired[guid];
            int? parentId = desired.ParentTaskGuid is Guid p ? ids[p] : desired.ParentId;
            RemoteWorkPackage wp;
            if (item.Action == SyncAction.Create)
            {
                wp = new RemoteWorkPackage { Id = _nextId++, LockVersion = 0, MspGuid = SyncState.FormatGuid(guid) };
                Remote.WorkPackages.Add(wp);
                ids[guid] = wp.Id;
            }
            else
            {
                wp = ById(item.WorkPackageId!.Value);
                Assert.Equal(wp.LockVersion, item.LockVersion);
                wp.LockVersion++;
            }

            wp.MspGuid = SyncState.FormatGuid(guid);
            wp.Subject = desired.Subject;
            wp.TypeId = desired.TypeId;
            wp.IsMilestone = desired.IsMilestone;
            wp.ParentId = parentId;
            ApplySchedule(wp, desired);
            ApplyEffort(wp, desired);
            if (desired.Assignee != null || desired.ClearsAssignee)
            {
                wp.AssigneeId = desired.Assignee?.Id;
            }

            if (parentId is int parent && ById(parent).ScheduleManually)
            {
                ById(parent).ScheduleManually = false;
                ById(parent).LockVersion++;
            }

            touched.Add(guid);
        }

        foreach (RelationItem item in plan.Relations)
        {
            if (item.Action == RelationAction.Update)
            {
                RemoteRelation existing = Remote.Relations.Single(r => r.Id == item.RelationId);
                existing.Type = item.Type;
                existing.Lag = item.Lag;
                continue;
            }

            RemoteWorkPackage successor = ById(ids[item.SuccessorGuid]);
            Relate(successor, ById(ids[item.PredecessorGuid]), item.Type, item.Lag, RemoteRelation.OwnMarker);
            if (item.Type == RemoteRelation.Follows && !plan.Desired[item.SuccessorGuid].IsSummary)
            {
                // OpenProject switches the successor to automatic scheduling and moves it.
                successor.ScheduleManually = false;
                successor.StartDate = successor.StartDate?.AddDays(14);
                successor.DueDate = successor.DueDate?.AddDays(14);
                successor.LockVersion++;
            }
        }

        foreach (Guid guid in plan.SuccessorsToRestore)
        {
            RemoteWorkPackage wp = ById(ids[guid]);
            ApplySchedule(wp, plan.Desired[guid]);
            wp.LockVersion++;
            touched.Add(guid);
        }

        foreach (Guid guid in touched)
        {
            PlanTask task = Plan.Tasks.Single(t => t.Guid == guid);
            RemoteWorkPackage wp = ById(ids[guid]);
            task.WorkPackageIdText = wp.Id.ToString();
            Plan.Ledger.Add(wp.Id);
            task.SyncStateText = SyncState.For(task, wp, plan.Desired[guid]).ToString();
        }

        return plan;
    }

    /// <summary>With an effort OpenProject needs a progress. A changed effort keeps the work already done.</summary>
    private static void ApplyEffort(RemoteWorkPackage wp, DesiredWorkPackage desired)
    {
        if (desired.ClearsEffort)
        {
            wp.EstimatedHours = null;
        }
        else if (desired.EstimatedHours is decimal hours && hours != wp.EstimatedHours)
        {
            if (wp.EstimatedHours is decimal old && wp.PercentageDone is int percent)
            {
                wp.PercentageDone = (int)Math.Min(100, Math.Round(old * percent / hours));
            }

            wp.PercentageDone ??= desired.InitialPercentageDone ?? 0;
            wp.EstimatedHours = hours;
        }
    }

    private void ApplySchedule(RemoteWorkPackage wp, DesiredWorkPackage desired)
    {
        if (desired.IsSummary)
        {
            wp.ScheduleManually = !Remote.WorkPackages.Any(w => w.ParentId == wp.Id);
            return;
        }

        if (!desired.SendsSchedule)
        {
            return;
        }

        wp.ScheduleManually = desired.ScheduleManually;
        wp.IgnoreNonWorkingDays = desired.IgnoreNonWorkingDays;
        wp.StartDate = Shift(desired.StartDate, desired.IgnoreNonWorkingDays);
        wp.DueDate = Shift(desired.DueDate, desired.IgnoreNonWorkingDays);
    }

    /// <summary>OpenProject silently moves non-working dates to the next working day.</summary>
    private DateTime? Shift(DateTime? date, bool ignoreNonWorkingDays)
    {
        while (date is DateTime d && !ignoreNonWorkingDays && !Remote.Calendar.IsWorkingDay(d))
        {
            date = d.AddDays(1);
        }

        return date;
    }

    private RemoteWorkPackage ById(int id) => Remote.WorkPackages.Single(w => w.Id == id);

    private PlanTask Add(PlanTask task, PlanTask? parent)
    {
        task.Guid = Guid.NewGuid();
        task.ParentGuid = parent?.Guid;
        Plan.Tasks.Add(task);
        return task;
    }
}
