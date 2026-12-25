using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>Hours somebody booked on a work package on one day.</summary>
    public sealed class TimeEntry
    {
        public TimeEntry(int workPackageId, int userId, DateTime day, double hours)
        {
            WorkPackageId = workPackageId;
            UserId = userId;
            Day = day.Date;
            Hours = hours;
        }

        public int WorkPackageId { get; }
        public int UserId { get; }
        public DateTime Day { get; }

        /// <summary>Not rounded, so that sums match those of OpenProject.</summary>
        public double Hours { get; }
    }

    /// <summary>The hourly rate of a resource from a day on.</summary>
    public sealed class PlanRate
    {
        public PlanRate(int table, DateTime from, decimal perHour)
        {
            Table = table;
            From = from;
            PerHour = perHour;
        }

        /// <summary>Project has the tables A to E, here 0 to 4. Assignments choose one of them.</summary>
        public int Table { get; }

        public DateTime From { get; }
        public decimal PerHour { get; }

        /// <summary>
        /// Project returns rates as text in the format of Windows, for example "50,00 €/Std.", and always per hour.
        /// Null if it is not a number.
        /// </summary>
        public static decimal? Parse(string? text, string? currencySymbol, IFormatProvider format)
        {
            // The symbol may contain a dot.
            string number = string.IsNullOrEmpty(currencySymbol) ? text ?? "" : (text ?? "").Replace(currencySymbol, "");
            int unit = number.LastIndexOf('/');
            number = (unit < 0 ? number : number.Substring(0, unit)).Trim();
            return decimal.TryParse(number, NumberStyles.Number, format, out decimal rate) ? rate : (decimal?)null;
        }
    }

    /// <summary>What Project knows about the costs of a task.</summary>
    public sealed class PlanCosts
    {
        public decimal Actual { get; set; }

        /// <summary>The part of <see cref="Actual"/> that counts up to the status date (ACWP).</summary>
        public decimal Performed { get; set; }

        public bool HasBaseline { get; set; }
        public decimal Baseline { get; set; }

        /// <summary>BCWP.</summary>
        public decimal Earned { get; set; }

        public int PhysicalPercent { get; set; }

        /// <summary>False if the earned value follows "% complete".</summary>
        public bool UsesPhysicalPercent { get; set; }

        /// <summary>Fixed costs, material or cost resources. They are part of the actual costs too.</summary>
        public bool HasOtherCosts { get; set; }
    }

    /// <summary>Costs of one resource on one day.</summary>
    public sealed class DayCost
    {
        internal DayCost(DateTime day, Guid resource, decimal cost)
        {
            Day = day;
            Resource = resource;
            Cost = cost;
        }

        public DateTime Day { get; }
        public Guid Resource { get; }
        public decimal Cost { get; }
    }

    /// <summary>Why the actual costs of a task stay as they are although time is booked.</summary>
    public enum CostObstacle
    {
        /// <summary>Project does not allow actual costs at summaries.</summary>
        Summary,

        /// <summary>The booked time is higher than the entries the user may see.</summary>
        EntriesMissing,

        OtherCosts,
        PersonNotMapped,

        /// <summary>Several resources with different rates stand for the same person.</summary>
        PersonAmbiguous,

        RateMissing,
    }

    /// <summary>Values the booked time with the rates of the plan.</summary>
    internal sealed class ActualCosts
    {
        private readonly PlanSnapshot _plan;
        private readonly SyncOptions _options;
        private readonly DateTime _until;
        private readonly ILookup<int, TimeEntry> _entries;
        private readonly ILookup<int, RemoteWorkPackage> _children;

        public ActualCosts(PlanSnapshot plan, RemoteSnapshot remote, SyncOptions options, DateTime today)
        {
            _plan = plan;
            _options = options;
            _until = (plan.StatusDate ?? today).Date;
            _entries = (remote.TimeEntries ?? new List<TimeEntry>()).ToLookup(e => e.WorkPackageId);
            _children = remote.WorkPackages.Where(w => w.ParentId != null).ToLookup(w => w.ParentId!.Value);
        }

        /// <summary>The costs up to the status date. Null together with an obstacle, or if there is nothing to say.</summary>
        public IReadOnlyList<DayCost>? For(PlanTask task, RemoteWorkPackage wp, out CostObstacle? obstacle, out double hours)
        {
            obstacle = null;
            hours = 0;
            if (task.Costs == null || !_plan.CanWriteCosts || wp.SpentHours == null)
            {
                return null;
            }

            List<TimeEntry> entries = _entries[wp.Id].Where(e => e.Day <= _until).ToList();
            hours = entries.Sum(e => e.Hours);
            if (task.IsSummary)
            {
                obstacle = hours > 0 ? CostObstacle.Summary : (CostObstacle?)null;
                return null;
            }

            double hidden = (double)wp.SpentHours.Value - HoursBelow(wp);
            if (hidden > 0.02)
            {
                hours = hidden;
                obstacle = CostObstacle.EntriesMissing;
                return null;
            }

            if (task.Costs.HasOtherCosts)
            {
                obstacle = hours > 0 ? CostObstacle.OtherCosts : (CostObstacle?)null;
                return null;
            }

            var costs = new List<DayCost>();
            double open = 0;
            foreach (TimeEntry entry in entries)
            {
                CostObstacle? reason = Find(task, entry, out Guid resource, out decimal rate);
                if (reason == null)
                {
                    costs.Add(new DayCost(entry.Day, resource, (decimal)entry.Hours * rate));
                }
                else
                {
                    obstacle = obstacle ?? reason;
                    open += entry.Hours;
                }
            }

            if (obstacle != null)
            {
                hours = open;
                return null;
            }

            return costs.GroupBy(c => (c.Day, c.Resource)).OrderBy(g => g.Key.Day).Select(g => new DayCost(g.Key.Day, g.Key.Resource,
                Math.Round(g.Sum(c => c.Cost), 2, MidpointRounding.AwayFromZero))).ToList();
        }

        /// <summary>OpenProject includes the children in the booked time.</summary>
        private double HoursBelow(RemoteWorkPackage wp) =>
            _entries[wp.Id].Sum(e => e.Hours) + _children[wp.Id].Sum(HoursBelow);

        private CostObstacle? Find(PlanTask task, TimeEntry entry, out Guid resource, out decimal rate)
        {
            resource = Guid.Empty;
            rate = 0;
            List<Guid> resources = _options.Assignees.Where(p => p.Value == entry.UserId && _plan.Resources.ContainsKey(p.Key))
                .Select(p => p.Key).ToList();
            if (resources.Count == 0)
            {
                return CostObstacle.PersonNotMapped;
            }

            List<Guid> assigned = resources.Where(r => task.Assignments.Any(a => a.ResourceGuid == r)).ToList();
            List<Guid> candidates = assigned.Count > 0 ? assigned : resources;
            List<decimal> rates = candidates.Select(r => _plan.RateOf(r, TableOf(task, r), entry.Day)).Distinct().ToList();
            if (rates.Count > 1)
            {
                return CostObstacle.PersonAmbiguous;
            }

            resource = candidates[0];
            rate = rates[0];
            return rate > 0 ? (CostObstacle?)null : CostObstacle.RateMissing;
        }

        private static int TableOf(PlanTask task, Guid resource) =>
            task.Assignments.FirstOrDefault(a => a.ResourceGuid == resource)?.RateTable ?? 0;
    }

    /// <summary>What the earned value tables of Project still need.</summary>
    public enum EarnedValueIssue
    {
        /// <summary>Project calculates the actual costs from the progress and does not accept others.</summary>
        CostsCalculated,

        TimeNotVisible,
        NoBaseline,

        /// <summary>In the baseline, but without costs: work or rates were missing.</summary>
        NoBaselineCost,

        /// <summary>Counts resources with a person.</summary>
        RateMissing,

        NoStatusDate,

        /// <summary>The progress is always the current one.</summary>
        StatusDatePast,
    }

    public static class EarnedValueCheck
    {
        /// <summary>The issues with the number of tasks or resources concerned.</summary>
        public static IReadOnlyList<KeyValuePair<EarnedValueIssue, int>> Compute(PlanSnapshot plan, RemoteSnapshot remote,
            SyncOptions options, DateTime? today = null)
        {
            DateTime now = (today ?? DateTime.Today).Date;
            var linker = new TaskLinker(plan, remote);
            List<PlanTask> tasks = plan.Tasks.Where(t => SyncDiff.IsSynced(t) && !t.IsSummary && !t.IsMilestone).ToList();
            var issues = new List<KeyValuePair<EarnedValueIssue, int>>();
            void Add(EarnedValueIssue issue, int count)
            {
                if (count > 0)
                {
                    issues.Add(new KeyValuePair<EarnedValueIssue, int>(issue, count));
                }
            }

            Add(EarnedValueIssue.CostsCalculated, plan.CanWriteCosts ? 0 : 1);
            Add(EarnedValueIssue.TimeNotVisible,
                tasks.Count(t => linker.Linked.TryGetValue(t.Guid, out RemoteWorkPackage? wp) && wp.SpentHours == null));
            Add(EarnedValueIssue.NoBaseline, tasks.Count(t => t.Costs?.HasBaseline == false));
            Add(EarnedValueIssue.NoBaselineCost, tasks.Count(t => t.Costs?.HasBaseline == true && t.Costs.Baseline <= 0));
            Add(EarnedValueIssue.RateMissing, options.Assignees.Keys.Count(r => plan.Resources.ContainsKey(r)
                && plan.RateOf(r, 0, plan.StatusDate ?? now) <= 0));
            Add(EarnedValueIssue.NoStatusDate, plan.StatusDate == null ? 1 : 0);
            Add(EarnedValueIssue.StatusDatePast, plan.StatusDate?.Date < now ? 1 : 0);
            return issues;
        }
    }
}
