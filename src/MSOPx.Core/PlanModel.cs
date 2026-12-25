using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>The open plan, read by the Project adapter.</summary>
    public sealed class PlanSnapshot
    {
        public List<PlanTask> Tasks { get; } = new List<PlanTask>();
        public List<PlanLink> Links { get; } = new List<PlanLink>();

        /// <summary>Names of the people and machines.</summary>
        public Dictionary<Guid, string> Resources { get; } = new Dictionary<Guid, string>();

        /// <summary>Kept in the plan next to the tasks, see <see cref="LinkLedger"/>.</summary>
        public LinkLedger Ledger { get; set; } = new LinkLedger();

        /// <summary>Working minutes per day as set in the plan options.</summary>
        public int MinutesPerDay { get; set; } = 480;

        /// <summary>Null if the plan has none. Project uses the current date then.</summary>
        public DateTime? StatusDate { get; set; }

        /// <summary>False as long as Project calculates the actual costs itself.</summary>
        public bool CanWriteCosts { get; set; }

        /// <summary>Rates by resource. Only read for the earned value.</summary>
        public Dictionary<Guid, List<PlanRate>> Rates { get; } = new Dictionary<Guid, List<PlanRate>>();

        /// <summary>Zero if there is none.</summary>
        internal decimal RateOf(Guid resource, int table, DateTime day) =>
            Rates.TryGetValue(resource, out List<PlanRate>? rates)
                ? rates.Where(r => r.Table == table && r.From <= day).OrderByDescending(r => r.From).FirstOrDefault()?.PerHour ?? 0 : 0;
    }

    public sealed class PlanTask
    {
        public Guid Guid { get; set; }

        /// <summary>Set by <see cref="LinkNumbers.Restore"/>: the GUID before the plan was saved under another name.</summary>
        public Guid? FormerGuid { get; set; }

        /// <summary>Stays when the plan is saved under another name, but changes when the task is cut and pasted.</summary>
        public int UniqueId { get; set; }

        public Guid? ParentGuid { get; set; }
        public string Name { get; set; } = "";
        public bool IsSummary { get; set; }
        public bool IsMilestone { get; set; }
        public bool IsActive { get; set; } = true;
        public DateTime? Start { get; set; }
        public DateTime? Finish { get; set; }

        /// <summary>Working duration, the base for lags given in percent.</summary>
        public double DurationMinutes { get; set; }

        public int PercentComplete { get; set; }

        /// <summary>True if there is an actual start, which is possible at 0 % too.</summary>
        public bool HasStarted { get; set; }

        /// <summary>Planned work of all resources. Zero for a task without resources.</summary>
        public double WorkMinutes { get; set; }

        /// <summary>Content of the number field for spent time, null if no field is used.</summary>
        public double? SpentHours { get; set; }

        /// <summary>People and machines only, no material or cost resources. In the order of the plan.</summary>
        public List<PlanAssignment> Assignments { get; } = new List<PlanAssignment>();

        /// <summary>Text30 by default.</summary>
        public string? WorkPackageIdText { get; set; }

        /// <summary>Text28 by default, see <see cref="SyncState"/>.</summary>
        public string? SyncStateText { get; set; }

        /// <summary>Text29 by default.</summary>
        public string? StatusText { get; set; }

        /// <summary>Null unless read for the earned value.</summary>
        public PlanCosts? Costs { get; set; }
    }

    public sealed class PlanAssignment
    {
        public PlanAssignment(Guid resourceGuid, double workMinutes, int rateTable = 0)
        {
            ResourceGuid = resourceGuid;
            WorkMinutes = workMinutes;
            RateTable = rateTable;
        }

        public Guid ResourceGuid { get; }
        public double WorkMinutes { get; }

        /// <summary>See <see cref="PlanRate.Table"/>.</summary>
        public int RateTable { get; }
    }

    public enum LinkType
    {
        FinishToStart,
        StartToStart,
        FinishToFinish,
        StartToFinish,
    }

    public enum LagKind
    {
        /// <summary>Working minutes.</summary>
        Working,

        /// <summary>Elapsed minutes, 1440 per day.</summary>
        Elapsed,

        /// <summary>Percent of the predecessor's duration.</summary>
        Percent,
    }

    public sealed class PlanLink
    {
        public Guid PredecessorGuid { get; set; }
        public Guid SuccessorGuid { get; set; }
        public LinkType Type { get; set; }
        public LagKind LagKind { get; set; }

        /// <summary>Unit depends on <see cref="LagKind"/>.</summary>
        public double Lag { get; set; }

        /// <summary>The predecessor lives in another plan.</summary>
        public bool IsExternal { get; set; }
    }

    /// <summary>OpenProject type ids chosen in the connect dialog.</summary>
    public sealed class TypeMapping
    {
        public TypeMapping(int taskTypeId, int milestoneTypeId, int summaryTypeId)
        {
            TaskTypeId = taskTypeId;
            MilestoneTypeId = milestoneTypeId;
            SummaryTypeId = summaryTypeId;
        }

        public int TaskTypeId { get; }
        public int MilestoneTypeId { get; }
        public int SummaryTypeId { get; }
    }
}
