using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>
    /// Everything a send would do. Execute in this order: <see cref="Items"/>, <see cref="Relations"/>,
    /// <see cref="SuccessorsToRestore"/>, then store a new <see cref="SyncState"/> for each written task
    /// and for <see cref="StateUpdates"/>.
    /// </summary>
    public sealed class SyncPlan
    {
        internal readonly List<SyncItem> ItemList = new List<SyncItem>();
        internal readonly List<RelationItem> RelationList = new List<RelationItem>();
        internal readonly List<Guid> RestoreList = new List<Guid>();
        internal readonly List<Guid> StateUpdateList = new List<Guid>();
        internal readonly List<SyncWarning> WarningList = new List<SyncWarning>();
        internal readonly Dictionary<Guid, DesiredWorkPackage> DesiredMap = new Dictionary<Guid, DesiredWorkPackage>();
        internal readonly Dictionary<Guid, int> LinkMap = new Dictionary<Guid, int>();

        /// <summary>Parents come before their children.</summary>
        public IReadOnlyList<SyncItem> Items => ItemList;

        public IReadOnlyList<RelationItem> Relations => RelationList;

        /// <summary>
        /// OpenProject moves successors when a "follows" relation is created. Write the desired dates of
        /// these tasks again afterwards if they differ.
        /// </summary>
        public IReadOnlyList<Guid> SuccessorsToRestore => RestoreList;

        /// <summary>Tasks that match OpenProject but whose stored id or state is missing or outdated.</summary>
        public IReadOnlyList<Guid> StateUpdates => StateUpdateList;

        public IReadOnlyList<SyncWarning> Warnings => WarningList;

        /// <summary>Target values for every task that takes part in the sync.</summary>
        public IReadOnlyDictionary<Guid, DesiredWorkPackage> Desired => DesiredMap;

        /// <summary>Tasks with an existing work package.</summary>
        public IReadOnlyDictionary<Guid, int> LinkedIds => LinkMap;

        /// <summary>True if sending would write to OpenProject.</summary>
        public bool HasChanges => RelationList.Count > 0 || ItemList.Any(i => i.WritesToOpenProject);
    }

    public enum SyncAction
    {
        Create,
        Update,

        /// <summary>Like <see cref="Update"/>, but a leading field was also changed in OpenProject.</summary>
        Conflict,

        /// <summary>The linked work package is gone. The user decides: create again or unlink.</summary>
        RemoteMissing,

        /// <summary>The task is gone from the plan. Reported only.</summary>
        Orphan,
    }

    public sealed class SyncItem
    {
        internal SyncItem(SyncAction action, Guid? taskGuid, int? workPackageId, int? lockVersion, string subject,
            IReadOnlyList<FieldChange> changes)
        {
            Action = action;
            TaskGuid = taskGuid;
            WorkPackageId = workPackageId;
            LockVersion = lockVersion;
            Subject = subject;
            Changes = changes;
        }

        public SyncAction Action { get; }

        /// <summary>Null for orphans.</summary>
        public Guid? TaskGuid { get; }

        public int? WorkPackageId { get; }

        /// <summary>The version the comparison is based on. Send it with the update.</summary>
        public int? LockVersion { get; }

        public string Subject { get; }
        public IReadOnlyList<FieldChange> Changes { get; }

        public bool WritesToOpenProject =>
            Action == SyncAction.Create || Action == SyncAction.Update || Action == SyncAction.Conflict;

        /// <summary>Marks the work package as linked without changing its content, as needed after an import.</summary>
        public bool IsLinkOnly => Action == SyncAction.Update && Changes.All(c => c.Field == SyncField.MspGuid
            || c.Field == SyncField.ScheduleManually || c.Field == SyncField.IgnoreNonWorkingDays);
    }

    public enum SyncField
    {
        Subject,
        Type,
        Parent,
        StartDate,
        DueDate,
        ScheduleManually,
        IgnoreNonWorkingDays,

        /// <summary>The work package does not carry the GUID of its task, for example after an import.</summary>
        MspGuid,

        /// <summary>Hours.</summary>
        EstimatedTime,

        /// <summary>Only as a starting value together with the first effort.</summary>
        PercentageDone,

        Assignee,
    }

    /// <summary>One line of the preview. Values are culture-neutral.</summary>
    public sealed class FieldChange
    {
        internal FieldChange(SyncField field, string? oldValue, string? newValue)
        {
            Field = field;
            OldValue = oldValue;
            NewValue = newValue;
        }

        public SyncField Field { get; }
        public string? OldValue { get; }

        /// <summary>Null for a parent that does not exist in OpenProject yet.</summary>
        public string? NewValue { get; }
    }

    public sealed class DesiredWorkPackage
    {
        public string Subject { get; internal set; } = "";
        public int TypeId { get; internal set; }
        public bool IsSummary { get; internal set; }
        public bool IsMilestone { get; internal set; }

        /// <summary>The parent if it already exists in OpenProject.</summary>
        public int? ParentId { get; internal set; }

        /// <summary>Set instead of <see cref="ParentId"/> if the parent has yet to be created.</summary>
        public Guid? ParentTaskGuid { get; internal set; }

        /// <summary>Always null for summaries. Equal to <see cref="DueDate"/> for milestones.</summary>
        public DateTime? StartDate { get; internal set; }

        public DateTime? DueDate { get; internal set; }

        /// <summary>
        /// Create everything with true. For summaries OpenProject switches to false with the first child,
        /// so do not send the field again.
        /// </summary>
        public bool ScheduleManually { get; internal set; } = true;

        /// <summary>False if dates and scheduling must be left out because OpenProject keeps its own.</summary>
        public bool SendsSchedule { get; internal set; } = true;

        /// <summary>Parts of the <see cref="SyncState"/> that stay as they are, because the field was not sent.</summary>
        internal Dictionary<PlanField, string> Carried { get; } = new Dictionary<PlanField, string>();

        public bool IgnoreNonWorkingDays { get; internal set; }

        /// <summary>Planned effort. Null leaves it as it is, unless <see cref="ClearsEffort"/> is set.</summary>
        public decimal? EstimatedHours { get; internal set; }

        /// <summary>The effort was sent earlier and is gone from the plan.</summary>
        public bool ClearsEffort { get; internal set; }

        /// <summary>
        /// Progress is led by OpenProject. But a work package with an effort needs one, and OpenProject would
        /// set 0 %. So the first effort brings the value from the plan along.
        /// </summary>
        public int? InitialPercentageDone { get; internal set; }

        /// <summary>Null leaves the assignee as it is, unless <see cref="ClearsAssignee"/> is set.</summary>
        public RemotePrincipal? Assignee { get; internal set; }

        /// <summary>The assignee was sent earlier and the task has no resource any more.</summary>
        public bool ClearsAssignee { get; internal set; }
    }

    public enum RelationAction
    {
        Create,
        Update,
    }

    public sealed class RelationItem
    {
        internal RelationItem(RelationAction action, int? relationId, Guid successorGuid, Guid predecessorGuid,
            string type, int lag)
        {
            Action = action;
            RelationId = relationId;
            SuccessorGuid = successorGuid;
            PredecessorGuid = predecessorGuid;
            Type = type;
            Lag = lag;
        }

        public RelationAction Action { get; }
        public int? RelationId { get; }

        /// <summary>The "from" side.</summary>
        public Guid SuccessorGuid { get; }

        /// <summary>The "to" side.</summary>
        public Guid PredecessorGuid { get; }

        public string Type { get; }

        /// <summary>Working days.</summary>
        public int Lag { get; }
    }

    public enum WarningCode
    {
        SubjectTruncated,
        EmptyName,
        InactiveTask,

        /// <summary>The stored id could not be verified by GUID and was ignored.</summary>
        LinkNotTrusted,

        /// <summary>Another work package carries the same GUID, probably a copy made in OpenProject.</summary>
        DuplicateMspGuid,

        LagRounded,
        LagNotConvertible,
        LinkTypeNotSupported,
        ExternalPredecessor,
        LinkEndpointNotSynced,
        LinkToAncestor,

        /// <summary>A different relation between the two work packages already exists.</summary>
        RelationBlocked,

        /// <summary>A relation created by MSOPx no longer has a link in the plan.</summary>
        StaleRelation,

        /// <summary>OpenProject has room for one assignee. The resource with the most work was chosen.</summary>
        SeveralResources,

        /// <summary>No user is mapped to the resource. The assignee stays as it is.</summary>
        ResourceNotMapped,

        /// <summary>The mapped user cannot be assigned in this project. The assignee stays as it is.</summary>
        AssigneeNotAvailable,

        /// <summary>Changed in OpenProject, and by the settings OpenProject wins. See <see cref="SyncWarning.Field"/>.</summary>
        KeptInOpenProject,

        /// <summary>Another plan has claimed the work package since the last sync. Sending takes it back.</summary>
        LinkTakenOver,
    }

    /// <summary>The user interface turns the code into a localized text.</summary>
    public sealed class SyncWarning
    {
        internal SyncWarning(WarningCode code, Guid? taskGuid, int? workPackageId = null, PlanField? field = null)
        {
            Field = field;
            Code = code;
            TaskGuid = taskGuid;
            WorkPackageId = workPackageId;
        }

        public WarningCode Code { get; }

        /// <summary>For links this is the successor.</summary>
        public Guid? TaskGuid { get; }

        public int? WorkPackageId { get; }
        public PlanField? Field { get; }
    }
}
