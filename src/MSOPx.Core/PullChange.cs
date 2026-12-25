using System;

namespace MSOPx.Core
{
    /// <summary>Why a change made in OpenProject can only be reported.</summary>
    public enum PullObstacle
    {
        /// <summary>Project fixes the start of a task once it has begun.</summary>
        HasStarted,

        /// <summary>Project needs both dates.</summary>
        DatesMissing,

        /// <summary>A milestone on one side is a task on the other.</summary>
        MilestoneDiffers,

        SeveralResources,

        /// <summary>No resource of the plan is mapped to the person, or more than one.</summary>
        PersonNotMapped,

        /// <summary>A resource without work would turn the task into a milestone.</summary>
        EffortNeeded,

        /// <summary>Project can only move tasks to another parent by way of the clipboard.</summary>
        OutlineOfPlan,
    }

    /// <summary>
    /// A field led by Project that was changed in OpenProject since the last sync. The user decides
    /// whether the plan takes it over.
    /// </summary>
    public sealed class PullChange
    {
        internal PullChange(PlanTask task, RemoteWorkPackage workPackage, PlanField field, bool isConflict,
            PullObstacle? obstacle, Guid? newResource = null, bool addsEffort = false)
        {
            Task = task;
            WorkPackage = workPackage;
            Field = field;
            IsConflict = isConflict;
            Obstacle = obstacle;
            NewResource = newResource;
            AddsEffort = addsEffort;
        }

        public PlanTask Task { get; }
        public RemoteWorkPackage WorkPackage { get; }
        public PlanField Field { get; }

        /// <summary>The plan has another value than after the last sync, and taking over would lose it.</summary>
        public bool IsConflict { get; }

        /// <summary>Null if the change can be taken over.</summary>
        public PullObstacle? Obstacle { get; }

        public bool CanApply => Obstacle == null;

        /// <summary>The task has no effort, so Project will set one as soon as a resource is assigned.</summary>
        public bool AddsEffort { get; }

        /// <summary>Dates may push other tasks, so they are always the decision of the user.</summary>
        public bool SelectedByDefault => CanApply && !IsConflict && !AddsEffort && Field != PlanField.Dates;

        public string NewName => ImportRow.CleanName(WorkPackage.Subject);
        public DateTime? NewStart => WorkPackage.StartDate;

        /// <summary>The last day of work.</summary>
        public DateTime? NewFinish => WorkPackage.DueDate;

        /// <summary>Null if there is none any more.</summary>
        public decimal? NewHours => WorkPackage.EstimatedHours;

        /// <summary>Null if nobody is assigned any more, or if there is an <see cref="Obstacle"/>.</summary>
        public Guid? NewResource { get; }
    }

    /// <summary>A task that is moved along by the dates of others. Days only.</summary>
    public sealed class PlanMove
    {
        internal PlanMove(PlanTask before, PlanTask after)
        {
            Name = after.Name;
            (OldStart, OldFinish) = SyncDiff.DaysOf(before);
            (NewStart, NewFinish) = SyncDiff.DaysOf(after);
        }

        public string Name { get; }
        public DateTime? OldStart { get; }
        public DateTime? OldFinish { get; }
        public DateTime? NewStart { get; }
        public DateTime? NewFinish { get; }
    }
}
