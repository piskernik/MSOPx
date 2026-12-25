using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using MSOPx.Core;

namespace MSOPx.OpenProject
{
    /// <summary>
    /// Access to one OpenProject instance. Failures throw <see cref="OpenProjectException"/>.
    /// There is no way to delete anything, on purpose.
    /// </summary>
    public interface IOpenProjectClient
    {
        Task<ServerInfo> TestConnectionAsync(CancellationToken cancellation = default);

        /// <summary>Active projects visible to the user.</summary>
        Task<IReadOnlyList<ProjectInfo>> GetProjectsAsync(CancellationToken cancellation = default);

        /// <summary>Types enabled in the project.</summary>
        Task<IReadOnlyList<TypeInfo>> GetTypesAsync(int projectId, CancellationToken cancellation = default);

        Task<IReadOnlyList<StatusInfo>> GetStatusesAsync(CancellationToken cancellation = default);

        /// <summary>Checks whether MSOPx can create work packages of this type. Writes nothing.</summary>
        Task<TypeCheck> CheckTypeAsync(int projectId, int typeId, CancellationToken cancellation = default);

        /// <summary>Users, groups and placeholders that can be assigned in the project.</summary>
        Task<IReadOnlyList<RemotePrincipal>> GetAssigneesAsync(int projectId, CancellationToken cancellation = default);

        /// <summary>Number of work packages by the id of the assignee, without the unassigned. A single request.</summary>
        Task<IReadOnlyDictionary<int, int>> CountByAssigneeAsync(int projectId, CancellationToken cancellation = default);

        /// <summary>Saved tables and Gantt charts of the project, ordered by name. Includes private ones of the user.</summary>
        Task<IReadOnlyList<ViewInfo>> GetViewsAsync(int projectId, CancellationToken cancellation = default);

        /// <summary>Ids of the work packages a view shows, in its order. Not nested, and with those of subprojects.</summary>
        Task<IReadOnlyList<int>> GetViewOrderAsync(int queryId, CancellationToken cancellation = default);

        /// <summary>Loads everything the diff needs except the assignees. Holidays are loaded for the given range only.</summary>
        /// <param name="progress">Called on any thread, once per page of work packages. They take most of the time.</param>
        Task<RemoteSnapshot> LoadAsync(ProjectRef project, DateTime from, DateTime to,
            CancellationToken cancellation = default, IProgress<LoadProgress>? progress = null);

        /// <summary>All time booked in the project, as far as the user may see it. Running entries are left out.</summary>
        Task<IReadOnlyList<TimeEntry>> GetTimeEntriesAsync(ProjectRef project, CancellationToken cancellation = default,
            IProgress<LoadProgress>? progress = null);

        Task<RemoteWorkPackage> GetWorkPackageAsync(ProjectRef project, int id, CancellationToken cancellation = default);

        /// <summary>Call before every create so that an interrupted run leaves no duplicates.</summary>
        Task<IReadOnlyList<RemoteWorkPackage>> FindByTaskGuidAsync(ProjectRef project, Guid taskGuid,
            CancellationToken cancellation = default);

        /// <param name="parentId">Id of the parent, resolved by the caller if it was created in the same run.</param>
        Task<WriteResult> CreateWorkPackageAsync(ProjectRef project, Guid taskGuid, DesiredWorkPackage desired,
            int? parentId, CancellationToken cancellation = default);

        Task<WriteResult> UpdateWorkPackageAsync(ProjectRef project, int id, int lockVersion, Guid taskGuid,
            DesiredWorkPackage desired, int? parentId, CancellationToken cancellation = default);

        /// <summary>Creates a relation marked as created by MSOPx.</summary>
        Task<RemoteRelation> CreateRelationAsync(int fromId, int toId, string type, int lag,
            CancellationToken cancellation = default);

        Task<RemoteRelation> UpdateRelationAsync(int id, string type, int lag, CancellationToken cancellation = default);
    }

    /// <summary>How many work packages have been loaded.</summary>
    public sealed class LoadProgress
    {
        internal LoadProgress(int done, int total)
        {
            Done = done;
            Total = total;
        }

        public int Done { get; }
        public int Total { get; }
    }

    public sealed class ServerInfo
    {
        internal ServerInfo(string instanceName, string? version, string userName)
        {
            InstanceName = instanceName;
            Version = version;
            UserName = userName;
        }

        public string InstanceName { get; }

        /// <summary>OpenProject tells the version to administrators only, otherwise null.</summary>
        public string? Version { get; }

        public string UserName { get; }
    }

    public sealed class ProjectInfo
    {
        internal ProjectInfo(int id, string identifier, string name)
        {
            Id = id;
            Identifier = identifier;
            Name = name;
        }

        public int Id { get; }
        public string Identifier { get; }
        public string Name { get; }
    }

    public sealed class TypeInfo
    {
        internal TypeInfo(int id, string name, bool isMilestone)
        {
            Id = id;
            Name = name;
            IsMilestone = isMilestone;
        }

        public int Id { get; }
        public string Name { get; }
        public bool IsMilestone { get; }
    }

    public sealed class ViewInfo
    {
        internal ViewInfo(int queryId, string name, bool isGantt)
        {
            QueryId = queryId;
            Name = name;
            IsGantt = isGantt;
        }

        public int QueryId { get; }
        public string Name { get; }
        public bool IsGantt { get; }
    }

    public sealed class StatusInfo
    {
        internal StatusInfo(int id, string name, bool isClosed)
        {
            Id = id;
            Name = name;
            IsClosed = isClosed;
        }

        public int Id { get; }
        public string Name { get; }
        public bool IsClosed { get; }
    }

    public enum GuidFieldState
    {
        Ok,

        /// <summary>The field does not exist, or not for this type. OpenProject would drop the value silently.</summary>
        Missing,

        /// <summary>For example "long text", which cannot be searched exactly.</summary>
        WrongFormat,

        ReadOnly,
    }

    public sealed class TypeCheck
    {
        internal TypeCheck(GuidFieldState guidFieldState, string? guidField, IReadOnlyList<ErrorDetail> blockers,
            bool canWriteEffort, bool canWriteProgress)
        {
            GuidFieldState = guidFieldState;
            GuidField = guidField;
            Blockers = blockers;
            CanWriteEffort = canWriteEffort;
            CanWriteProgress = canWriteProgress;
        }

        public GuidFieldState GuidFieldState { get; }

        /// <summary>API name of the field "MSP GUID", for example <c>customField4</c>. Differs per instance.</summary>
        public string? GuidField { get; }

        /// <summary>What prevents creating a work package, for example required fields unknown to MSOPx.</summary>
        public IReadOnlyList<ErrorDetail> Blockers { get; }

        public bool CanWriteEffort { get; }

        /// <summary>False if OpenProject derives the progress from the status.</summary>
        public bool CanWriteProgress { get; }

        public bool IsUsable => GuidFieldState == GuidFieldState.Ok && Blockers.Count == 0;
    }

    /// <summary>The connected project and the API name of its "MSP GUID" field.</summary>
    public sealed class ProjectRef
    {
        public ProjectRef(int id, string guidField)
        {
            Id = id;
            GuidField = guidField;
        }

        public int Id { get; }
        public string GuidField { get; }
    }

    public sealed class WriteResult
    {
        internal WriteResult(RemoteWorkPackage workPackage, IReadOnlyList<string> deviations)
        {
            WorkPackage = workPackage;
            Deviations = deviations;
        }

        /// <summary>The work package as stored by OpenProject.</summary>
        public RemoteWorkPackage WorkPackage { get; }

        /// <summary>
        /// API names of fields OpenProject stored differently without an error, for example an unknown type
        /// or a date moved off a holiday.
        /// </summary>
        public IReadOnlyList<string> Deviations { get; }
    }
}
