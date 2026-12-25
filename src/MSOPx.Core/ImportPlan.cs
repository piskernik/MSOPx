using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    public enum ImportNotice
    {
        /// <summary>"MSP GUID" is set: it belongs to another plan or to an import that was undone.</summary>
        BelongsToPlan,

        /// <summary>Project has no tasks without dates and would use the start of the project.</summary>
        NoDates,

        OneDateMissing,

        /// <summary>The type is not the one chosen for this kind of task. Sending will change it.</summary>
        TypeWillChange,

        /// <summary>Contains characters Project rejects, or spaces at the edges, which sending removes.</summary>
        NameWillChange,

        /// <summary>The parent is not part of this project, or has no task in the plan. Sending would remove it.</summary>
        ParentElsewhere,

        /// <summary>Only "follows" becomes a link.</summary>
        RelationNotImported,

        /// <summary>Automatic scheduling in Project would move the dates.</summary>
        ManualScheduling,

        /// <summary>The task of the parent has no children yet and would lose its own dates.</summary>
        ParentBecomesSummary,

        /// <summary>A task that was not sent yet has this name. It may be the same work.</summary>
        SameName,

        /// <summary>It had a task before.</summary>
        DeletedInPlan,

        /// <summary>No resource of the plan is mapped to the assigned person, or more than one.</summary>
        PersonNotMapped,

        /// <summary>There is a resource, but Project would set an effort OpenProject does not have.</summary>
        PersonNeedsEffort,

        /// <summary>The view that sets the order does not show it.</summary>
        NotInView,
    }

    /// <summary>A work package that can become a task.</summary>
    public sealed class ImportRow
    {
        internal ImportRow(RemoteWorkPackage workPackage, int level, bool isSummary, bool isMilestone)
        {
            WorkPackage = workPackage;
            Level = level;
            IsSummary = isSummary;
            IsMilestone = isMilestone;
            Name = CleanName(workPackage.Subject);

            // Project needs both dates.
            Start = workPackage.StartDate ?? workPackage.DueDate;
            Finish = workPackage.DueDate ?? workPackage.StartDate;
        }

        public RemoteWorkPackage WorkPackage { get; }

        /// <summary>The subject without control characters, which Project rejects in names.</summary>
        public string Name { get; }

        /// <summary>Outline level, 1 at the top. Counted from <see cref="ParentTaskGuid"/> if there is one.</summary>
        public int Level { get; }

        /// <summary>The task of the plan it goes below. Null for the top level and for children of other rows.</summary>
        public Guid? ParentTaskGuid { get; internal set; }

        /// <summary>Planned effort to take over, null if there is none.</summary>
        public decimal? EstimatedHours { get; internal set; }

        /// <summary>The resource to assign, null if there is none.</summary>
        public Guid? ResourceGuid { get; internal set; }

        /// <summary>Why the plan has no task for it. Null when importing into an empty plan.</summary>
        public SyncAction? Reason { get; internal set; }

        /// <summary>Neither new nor the parent of a new one, so it is only shown on request.</summary>
        public bool IsExtra { get; internal set; }

        public bool IsSummary { get; }
        public bool IsMilestone { get; }
        public DateTime? Start { get; }
        public DateTime? Finish { get; }
        public bool SelectedByDefault { get; internal set; } = true;
        public IReadOnlyCollection<ImportNotice> Notices => NoticeSet;

        internal SortedSet<ImportNotice> NoticeSet { get; } = new SortedSet<ImportNotice>();

        /// <summary>The state to store in the new task.</summary>
        public SyncState StateFor(PlanTask task)
        {
            var taken = new HashSet<PlanField>();
            if (EstimatedHours != null)
            {
                taken.Add(PlanField.Effort);
            }

            if (ResourceGuid != null)
            {
                taken.Add(PlanField.Assignee);
            }

            return SyncState.For(task, WorkPackage, null).With(taken, WorkPackage);
        }

        /// <summary>Project rejects control characters in names.</summary>
        internal static string CleanName(string subject) =>
            new string(subject.Select(c => char.IsControl(c) ? ' ' : c).ToArray()).Trim();
    }

    /// <summary>Finish-to-start link.</summary>
    public sealed class ImportLink
    {
        internal ImportLink(int predecessorId, int successorId, int lagDays)
        {
            PredecessorId = predecessorId;
            SuccessorId = successorId;
            LagDays = lagDays;
        }

        public int PredecessorId { get; }
        public int SuccessorId { get; }
        public int LagDays { get; }
    }

    /// <summary>The tasks that can be created from work packages. Pure like <see cref="SyncDiff"/>.</summary>
    public sealed class ImportPlan
    {
        private readonly Dictionary<int, ImportRow> _byId = new Dictionary<int, ImportRow>();
        private readonly List<ImportRow> _rows = new List<ImportRow>();
        private readonly List<ImportLink> _links = new List<ImportLink>();

        private ImportPlan()
        {
        }

        /// <summary>Parents before their children, otherwise in the order of the view or by id.</summary>
        public IReadOnlyList<ImportRow> Rows => _rows;

        public IReadOnlyList<ImportLink> Links => _links;

        /// <summary>The tasks that <see cref="Links"/> may refer to besides the rows, by work package id.</summary>
        public IReadOnlyDictionary<int, Guid> TasksInPlan { get; private set; } = new Dictionary<int, Guid>();

        /// <summary>Everything, for an empty plan.</summary>
        /// <param name="milestoneTypes">All types OpenProject treats as milestones.</param>
        /// <param name="viewOrder">Ids in the order of a view, whether nested or not. Null to order by id.</param>
        public static ImportPlan Compute(RemoteSnapshot remote, TypeMapping types, ISet<int> milestoneTypes,
            PlanSnapshot? snapshot = null, SyncOptions? options = null, IReadOnlyList<int>? viewOrder = null)
        {
            snapshot = snapshot ?? new PlanSnapshot();
            options = options ?? new SyncOptions();
            var plan = new ImportPlan();
            var inView = new HashSet<int>(viewOrder ?? Array.Empty<int>());
            plan.AddRows(remote.WorkPackages, types, milestoneTypes, remote.Calendar, row =>
            {
                if (viewOrder != null && !inView.Contains(row.WorkPackage.Id))
                {
                    row.NoticeSet.Add(ImportNotice.NotInView);
                }

                SetEffortAndPerson(row, snapshot, options);
                if (row.Level == 1 && row.WorkPackage.ParentId != null)
                {
                    row.NoticeSet.Add(ImportNotice.ParentElsewhere);
                }
            }, viewOrder);
            plan.AddLinks(remote);
            return plan;
        }

        /// <summary>The work packages without a task, for a plan that already has some.</summary>
        /// <param name="milestoneTypes">All types OpenProject treats as milestones.</param>
        public static ImportPlan ComputeMissing(PlanSnapshot snapshot, RemoteSnapshot remote, TypeMapping types,
            ISet<int> milestoneTypes, SyncOptions? options = null)
        {
            options = options ?? new SyncOptions();
            var linker = new TaskLinker(snapshot, remote);
            var tasks = new Dictionary<int, PlanTask>();
            var unsentNames = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
            foreach (PlanTask task in snapshot.Tasks.Where(SyncDiff.IsSynced))
            {
                if (linker.Linked.TryGetValue(task.Guid, out RemoteWorkPackage? wp))
                {
                    tasks[wp.Id] = task;
                }
                else
                {
                    unsentNames.Add(task.Name.Trim());
                }
            }

            var plan = new ImportPlan { TasksInPlan = tasks.ToDictionary(p => p.Key, p => p.Value.Guid) };
            Dictionary<int, SyncAction> reasons = remote.WorkPackages.Select(w => (w.Id, Reason: linker.WhyWithoutTask(w)))
                .Where(w => w.Reason != null).ToDictionary(w => w.Id, w => w.Reason!.Value);
            plan.AddRows(remote.WorkPackages.Where(w => reasons.ContainsKey(w.Id)).ToList(), types, milestoneTypes, remote.Calendar, row =>
            {
                row.Reason = reasons[row.WorkPackage.Id];
                SetEffortAndPerson(row, snapshot, options);
                if (row.Reason == SyncAction.DeletedInPlan)
                {
                    // The GUID is the one of the deleted task.
                    row.NoticeSet.Remove(ImportNotice.BelongsToPlan);
                    row.NoticeSet.Add(ImportNotice.DeletedInPlan);
                }

                if (unsentNames.Contains(row.Name))
                {
                    row.NoticeSet.Add(ImportNotice.SameName);
                }

                if (row.Level == 1 && row.WorkPackage.ParentId is int parentId)
                {
                    if (!tasks.TryGetValue(parentId, out PlanTask? parent))
                    {
                        row.NoticeSet.Add(ImportNotice.ParentElsewhere);
                        return;
                    }

                    row.ParentTaskGuid = parent.Guid;
                    if (!parent.IsSummary)
                    {
                        row.NoticeSet.Add(ImportNotice.ParentBecomesSummary);
                    }
                }
            });
            plan.MarkExtraRows();
            plan.AddLinks(remote);
            return plan;
        }

        /// <summary>
        /// Where each work package belongs among its siblings. A parent the view does not show takes the place of its
        /// first child, as OpenProject does with nested views. Work packages without a rank come last.
        /// </summary>
        private static Dictionary<int, int> RanksOf(IReadOnlyCollection<RemoteWorkPackage> workPackages, IReadOnlyList<int> viewOrder)
        {
            Dictionary<int, int?> parents = workPackages.ToDictionary(w => w.Id, w => w.ParentId);
            var inView = new HashSet<int>(viewOrder);
            var ranks = new Dictionary<int, int>();
            for (int rank = 0; rank < viewOrder.Count; rank++)
            {
                int? id = viewOrder[rank];
                while (id is int current && !ranks.ContainsKey(current) && parents.TryGetValue(current, out int? parent))
                {
                    ranks[current] = rank;
                    id = parent is int next && !inView.Contains(next) ? next : (int?)null;
                }
            }

            return ranks;
        }

        /// <param name="judge">Adds notices that depend on the plan. Called for parents first.</param>
        private void AddRows(IReadOnlyCollection<RemoteWorkPackage> workPackages, TypeMapping types, ISet<int> milestoneTypes,
            WorkCalendar calendar, Action<ImportRow> judge, IReadOnlyList<int>? viewOrder = null)
        {
            var ids = new HashSet<int>(workPackages.Select(w => w.Id));
            Dictionary<int, int> ranks = RanksOf(workPackages, viewOrder ?? Array.Empty<int>());
            List<RemoteWorkPackage> ordered = workPackages
                .OrderBy(w => ranks.TryGetValue(w.Id, out int rank) ? rank : int.MaxValue).ThenBy(w => w.Id).ToList();
            ILookup<int, RemoteWorkPackage> children = ordered.Where(w => w.ParentId != null).ToLookup(w => w.ParentId!.Value);

            void Add(RemoteWorkPackage wp, int level, bool parentSelected)
            {
                bool isSummary = children[wp.Id].Any();
                var row = new ImportRow(wp, level, isSummary, !isSummary && milestoneTypes.Contains(wp.TypeId));
                _rows.Add(row);
                _byId[wp.Id] = row;
                Judge(row, types, calendar);
                judge(row);
                row.SelectedByDefault = parentSelected && !row.NoticeSet.Overlaps(new[]
                {
                    ImportNotice.BelongsToPlan, ImportNotice.NoDates, ImportNotice.ParentElsewhere,
                    ImportNotice.ParentBecomesSummary, ImportNotice.SameName, ImportNotice.DeletedInPlan,
                });
                foreach (RemoteWorkPackage child in children[wp.Id])
                {
                    Add(child, level + 1, row.SelectedByDefault);
                }
            }

            foreach (RemoteWorkPackage wp in ordered.Where(w => w.ParentId == null || !ids.Contains(w.ParentId.Value)))
            {
                Add(wp, 1, true);
            }
        }

        private static void SetEffortAndPerson(ImportRow row, PlanSnapshot plan, SyncOptions options)
        {
            if (row.IsSummary)
            {
                return;
            }

            if (options.Settings.IsSynced(PlanField.Effort) && !row.IsMilestone && row.WorkPackage.EstimatedHours > 0)
            {
                row.EstimatedHours = row.WorkPackage.EstimatedHours;
            }

            if (options.Settings.IsSynced(PlanField.Assignee) && row.WorkPackage.AssigneeId is int person)
            {
                Guid? resource = options.ResourceFor(person, plan);
                if (resource != null && (row.IsMilestone || row.EstimatedHours != null))
                {
                    row.ResourceGuid = resource;
                }
                else
                {
                    row.NoticeSet.Add(resource == null ? ImportNotice.PersonNotMapped : ImportNotice.PersonNeedsEffort);
                }
            }
        }

        private void MarkExtraRows()
        {
            var shown = new HashSet<int>();
            foreach (ImportRow row in _rows.AsEnumerable().Reverse())
            {
                // Children come after their parents, so in this direction they are known already.
                row.IsExtra = row.Reason != SyncAction.NewInOpenProject && !shown.Contains(row.WorkPackage.Id);
                if (!row.IsExtra && row.Level > 1)
                {
                    shown.Add(row.WorkPackage.ParentId!.Value);
                }
            }
        }

        /// <summary>The selected rows whose parents are all selected too.</summary>
        public IReadOnlyList<ImportRow> Importable(IEnumerable<int> selectedIds)
        {
            var selected = new HashSet<int>(selectedIds);
            var result = new List<ImportRow>();
            var included = new HashSet<int>();
            foreach (ImportRow row in _rows.Where(r => selected.Contains(r.WorkPackage.Id)))
            {
                if (row.Level == 1 || included.Contains(row.WorkPackage.ParentId!.Value))
                {
                    included.Add(row.WorkPackage.Id);
                    result.Add(row);
                }
            }

            return result;
        }

        /// <summary>
        /// Imported tasks whose days differ from OpenProject. Tasks that may only have been pushed by another
        /// deviating task are left out until that one is corrected.
        /// </summary>
        public IReadOnlyList<Guid> FindDeviations(PlanSnapshot plan)
        {
            var deviating = new HashSet<Guid>();
            foreach (PlanTask task in plan.Tasks.Where(t => !t.IsSummary))
            {
                if (WorkPackageLink.IdOf(task) is int id
                    && _byId.TryGetValue(id, out ImportRow? row) && row.Finish != null)
                {
                    if (SyncDiff.DaysOf(task) != (row.Start, row.Finish))
                    {
                        deviating.Add(task.Guid);
                    }
                }
            }

            return WithoutPushed(deviating, plan);
        }

        /// <summary>Leaves out tasks that may only have been pushed by another one of the set.</summary>
        internal static IReadOnlyList<Guid> WithoutPushed(ISet<Guid> tasks, PlanSnapshot plan)
        {
            var pushed = new HashSet<Guid>(plan.Links.Where(l => tasks.Contains(l.PredecessorGuid)).Select(l => l.SuccessorGuid));
            List<Guid> causes = tasks.Where(g => !pushed.Contains(g)).ToList();
            return causes.Count > 0 ? causes : tasks.ToList();
        }

        /// <summary>
        /// The rows to leave out because adding them moved tasks of the plan. A phase that gets longer pushes its
        /// successors, so branches that exceed the dates of their phase come first. Each branch is returned as a whole.
        /// </summary>
        /// <param name="snapshot">The plan before adding the rows.</param>
        public IReadOnlyList<ImportRow> FindCulprits(IReadOnlyList<ImportRow> rows, PlanSnapshot snapshot)
        {
            Dictionary<Guid, PlanTask> tasks = snapshot.Tasks.ToDictionary(t => t.Guid);
            var branches = new List<(PlanTask? Parent, List<ImportRow> Rows)>();
            foreach (ImportRow row in rows)
            {
                if (row.Level == 1)
                {
                    branches.Add((row.ParentTaskGuid is Guid guid ? tasks[guid] : null, new List<ImportRow>()));
                }

                branches[branches.Count - 1].Rows.Add(row);
            }

            bool Exceeds(PlanTask parent, ImportRow row) =>
                row.Start < parent.Start?.Date || row.Finish > SyncDiff.FinishDay(parent)?.Date;

            var suspects = branches.Where(b => b.Parent != null && b.Rows.Any(r => Exceeds(b.Parent, r))).ToList();
            if (suspects.Count == 0)
            {
                suspects = branches.Where(b => b.Parent != null).ToList();
            }

            return (suspects.Count > 0 ? suspects : branches).SelectMany(b => b.Rows).ToList();
        }

        private static void Judge(ImportRow row, TypeMapping types, WorkCalendar calendar)
        {
            RemoteWorkPackage wp = row.WorkPackage;
            int expected = row.IsSummary ? types.SummaryTypeId : row.IsMilestone ? types.MilestoneTypeId : types.TaskTypeId;

            void Note(ImportNotice notice, bool applies)
            {
                if (applies)
                {
                    row.NoticeSet.Add(notice);
                }
            }

            Note(ImportNotice.BelongsToPlan, TaskLinker.GuidOf(wp) != null);
            Note(ImportNotice.NameWillChange, row.Name != wp.Subject);
            Note(ImportNotice.TypeWillChange, wp.TypeId != expected);
            if (!row.IsSummary)
            {
                Note(ImportNotice.NoDates, row.Start == null);
                Note(ImportNotice.OneDateMissing, (wp.StartDate == null) != (wp.DueDate == null));
                Note(ImportNotice.ManualScheduling, new[] { row.Start, row.Finish }
                    .Any(d => d is DateTime date && !calendar.IsWorkingDay(date)));
            }
        }

        private void AddLinks(RemoteSnapshot remote)
        {
            Dictionary<int, RemoteWorkPackage> inPlan = remote.WorkPackages.Where(w => TasksInPlan.ContainsKey(w.Id)).ToDictionary(w => w.Id);
            foreach (RemoteRelation relation in remote.Relations)
            {
                bool reversed = relation.Type == RemoteRelation.Precedes;
                int successorId = reversed ? relation.ToId : relation.FromId, predecessorId = reversed ? relation.FromId : relation.ToId;
                _byId.TryGetValue(successorId, out ImportRow? successor);
                _byId.TryGetValue(predecessorId, out ImportRow? predecessor);
                inPlan.TryGetValue(successorId, out RemoteWorkPackage? linkedSuccessor);
                inPlan.TryGetValue(predecessorId, out RemoteWorkPackage? linkedPredecessor);
                if ((successor == null && predecessor == null) || (successor == null && linkedSuccessor == null)
                    || (predecessor == null && linkedPredecessor == null))
                {
                    continue;
                }

                if (!reversed && relation.Type != RemoteRelation.Follows)
                {
                    (successor ?? predecessor)!.NoticeSet.Add(ImportNotice.RelationNotImported);
                    continue;
                }

                _links.Add(new ImportLink(predecessorId, successorId, relation.Lag));
                if (successor == null)
                {
                    continue;
                }

                // A milestone may be on the last day of its predecessor, everything else starts on the next one.
                int distance = relation.Lag + (successor.IsMilestone || (predecessor?.IsMilestone ?? linkedPredecessor!.IsMilestone) ? 0 : 1);
                if (!successor.IsSummary && successor.Start is DateTime start && (predecessor != null ? predecessor.Finish : linkedPredecessor!.DueDate) is DateTime finish
                    && remote.Calendar.WorkingDaysBetween(finish, start) < distance)
                {
                    successor.NoticeSet.Add(ImportNotice.ManualScheduling);
                }
            }
        }
    }
}
