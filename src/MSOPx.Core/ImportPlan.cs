using System;
using System.Collections.Generic;
using System.Globalization;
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

        /// <summary>The parent is not part of this project. Sending would remove it.</summary>
        ParentElsewhere,

        /// <summary>Only "follows" becomes a link.</summary>
        RelationNotImported,

        /// <summary>Automatic scheduling in Project would move the dates.</summary>
        ManualScheduling,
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
            Name = new string(workPackage.Subject.Select(c => char.IsControl(c) ? ' ' : c).ToArray()).Trim();

            // Project needs both dates.
            Start = workPackage.StartDate ?? workPackage.DueDate;
            Finish = workPackage.DueDate ?? workPackage.StartDate;
        }

        public RemoteWorkPackage WorkPackage { get; }

        /// <summary>The subject without control characters, which Project rejects in names.</summary>
        public string Name { get; }

        /// <summary>Outline level, 1 at the top.</summary>
        public int Level { get; }

        public bool IsSummary { get; }
        public bool IsMilestone { get; }
        public DateTime? Start { get; }
        public DateTime? Finish { get; }
        public bool SelectedByDefault { get; internal set; } = true;
        public IReadOnlyCollection<ImportNotice> Notices => NoticeSet;

        internal SortedSet<ImportNotice> NoticeSet { get; } = new SortedSet<ImportNotice>();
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

    /// <summary>What an import into an empty plan would create. Pure like <see cref="SyncDiff"/>.</summary>
    public sealed class ImportPlan
    {
        private readonly Dictionary<int, ImportRow> _byId = new Dictionary<int, ImportRow>();
        private readonly List<ImportRow> _rows = new List<ImportRow>();
        private readonly List<ImportLink> _links = new List<ImportLink>();

        private ImportPlan()
        {
        }

        /// <summary>Parents before their children, otherwise by id.</summary>
        public IReadOnlyList<ImportRow> Rows => _rows;

        public IReadOnlyList<ImportLink> Links => _links;

        /// <param name="milestoneTypes">All types OpenProject treats as milestones.</param>
        public static ImportPlan Compute(RemoteSnapshot remote, TypeMapping types, ISet<int> milestoneTypes)
        {
            var plan = new ImportPlan();
            var ids = new HashSet<int>(remote.WorkPackages.Select(w => w.Id));
            ILookup<int, RemoteWorkPackage> children = remote.WorkPackages.Where(w => w.ParentId != null)
                .OrderBy(w => w.Id).ToLookup(w => w.ParentId!.Value);

            void Add(RemoteWorkPackage wp, int level, bool parentSelected)
            {
                bool isSummary = children[wp.Id].Any();
                var row = new ImportRow(wp, level, isSummary, !isSummary && milestoneTypes.Contains(wp.TypeId));
                plan._rows.Add(row);
                plan._byId[wp.Id] = row;
                Judge(row, level == 1 && wp.ParentId != null, types, remote.Calendar);
                row.SelectedByDefault = parentSelected && !row.NoticeSet.Overlaps(
                    new[] { ImportNotice.BelongsToPlan, ImportNotice.NoDates, ImportNotice.ParentElsewhere });
                foreach (RemoteWorkPackage child in children[wp.Id])
                {
                    Add(child, level + 1, row.SelectedByDefault);
                }
            }

            foreach (RemoteWorkPackage wp in remote.WorkPackages.Where(w => w.ParentId == null || !ids.Contains(w.ParentId.Value))
                .OrderBy(w => w.Id))
            {
                Add(wp, 1, true);
            }

            plan.AddLinks(remote);
            return plan;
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
                if (int.TryParse(task.WorkPackageIdText, NumberStyles.None, CultureInfo.InvariantCulture, out int id)
                    && _byId.TryGetValue(id, out ImportRow? row) && row.Finish != null)
                {
                    DateTime? finish = task.IsMilestone ? task.Finish?.Date : SyncDiff.FinishDay(task);
                    DateTime? start = task.IsMilestone ? finish : task.Start?.Date;
                    if (start != row.Start || finish != row.Finish)
                    {
                        deviating.Add(task.Guid);
                    }
                }
            }

            var pushed = new HashSet<Guid>(plan.Links.Where(l => deviating.Contains(l.PredecessorGuid)).Select(l => l.SuccessorGuid));
            List<Guid> causes = deviating.Where(g => !pushed.Contains(g)).ToList();
            return causes.Count > 0 ? causes : deviating.ToList();
        }

        private static void Judge(ImportRow row, bool parentElsewhere, TypeMapping types, WorkCalendar calendar)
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
            Note(ImportNotice.ParentElsewhere, parentElsewhere);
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
            foreach (RemoteRelation relation in remote.Relations)
            {
                bool reversed = relation.Type == RemoteRelation.Precedes;
                if (!_byId.TryGetValue(reversed ? relation.ToId : relation.FromId, out ImportRow? successor)
                    || !_byId.TryGetValue(reversed ? relation.FromId : relation.ToId, out ImportRow? predecessor))
                {
                    continue;
                }

                if (!reversed && relation.Type != RemoteRelation.Follows)
                {
                    successor.NoticeSet.Add(ImportNotice.RelationNotImported);
                    continue;
                }

                _links.Add(new ImportLink(predecessor.WorkPackage.Id, successor.WorkPackage.Id, relation.Lag));

                // A milestone may be on the last day of its predecessor, everything else starts on the next one.
                int distance = relation.Lag + (successor.IsMilestone || predecessor.IsMilestone ? 0 : 1);
                if (!successor.IsSummary && successor.Start is DateTime start && predecessor.Finish is DateTime finish
                    && remote.Calendar.WorkingDaysBetween(finish, start) < distance)
                {
                    successor.NoticeSet.Add(ImportNotice.ManualScheduling);
                }
            }
        }
    }
}
