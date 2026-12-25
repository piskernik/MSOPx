using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>Compares the links of the plan with the relations in OpenProject.</summary>
    internal static class RelationDiff
    {
        public static void Compute(PlanSnapshot plan, RemoteSnapshot remote,
            IReadOnlyDictionary<Guid, PlanTask> tasks, SyncPlan result)
        {
            // OpenProject allows one relation per pair, whatever its direction.
            ILookup<(int, int), RemoteRelation> existing = remote.Relations.ToLookup(r => Pair(r.FromId, r.ToId));
            var linkedPairs = new HashSet<(int, int)>();
            var restore = new HashSet<Guid>();
            var missing = new HashSet<Guid?>(
                result.ItemList.Where(i => i.Action == SyncAction.RemoteMissing).Select(i => i.TaskGuid));

            // The task takes part and its work package exists or is about to be created.
            bool CanSync(Guid guid) => result.DesiredMap.ContainsKey(guid) && !missing.Contains(guid);

            foreach (PlanLink link in plan.Links)
            {
                void Warn(WarningCode code, int? workPackageId = null) =>
                    result.WarningList.Add(new SyncWarning(code, link.SuccessorGuid, workPackageId));

                int successorId = 0, predecessorId = 0;
                bool bothExist = !link.IsExternal
                    && result.LinkMap.TryGetValue(link.SuccessorGuid, out successorId)
                    && result.LinkMap.TryGetValue(link.PredecessorGuid, out predecessorId);
                if (bothExist)
                {
                    linkedPairs.Add(Pair(successorId, predecessorId));
                }

                if (link.IsExternal)
                {
                    Warn(WarningCode.ExternalPredecessor);
                    continue;
                }

                if (!CanSync(link.SuccessorGuid) || !CanSync(link.PredecessorGuid))
                {
                    Warn(WarningCode.LinkEndpointNotSynced);
                    continue;
                }

                PlanTask successor = tasks[link.SuccessorGuid];
                PlanTask predecessor = tasks[link.PredecessorGuid];
                if (IsAncestor(successor, predecessor, tasks) || IsAncestor(predecessor, successor, tasks))
                {
                    Warn(WarningCode.LinkToAncestor);
                    continue;
                }

                string type = RemoteRelation.Relates;
                int lag = 0;
                if (link.Type == LinkType.FinishToStart)
                {
                    type = RemoteRelation.Follows;
                    int? days = LagInDays(link, predecessor, plan.MinutesPerDay, remote.Calendar, out bool rounded);
                    if (days == null)
                    {
                        Warn(WarningCode.LagNotConvertible);
                        continue;
                    }

                    if (rounded)
                    {
                        Warn(WarningCode.LagRounded);
                    }

                    lag = days.Value;
                }
                else
                {
                    Warn(WarningCode.LinkTypeNotSupported);
                }

                RemoteRelation? current = bothExist
                    ? existing[Pair(successorId, predecessorId)].OrderByDescending(r => r.IsOwn).FirstOrDefault()
                    : null;
                if (current != null)
                {
                    bool sameDirection = IsSameDirection(current, successorId, type);
                    if (sameDirection && Normalize(current.Type) == type
                        && (type == RemoteRelation.Relates || current.Lag == lag))
                    {
                        continue;
                    }

                    if (!current.IsOwn || !sameDirection)
                    {
                        Warn(WarningCode.RelationBlocked, successorId);
                        continue;
                    }
                }

                result.RelationList.Add(new RelationItem(
                    current == null ? RelationAction.Create : RelationAction.Update,
                    current?.Id, link.SuccessorGuid, link.PredecessorGuid, type, lag));

                // Changing only the lag does not move a manually scheduled successor.
                bool becomesFollows = type == RemoteRelation.Follows
                    && (current == null || Normalize(current.Type) != RemoteRelation.Follows);
                if (becomesFollows && !successor.IsSummary && result.DesiredMap[successor.Guid].SendsSchedule && restore.Add(successor.Guid))
                {
                    result.RestoreList.Add(successor.Guid);
                }
            }

            WarnAboutStaleRelations(remote, linkedPairs, result);
        }

        private static void WarnAboutStaleRelations(RemoteSnapshot remote, HashSet<(int, int)> linkedPairs, SyncPlan result)
        {
            Dictionary<int, Guid> guidById = result.LinkMap.ToDictionary(p => p.Value, p => p.Key);
            foreach (RemoteRelation relation in remote.Relations.Where(r => r.IsOwn))
            {
                int successorId = relation.Type == RemoteRelation.Precedes ? relation.ToId : relation.FromId;
                if (guidById.TryGetValue(successorId, out Guid successor)
                    && guidById.ContainsKey(relation.FromId) && guidById.ContainsKey(relation.ToId)
                    && !linkedPairs.Contains(Pair(relation.FromId, relation.ToId)))
                {
                    result.WarningList.Add(new SyncWarning(WarningCode.StaleRelation, successor, successorId));
                }
            }
        }

        /// <summary>Lag in whole working days, null if it cannot be determined.</summary>
        internal static int? LagInDays(PlanLink link, PlanTask predecessor, int minutesPerDay, WorkCalendar calendar,
            out bool rounded)
        {
            double days;
            switch (link.LagKind)
            {
                case LagKind.Elapsed:
                    days = link.Lag / 1440;
                    break;
                case LagKind.Percent:
                    days = link.Lag / 100 * predecessor.DurationMinutes / minutesPerDay;
                    break;
                default:
                    days = link.Lag / minutesPerDay;
                    break;
            }

            double whole = Math.Round(days, MidpointRounding.AwayFromZero);
            rounded = Math.Abs(days - whole) > 0.001;
            if (link.LagKind != LagKind.Elapsed || whole == 0)
            {
                return (int)whole;
            }

            return SyncDiff.FinishDay(predecessor) is DateTime finish
                ? calendar.WorkingDaysBetween(finish, finish.AddDays(whole))
                : (int?)null;
        }

        private static bool IsAncestor(PlanTask candidate, PlanTask task, IReadOnlyDictionary<Guid, PlanTask> tasks)
        {
            for (PlanTask? parent = SyncDiff.ParentOf(task, tasks); parent != null; parent = SyncDiff.ParentOf(parent, tasks))
            {
                if (parent.Guid == candidate.Guid)
                {
                    return true;
                }
            }

            return false;
        }

        private static (int, int) Pair(int a, int b) => a < b ? (a, b) : (b, a);

        private static string Normalize(string type) =>
            type == RemoteRelation.Precedes ? RemoteRelation.Follows : type;

        private static bool IsSameDirection(RemoteRelation relation, int successorId, string type)
        {
            // "relates" has no direction, unless it is about to become "follows".
            if (relation.Type == RemoteRelation.Relates && type == RemoteRelation.Relates)
            {
                return true;
            }

            return (relation.Type == RemoteRelation.Precedes ? relation.ToId : relation.FromId) == successorId;
        }
    }
}
