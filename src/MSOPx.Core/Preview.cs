using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>One row of the preview: a task, a relation, or only a warning.</summary>
    public sealed class PreviewRow
    {
        internal PreviewRow(Guid? taskGuid, string title, SyncItem? item = null, RelationItem? relation = null,
            string? predecessorTitle = null)
        {
            TaskGuid = taskGuid;
            Title = title;
            Item = item;
            Relation = relation;
            PredecessorTitle = predecessorTitle;
        }

        /// <summary>Null for orphans. For relations the successor.</summary>
        public Guid? TaskGuid { get; }

        public string Title { get; }
        public SyncItem? Item { get; }
        public RelationItem? Relation { get; }
        public string? PredecessorTitle { get; }
        public List<SyncWarning> Warnings { get; } = new List<SyncWarning>();

        /// <summary>True if the row would write to OpenProject.</summary>
        public bool CanSelect => Relation != null || (Item != null && Item.WritesToOpenProject);
    }

    public static class Preview
    {
        public static IReadOnlyList<PreviewRow> Build(PlanSnapshot plan, SyncPlan syncPlan)
        {
            Dictionary<Guid, string> names = plan.Tasks.ToDictionary(t => t.Guid, t => t.Name);
            var rows = new List<PreviewRow>();
            var byTask = new Dictionary<Guid, PreviewRow>();

            foreach (SyncItem item in syncPlan.Items)
            {
                var row = new PreviewRow(item.TaskGuid, item.Subject, item);
                rows.Add(row);
                if (item.TaskGuid is Guid guid)
                {
                    byTask[guid] = row;
                }
            }

            rows.AddRange(syncPlan.Relations.Select(r => new PreviewRow(r.SuccessorGuid, names[r.SuccessorGuid],
                relation: r, predecessorTitle: names[r.PredecessorGuid])));

            foreach (SyncWarning warning in syncPlan.Warnings)
            {
                Guid guid = warning.TaskGuid ?? Guid.Empty;
                if (!byTask.TryGetValue(guid, out PreviewRow? row))
                {
                    row = new PreviewRow(warning.TaskGuid, names.TryGetValue(guid, out string? name) ? name : "");
                    rows.Add(row);
                    byTask[guid] = row;
                }

                row.Warnings.Add(warning);
            }

            // Usually these belong to other plans in the same project, so they must not hide the changes.
            return rows.OrderBy(r => r.Item?.Action == SyncAction.Orphan).ToList();
        }
    }
}
