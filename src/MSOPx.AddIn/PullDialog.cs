using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using MSOPx.Core;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>Shows status, progress and spent time from OpenProject and takes over the selected rows.</summary>
    internal sealed class PullDialog : CompareDialog
    {
        private readonly Button _apply;
        private IReadOnlyList<PullItem> _items;

        public PullDialog(MSProject.Project project, ConnectionSettings settings, string token)
            : this(project, settings, token, new Button { Name = "Apply", Text = Texts.Get("Apply"), AutoSize = true })
        {
        }

        private PullDialog(MSProject.Project project, ConnectionSettings settings, string token, Button apply)
            : base(project, settings, token, "PullTitle", true,
                new[] { ("Task", 30), ("InPlan", 20), ("Old", 20), ("Warning", 30) }, null, apply)
        {
            _apply = apply;
            UpdateButtons();
            _apply.Click += (s, e) => Apply();
        }

        protected override void ClearChanges() => _items = null;

        protected override void UpdateActions(bool idle)
        {
            if (_apply != null)
            {
                _apply.Enabled = idle && _items != null && SelectedRows<PullItem>().Any();
            }
        }

        protected override void ShowChanges()
        {
            _items = PullDiff.Compute(Plan, Remote, Settings.Sync);
            Dictionary<Guid, string> names = Plan.Tasks.ToDictionary(t => t.Guid, t => t.Name);
            Grid.Rows.Clear();
            foreach (PullItem item in _items)
            {
                DataGridViewRow line = AddRow(item, true);
                line.Cells["Task"].Value = names[item.TaskGuid];
                line.Cells["InPlan"].Value = Describe(item, item.OldPercent, item.OldStatus, item.OldSpentHours);
                line.Cells["Old"].Value = Describe(item, item.NewPercent, item.NewStatus, item.NewSpentHours);
            }

            Message = _items.Count == 0
                ? Texts.Get(PullDiff.HasLinkedTasks(Plan, Remote) ? "NothingToPull" : "NothingLinked")
                : Texts.Count("PullFound", _items.Count) + Environment.NewLine + Texts.Get("ProgressMeaning");
            Message += SettingsNote(f => f == PlanField.Progress || f == PlanField.Status);
        }

        private static string Describe(PullItem item, int percent, string status, double? spent)
        {
            var lines = new List<string>();
            if (item.OldPercent != item.NewPercent)
            {
                lines.Add(Texts.Format("Progress", percent));
            }

            if ((item.OldStatus ?? "") != (item.NewStatus ?? ""))
            {
                lines.Add(Texts.Format("StatusValue", string.IsNullOrEmpty(status) ? "–" : status));
            }

            if (item.OldSpentHours != item.NewSpentHours)
            {
                lines.Add(Texts.Get("SpentTime") + ": " + Texts.Format("Hours", spent));
            }

            return Lines(lines);
        }

        private void Apply()
        {
            PullItem[] selected = SelectedRows<PullItem>().ToArray();
            try
            {
                ISet<Guid> moved = Adapter.Apply(selected, Texts.Get("UndoLabel"));
                Log.Write($"Pull: {selected.Length} rows, {moved.Count} moved tasks");
                if (moved.Count == 0)
                {
                    Plan = Adapter.Read();
                    FillGrid(ShowChanges);
                    Message = Texts.Count("Pulled", selected.Length);
                    return;
                }

                var culprits = new HashSet<Guid>(PullDiff.FindCulprits(selected, moved));
                foreach (DataGridViewRow line in Grid.Rows)
                {
                    if (culprits.Contains(((PullItem)line.Tag).TaskGuid))
                    {
                        line.Cells["Selected"].Value = false;
                        line.Cells["Warning"].Value = Texts.Get("WouldMoveDates");
                    }
                }

                Message = Texts.Count("PullUndone", culprits.Count);
            }
            catch (Exception error)
            {
                Log.Write(error);
                Message = error.Message;
            }

            UpdateButtons();
        }
    }
}
