using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using MSOPx.Core;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>
    /// Shows status, progress and spent time from OpenProject and the work packages without a task, and takes over the
    /// selected rows.
    /// </summary>
    internal sealed class PullDialog : CompareDialog
    {
        private readonly CheckBox _showOutside;
        private readonly Button _selectNew;
        private readonly Button _apply;
        private ImportPlan _missing;
        private IReadOnlyList<PullItem> _items;

        public PullDialog(MSProject.Project project, ConnectionSettings settings, string token)
            : this(project, settings, token, new CheckBox { Name = "ShowOutside", AutoSize = true, Visible = false },
                new Button { Name = "SelectNew", Text = Texts.Get("SelectNew"), AutoSize = true, Visible = false },
                new Button { Name = "Apply", Text = Texts.Get("Apply"), AutoSize = true })
        {
        }

        private PullDialog(MSProject.Project project, ConnectionSettings settings, string token, CheckBox showOutside,
            Button selectNew, Button apply)
            : base(project, settings, token, "PullTitle", true,
                new[] { ("Task", 30), ("InPlan", 20), ("Old", 20), ("Warning", 30) }, showOutside, selectNew, apply)
        {
            _showOutside = showOutside;
            _selectNew = selectNew;
            _apply = apply;
            UpdateButtons();
            _apply.Click += async (s, e) => await RunAsync(ApplyAsync);
            _showOutside.CheckedChanged += (s, e) => FillGrid(ShowMissing);
            _selectNew.Click += (s, e) => FillGrid(() => SelectLines(Grid.Rows.Cast<DataGridViewRow>()
                .Where(l => l.Tag is ImportRow row && row.SelectedByDefault), true));
            Grid.CellValueChanged += (s, e) => SelectRelated(e.RowIndex);
        }

        protected override void ClearChanges()
        {
            _items = null;
            _missing = null;
            _showOutside.Visible = _selectNew.Visible = false;
        }

        protected override void UpdateActions(bool idle)
        {
            if (_apply != null)
            {
                _showOutside.Enabled = _selectNew.Enabled = idle && _missing != null;
                _apply.Enabled = idle && _items != null && (SelectedRows<PullItem>().Any() || SelectedRows<ImportRow>().Any());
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

            _missing = ImportPlan.ComputeMissing(Plan, Remote, Settings.Types, MilestoneTypes);
            string[] extra = _missing.Rows.Where(r => r.IsExtra).GroupBy(r => r.Reason).OrderBy(g => g.Key)
                .Select(g => Texts.Format("Outside_" + g.Key, g.Count())).ToArray();
            _showOutside.Text = Texts.Format("ShowOutside", string.Join(", ", extra));
            _showOutside.Visible = extra.Length > 0;
            _selectNew.Visible = _missing.Rows.Any(r => r.SelectedByDefault);
            ShowMissing();

            Message = _items.Count == 0
                ? Texts.Get(PullDiff.HasLinkedTasks(Plan, Remote) ? "NothingToPull" : "NothingLinked")
                : Texts.Count("PullFound", _items.Count) + Environment.NewLine + Texts.Get("ProgressMeaning");
            int added = _missing.Rows.Count(r => r.Reason == SyncAction.NewInOpenProject);
            Message += (added > 0 ? Environment.NewLine + Texts.Count("NewNotInPlan", added) : "") + SettingsNote(f => f == PlanField.Progress || f == PlanField.Status);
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

        /// <summary>Adds the rows for work packages without a task at the end, keeping what is selected.</summary>
        private void ShowMissing()
        {
            var selected = new HashSet<int>(SelectedRows<ImportRow>().Select(r => r.WorkPackage.Id));
            while (Grid.Rows.Count > 0 && Grid.Rows[Grid.Rows.Count - 1].Tag is ImportRow)
            {
                Grid.Rows.RemoveAt(Grid.Rows.Count - 1);
            }

            foreach (ImportRow row in _missing.Rows.Where(r => !r.IsExtra || _showOutside.Checked))
            {
                DataGridViewRow line = AddRow(row, true);
                line.Cells["Selected"].Value = selected.Contains(row.WorkPackage.Id);
                line.Cells["Task"].Value = new string(' ', (row.Level - 1) * 4) + row.Name;
                string place = row.ParentTaskGuid is Guid parent
                    ? Texts.Format("PlacedBelow", Plan.Tasks.First(t => t.Guid == parent).Name) : null;
                line.Cells["InPlan"].Value = Lines(new[] { Texts.Get("Action_" + row.Reason), place }.Where(l => l != null));
                line.Cells["Old"].Value = Lines(new[]
                {
                    (TypeNames.TryGetValue(row.WorkPackage.TypeId, out string type) ? type + " " : "") + "#" + row.WorkPackage.Id,
                    row.Start == null ? null : row.Start == row.Finish ? row.Start.Value.ToShortDateString()
                        : row.Start.Value.ToShortDateString() + " – " + row.Finish.Value.ToShortDateString(),
                }.Where(l => l != null));
                line.Cells["Warning"].Value = Lines(row.Notices.Select(n => Texts.Get("Import_" + n)));
            }
        }

        private Task ApplyAsync(CancellationToken cancellation)
        {
            PullItem[] selected = SelectedRows<PullItem>().ToArray();
            IReadOnlyList<ImportRow> rows = _missing.Importable(SelectedRows<ImportRow>().Select(r => r.WorkPackage.Id));
            if (rows.Count > 0)
            {
                Message = Texts.Get("Importing");
                Refresh();
            }

            Stopwatch watch = Stopwatch.StartNew();
            PullResult result = Adapter.Apply(selected, _missing, rows, Texts.Get("UndoLabel"));
            Log.Write($"Pull: {selected.Length} rows, {result.Moved.Count} moved tasks, {rows.Count} new, "
                + $"{result.Culprits.Count} culprits, {result.LinksLeftOut} links left out, {watch.ElapsedMilliseconds} ms");
            if (result.Moved.Count > 0)
            {
                var culprits = new HashSet<Guid>(PullDiff.FindCulprits(selected, result.Moved));
                Reject(tag => tag is PullItem item && culprits.Contains(item.TaskGuid), "WouldMoveDates");
                return Task.CompletedTask;
            }

            if (result.Culprits.Count > 0)
            {
                Reject(tag => result.Culprits.Contains(tag), "WouldMoveOthers");
                return Task.CompletedTask;
            }

            Plan = Adapter.Read();
            FillGrid(ShowChanges);
            var message = new List<string>();
            if (result.Import == null)
            {
                message.Add(Texts.Count("Pulled", selected.Length));
            }
            else
            {
                message.Add(Describe(Texts.Count("TasksAdded", result.Import.Created), result.Import)
                    + (result.LinksLeftOut > 0 ? " " + Texts.Count("LinksLeftOut", result.LinksLeftOut) : ""));
                message.Add((selected.Length > 0 ? Texts.Count("ChangesTaken", selected.Length) + " " : "") + Texts.Get("UndoHint"));
                message.Add(Texts.Get("ImportSave"));
            }

            Message = Lines(message);
            return Task.CompletedTask;
        }

        /// <summary>Clears the rows that prevented taking over, so that the user can go on with the others.</summary>
        private void Reject(Func<object, bool> isCulprit, string reason)
        {
            int count = 0;
            FillGrid(() =>
            {
                foreach (DataGridViewRow line in Grid.Rows.Cast<DataGridViewRow>().Where(l => isCulprit(l.Tag)))
                {
                    line.Cells["Selected"].Value = false;
                    line.Cells["Warning"].Value = Texts.Get(reason);
                    count++;
                }
            });
            Message = Texts.Count("PullUndone", count);
        }
    }
}
