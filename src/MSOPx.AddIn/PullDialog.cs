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
        private IReadOnlyList<PullChange> _changes;
        private IReadOnlyList<RenamedPerson> _renamed;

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
            Adapter.ReadsCosts = NeedsTimeEntries;
            UpdateButtons();
            _apply.Click += async (s, e) => await RunAsync(ApplyAsync);
            _showOutside.CheckedChanged += (s, e) => FillGrid(ShowMissing);
            _selectNew.Click += (s, e) => FillGrid(() => SelectLines(Grid.Rows.Cast<DataGridViewRow>()
                .Where(l => l.Tag is ImportRow row && row.SelectedByDefault), true));
            Grid.CellValueChanged += (s, e) => SelectRelated(e.RowIndex);
        }

        protected override bool NeedsTimeEntries => Settings.Sync?.EarnedValue == true;

        protected override bool OffersPeople => true;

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
                _apply.Enabled = idle && _items != null && (SelectedRows<PullItem>().Any() || SelectedRows<PullChange>().Any()
                    || SelectedRows<ImportRow>().Any() || SelectedRows<RenamedPerson>().Any() || PlannedPeople.Count > 0);
            }
        }

        protected override void ShowChanges()
        {
            _items = PullDiff.Compute(Plan, Remote, Settings.Sync, Options);
            _changes = PullDiff.ComputeChanges(Plan, Remote, Options);
            Dictionary<Guid, PullItem> items = _items.ToDictionary(i => i.TaskGuid);
            ILookup<Guid, PullChange> changes = _changes.ToLookup(c => c.Task.Guid);
            Grid.Rows.Clear();
            _renamed = Remote.Assignees == null || !Settings.Sync.IsSynced(PlanField.Assignee) ? new RenamedPerson[0]
                : RenamedPeople.Compute(Remote.Assignees, Plan.Resources, Settings.Assignees, PersonNames, ListSeparator);
            foreach (RenamedPerson person in _renamed)
            {
                DataGridViewRow line = AddRow(person, true);
                line.Cells["Selected"].Value = person.SelectedByDefault;
                line.Cells["Task"].Value = Texts.Format("ResourceRow", person.OldName);
                line.Cells["InPlan"].Value = Texts.Get("Setting_Name") + ": " + person.OldName;
                line.Cells["Old"].Value = Texts.Get("Setting_Name") + ": " + person.NewName;
                line.Cells["Warning"].Value = person.SelectedByDefault ? "" : Texts.Get("OwnResourceName");
            }

            foreach (PlanTask task in Plan.Tasks)
            {
                foreach (PullChange change in changes[task.Guid])
                {
                    ShowChange(change);
                }

                if (items.TryGetValue(task.Guid, out PullItem item))
                {
                    DataGridViewRow line = AddRow(item, item.HasChanges);
                    line.Cells["Task"].Value = task.Name;
                    line.Cells["InPlan"].Value = Describe(item, item.OldPercent, item.OldStatus, item.OldSpentHours, item.OldCost,
                        item.OldPhysicalPercent);
                    line.Cells["Old"].Value = Describe(item, item.NewPercent, item.NewStatus, item.NewSpentHours, item.NewCost,
                        item.NewPhysicalPercent);
                    line.Cells["Warning"].Value = Lines(new[]
                    {
                        item.Obstacle == null ? null : Texts.Format("Cost_" + item.Obstacle, item.ObstacleHours),
                        item.RepeatsEarnedValue ? Texts.Get("EarnedValueAgain") : null,
                    }.Where(l => l != null));
                }
            }

            _missing = ImportPlan.ComputeMissing(Plan, Remote, Settings.Types, MilestoneTypes, Options);
            string[] extra = _missing.Rows.Where(r => r.IsExtra).GroupBy(r => r.Reason).OrderBy(g => g.Key)
                .Select(g => Texts.Format("Outside_" + g.Key, g.Count())).ToArray();
            _showOutside.Text = Texts.Format("ShowOutside", string.Join(", ", extra));
            _showOutside.Visible = extra.Length > 0;
            _selectNew.Visible = _missing.Rows.Any(r => r.SelectedByDefault);
            ShowMissing();

            int count = _items.Count(i => i.HasChanges) + _changes.Count + _renamed.Count;
            int notSelected = _changes.Count(c => !c.SelectedByDefault) + _renamed.Count(r => !r.SelectedByDefault);
            Message = count == 0
                ? Texts.Get(PullDiff.HasLinkedTasks(Plan, Remote) ? "NothingToPull" : "NothingLinked")
                : Texts.Count("PullFound", count) + (notSelected > 0 ? " " + Texts.Count("PullNotSelected", notSelected) : "")
                    + (_items.Any(i => i.OldPercent != i.NewPercent) ? Environment.NewLine + Texts.Get("ProgressMeaning") : "");
            int added = _missing.Rows.Count(r => r.Reason == SyncAction.NewInOpenProject);
            Message += (added > 0 ? Environment.NewLine + Texts.Count("NewNotInPlan", added) : "") + PeopleNote()
                + SettingsNote(f => f != PlanField.Type && f != PlanField.Relations);
            if (NeedsTimeEntries)
            {
                Message += string.Concat(EarnedValueCheck.Compute(Plan, Remote, Options)
                    .Select(i => Environment.NewLine + Texts.Count("Earned_" + i.Key, i.Value)));
            }
        }

        private void ShowChange(PullChange change)
        {
            PlanTask task = change.Task;
            RemoteWorkPackage wp = change.WorkPackage;
            string inPlan, inOpenProject;
            switch (change.Field)
            {
                case PlanField.Name:
                    (inPlan, inOpenProject) = (task.Name, change.NewName);
                    break;
                case PlanField.Outline:
                    RemoteWorkPackage parent = Remote.WorkPackages.FirstOrDefault(w => w.Id == wp.ParentId);
                    inPlan = Plan.Tasks.FirstOrDefault(t => t.Guid == task.ParentGuid)?.Name;
                    inOpenProject = parent == null ? null : parent.Subject + " (#" + parent.Id + ")";
                    break;
                case PlanField.Dates:
                    inPlan = Days(task.Start, task.Finish);
                    inOpenProject = Days(change.NewStart, change.NewFinish);
                    break;
                case PlanField.Effort:
                    inPlan = Texts.Format("Hours", task.WorkMinutes / 60);
                    inOpenProject = Texts.Format("Hours", change.NewHours ?? 0);
                    break;
                default:
                    inPlan = string.Join(", ", task.Assignments.Select(a => Plan.Resources.TryGetValue(a.ResourceGuid, out string name) ? name : "?"));
                    inOpenProject = wp.AssigneeName;
                    break;
            }

            string label = Texts.Get("Setting_" + change.Field) + ": ";
            DataGridViewRow line = AddRow(change, change.CanApply);
            if (change.CanApply)
            {
                line.Cells["Selected"].Value = change.SelectedByDefault;
            }

            line.Cells["Task"].Value = task.Name;
            line.Cells["InPlan"].Value = label + (string.IsNullOrEmpty(inPlan) ? "–" : inPlan);
            line.Cells["Old"].Value = label + (string.IsNullOrEmpty(inOpenProject) ? "–" : inOpenProject);
            line.Cells["Warning"].Value = Lines(new[]
            {
                change.Obstacle == null ? null : Texts.Get("Obstacle_" + change.Obstacle),
                change.CanApply && change.IsConflict ? Texts.Get("ChangedInPlanToo") : null,
                change.CanApply && change.AddsEffort ? Texts.Get("AddsEffort") : null,
                change.CanApply && change.Field == PlanField.Dates ? Texts.Get("DatesMeaning") : null,
            }.Where(l => l != null));
        }

        private static string Days(DateTime? start, DateTime? finish) =>
            start == null && finish == null ? null
            : start?.Date == finish?.Date ? start.Value.ToShortDateString()
            : (start?.ToShortDateString() ?? "?") + " – " + (finish?.ToShortDateString() ?? "?");

        private string Describe(PullItem item, int percent, string status, double? spent, decimal? cost, int? physicalPercent)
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

            if (item.NewCosts != null)
            {
                lines.Add(Texts.Format("ActualCost", cost, Adapter.CurrencySymbol));
            }

            if (item.NewPhysicalPercent != null)
            {
                lines.Add(Texts.Format("PhysicalProgress", physicalPercent?.ToString() ?? "–"));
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
                    Days(row.Start, row.Finish),
                    row.EstimatedHours == null ? null : Texts.Format("Hours", row.EstimatedHours),
                }.Where(l => l != null));
                line.Cells["Warning"].Value = Lines(row.Notices.Select(n => Texts.Get("Import_" + n)));
            }
        }

        private Task ApplyAsync(CancellationToken cancellation)
        {
            PullItem[] items = SelectedRows<PullItem>().ToArray();
            PullChange[] changes = SelectedRows<PullChange>().ToArray();
            RenamedPerson[] renamed = SelectedRows<RenamedPerson>().ToArray();
            int selected = items.Length + changes.Length + renamed.Length;
            IReadOnlyList<ImportRow> rows = _missing.Importable(SelectedRows<ImportRow>().Select(r => r.WorkPackage.Id));
            PullResult Apply(bool mayPush)
            {
                Message = Texts.Get(rows.Count > 0 ? "Importing" : "PleaseWait");
                Refresh();
                Stopwatch watch = Stopwatch.StartNew();
                PullResult run = Adapter.Apply(items, changes, _missing, rows, PlannedPeople, renamed, mayPush,
                    Texts.Get("UndoLabel"));
                Log.Write($"Pull: {items.Length} rows, {changes.Length} changes, {rows.Count} new, {run.Rejected.Count} rejected, "
                    + $"{run.Pushed.Count} pushed, {run.LinksLeftOut} links left out, {watch.ElapsedMilliseconds} ms");
                return run;
            }

            PullResult result = Apply(false);
            if (result.Pushed.Count > 0)
            {
                if (MessageBox.Show(this, Question(result.Pushed), "MSOPx", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                {
                    Message = Texts.Get("NothingTaken");
                    return Task.CompletedTask;
                }

                result = Apply(true);
            }

            if (result.Rejected.Count > 0)
            {
                Reject(result.Rejected);
                return Task.CompletedTask;
            }

            Plan = Adapter.Read();
            SavePeople(result.People);
            foreach (RenamedPerson person in renamed)
            {
                PersonNames.Note(person.Person);
            }

            if (renamed.Length > 0)
            {
                SaveNames();
            }

            ShowTable(false);
            var message = new List<string>();
            if (result.People.Count > 0)
            {
                message.Add(Texts.Count("ResourcesAdded", result.People.Count));
            }

            if (result.Import == null)
            {
                message.Add(selected > 0 ? Texts.Count("Pulled", selected) : Texts.Get("UndoHint"));
            }
            else
            {
                message.Add(Describe(Texts.Count("TasksAdded", result.Import.Created), result.Import)
                    + (result.LinksLeftOut > 0 ? " " + Texts.Count("LinksLeftOut", result.LinksLeftOut) : ""));
                message.Add((selected > 0 ? Texts.Count("ChangesTaken", selected) + " " : "") + Texts.Get("UndoHint"));
                message.Add(Texts.Get("ImportSave"));
            }

            Message = Lines(message);
            return Task.CompletedTask;
        }

        private static string Question(IReadOnlyList<PlanMove> moves)
        {
            const int Shown = 12;
            IEnumerable<string> lines = moves.Take(Shown).Select(m =>
                $"• {m.Name}: {Days(m.OldStart, m.OldFinish)}  →  {Days(m.NewStart, m.NewFinish)}");
            string more = moves.Count > Shown ? Environment.NewLine + Texts.Format("AndMore", moves.Count - Shown) : "";
            return Texts.Count("PushQuestion", moves.Count) + Environment.NewLine + Environment.NewLine + Lines(lines) + more
                + Environment.NewLine + Environment.NewLine + Texts.Get("PushTake");
        }

        /// <summary>Clears the rows that prevented taking over, so that the user can go on with the others.</summary>
        private void Reject(IReadOnlyDictionary<object, string> reasons)
        {
            FillGrid(() =>
            {
                foreach (DataGridViewRow line in Grid.Rows.Cast<DataGridViewRow>().Where(l => reasons.ContainsKey(l.Tag)))
                {
                    line.Cells["Selected"].Value = false;
                    line.Cells["Warning"].Value = Texts.Get(reasons[line.Tag]);
                }
            });
            Message = Texts.Count("PullUndone", reasons.Count);
        }
    }
}
