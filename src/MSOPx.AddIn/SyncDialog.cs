using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using MSOPx.Core;
using MSOPx.OpenProject;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>Shows all changes and sends the selected ones. Nothing is written before the user clicks "Send".</summary>
    internal sealed class SyncDialog : CompareDialog
    {
        private readonly CheckBox _showOutside;
        private readonly Button _selectAll;
        private readonly Button _unlink;
        private readonly Button _pullFirst;
        private readonly Button _send;
        private int _changedInOpenProject;
        private SyncPlan _syncPlan;
        private IReadOnlyList<PreviewRow> _rows = new PreviewRow[0];
        private Dictionary<int, string> _userNames = new Dictionary<int, string>();

        /// <summary>The user wants to take over the changes made in OpenProject first. Nothing was sent.</summary>
        public const DialogResult PullFirstResult = DialogResult.Retry;

        public SyncDialog(MSProject.Project project, ConnectionSettings settings, string token)
            : this(project, settings, token, new CheckBox { Name = "ShowOutside", AutoSize = true, Visible = false },
                new Button { Name = "SelectAll", Text = Texts.Get("SelectAll"), AutoSize = true, Visible = false },
                new Button { Name = "Unlink", Text = Texts.Get("Unlink"), AutoSize = true },
                new Button { Name = "PullFirst", Text = Texts.Get("PullFirst"), AutoSize = true, Visible = false },
                new Button { Name = "Send", Text = Texts.Get("Send"), AutoSize = true })
        {
        }

        private SyncDialog(MSProject.Project project, ConnectionSettings settings, string token, CheckBox showOutside,
            Button selectAll, Button unlink, Button pullFirst, Button send)
            : base(project, settings, token, "SendTitle", true,
                new[] { ("Action", 12), ("Task", 22), ("Old", 20), ("New", 22), ("Warning", 24), ("Result", 20) },
                showOutside, selectAll, unlink, pullFirst, send)
        {
            _showOutside = showOutside;
            _selectAll = selectAll;
            _unlink = unlink;
            _pullFirst = pullFirst;
            _send = send;
            Grid.Columns["Result"].Visible = false;
            UpdateButtons();
            _send.Click += async (s, e) => await RunAsync(SendAsync);
            _pullFirst.Click += (s, e) => DialogResult = PullFirstResult;
            _unlink.Click += (s, e) => Unlink();
            _selectAll.Click += (s, e) => FillGrid(SelectAllRows);
            _showOutside.CheckedChanged += (s, e) => FillGrid(ShowOutside);
        }

        protected override void ClearChanges()
        {
            _syncPlan = null;
            _rows = new PreviewRow[0];
            _showOutside.Visible = _selectAll.Visible = false;
        }

        protected override void UpdateActions(bool idle)
        {
            if (_send != null)
            {
                _showOutside.Enabled = idle;
                _selectAll.Enabled = idle && _syncPlan != null;
                _pullFirst.Enabled = idle;
                _pullFirst.Visible = _syncPlan != null && _changedInOpenProject > 0;
                _unlink.Enabled = idle && MissingRows().Any();
                _send.Enabled = idle && _syncPlan != null
                    && (SelectedRows<PreviewRow>().Any() || _syncPlan.StateUpdates.Count > 0);
            }
        }

        protected override void ShowChanges()
        {
            _syncPlan = SyncDiff.Compute(Plan, Remote, Settings.Types, Options);
            _userNames = Remote.WorkPackages.Where(w => w.AssigneeId != null).GroupBy(w => w.AssigneeId.Value)
                .ToDictionary(g => g.Key, g => g.First().AssigneeName);
            foreach (RemotePrincipal user in Remote.Assignees ?? new List<RemotePrincipal>())
            {
                _userNames[user.Id] = user.Name;
            }

            _rows = Preview.Build(Plan, _syncPlan);
            PreviewRow[] rows = _rows.Where(r => !r.IsOutsidePlan).ToArray();
            Grid.Rows.Clear();
            Grid.Columns["Result"].Visible = false;
            foreach (PreviewRow row in rows)
            {
                DataGridViewRow line = AddRow(row, row.CanSelect);
                if (row.CanSelect)
                {
                    line.Cells["Selected"].Value = row.SelectedByDefault;
                }

                line.Cells["Action"].Value = Texts.Action(row);
                line.Cells["Task"].Value = row.Title;
                line.Cells["Warning"].Value = Lines(row.Warnings.Select(Texts.Of).Distinct());
                if (row.Relation != null)
                {
                    line.Cells["New"].Value = Texts.Format("Relation_" + row.Relation.Type, row.PredecessorTitle, row.Relation.Lag);
                }
                else if (row.Item != null)
                {
                    bool isNew = row.Item.Action == SyncAction.Create;
                    FieldChange[] changes = row.Item.Changes.Where(c => IsWorthShowing(row.Item, c)).ToArray();
                    line.Cells["Old"].Value = isNew ? "" : Lines(changes.Select(c => FieldText(row.Item, c, c.OldValue)));
                    line.Cells["New"].Value = Lines(changes.Select(c => NewText(row.Item, c)));
                }

                if (row.Item?.Action == SyncAction.Conflict || row.Item?.Action == SyncAction.RemoteMissing)
                {
                    line.Cells["Action"].Style.Font = new Font(Font, FontStyle.Bold);
                }
            }

            string[] outside = _rows.Where(r => r.IsOutsidePlan).GroupBy(r => r.Item.Action)
                .Select(g => Texts.Format("Outside_" + g.Key, g.Count())).ToArray();
            _showOutside.Text = Texts.Format("ShowOutside", string.Join(", ", outside));
            _showOutside.Visible = outside.Length > 0;
            ShowOutside();

            int writing = rows.Count(r => r.CanSelect), takenOver = rows.Count(r => r.CanSelect && !r.SelectedByDefault);
            _selectAll.Visible = takenOver > 0;
            _changedInOpenProject = PullDiff.CountToPullFirst(Plan, Remote, Options);
            Message = (_changedInOpenProject > 0 ? Texts.Count("ChangedInOpenProject", _changedInOpenProject) + Environment.NewLine : "")
                + (writing > 0 ? Texts.Count("ChangesFound", writing)
                    : Texts.Get(rows.Length > 0 ? "OnlyNotices" : "NoChanges"))
                + (takenOver > 0 ? Environment.NewLine + Texts.Count("TakenOver", takenOver) : "")
                + SettingsNote(f => f != PlanField.Progress && f != PlanField.Status);
        }

        /// <summary>Adds or removes the rows at the end. The other rows keep their selection and results.</summary>
        private void ShowOutside()
        {
            while (Grid.Rows.Count > 0 && ((PreviewRow)Grid.Rows[Grid.Rows.Count - 1].Tag).IsOutsidePlan)
            {
                Grid.Rows.RemoveAt(Grid.Rows.Count - 1);
            }

            foreach (PreviewRow row in _rows.Where(r => r.IsOutsidePlan && _showOutside.Checked))
            {
                DataGridViewRow line = AddRow(row, false);
                line.Cells["Action"].Value = Texts.Action(row);
                line.Cells["Task"].Value = row.Title;
                line.Cells["Old"].Value = "#" + row.Item.WorkPackageId;
                line.Cells["Warning"].Value = row.Item.Action == SyncAction.NewInOpenProject ? Texts.Get("NewHint") : "";
            }
        }

        private void SelectAllRows()
        {
            foreach (DataGridViewRow line in Grid.Rows)
            {
                if (((PreviewRow)line.Tag).CanSelect)
                {
                    line.Cells["Selected"].Value = true;
                }
            }
        }

        /// <summary>Leaves out what goes without saying.</summary>
        private bool IsWorthShowing(SyncItem item, FieldChange change)
        {
            if (change.Field == SyncField.StartDate && _syncPlan.Desired[item.TaskGuid.Value].IsMilestone)
            {
                return false;
            }

            return item.Action != SyncAction.Create || change.Field == SyncField.Type || change.Field == SyncField.StartDate
                || change.Field == SyncField.DueDate || change.Field == SyncField.EstimatedTime
                || change.Field == SyncField.PercentageDone || change.Field == SyncField.Assignee || (change.Field == SyncField.Parent && NewParent(item) != null);
        }

        /// <summary>Name of the parent in the plan, null at the top level.</summary>
        private string NewParent(SyncItem item)
        {
            DesiredWorkPackage desired = _syncPlan.Desired[item.TaskGuid.Value];
            Guid? guid = desired.ParentTaskGuid;
            if (guid == null && desired.ParentId is int id)
            {
                guid = _syncPlan.LinkedIds.Where(p => p.Value == id).Select(p => (Guid?)p.Key).FirstOrDefault();
            }

            return guid == null ? null : Plan.Tasks.Single(t => t.Guid == guid).Name;
        }

        private string NewText(SyncItem item, FieldChange change)
        {
            string parent = change.Field == SyncField.Parent ? NewParent(item) : null;
            return parent != null ? Texts.Get("Field_Parent") + ": " + parent : FieldText(item, change, change.NewValue);
        }

        private string FieldText(SyncItem item, FieldChange change, string value)
        {
            bool isDate = change.Field == SyncField.DueDate && _syncPlan.Desired[item.TaskGuid.Value].IsMilestone;
            return Texts.Get(isDate ? "Field_Date" : "Field_" + change.Field) + ": " + Texts.Value(change.Field, value, TypeNames, _userNames);
        }

        private async Task SendAsync(CancellationToken cancellation)
        {
            IsWriting = true;
            PreviewRow[] selected = SelectedRows<PreviewRow>().ToArray();
            var progress = new UiProgress(p => ShowProgress("Sending", p.Done, p.Total, cancellation));

            SyncPlan syncPlan = _syncPlan;
            _syncPlan = null;
            SendReport report = await new PlanSender(Client, Project, Adapter).SendAsync(Plan, Remote, syncPlan,
                selected.Where(r => r.Item != null).Select(r => r.Item).ToList(),
                selected.Where(r => r.Relation != null).Select(r => r.Relation).ToList(), progress, cancellation);
            Adapter.SaveLedger();
            Log.Write("Sent: " + string.Join(", ", report.Results.GroupBy(r => r.Status).Select(g => g.Key + " " + g.Count()))
                + $"; complete {report.IsComplete}, cancelled {report.WasCancelled}, not restored {report.RestoreErrors.Count}");
            Stopwatch watch = Stopwatch.StartNew();
            FillGrid(() => ShowReport(report));
            Log.Write($"Results shown: {watch.ElapsedMilliseconds} ms");
        }

        private void ShowReport(SendReport report)
        {
            Dictionary<object, SendResult> results = report.Results.ToDictionary(r => (object)r.Item ?? r.Relation);
            foreach (DataGridViewRow line in Grid.Rows)
            {
                var row = (PreviewRow)line.Tag;
                object key = (object)row.Item ?? row.Relation;
                string text = key != null && results.TryGetValue(key, out SendResult result) ? Texts.Of(result)
                    : row.CanSelect ? Texts.Get("Status_NotSelected") : "";
                if (row.Item?.TaskGuid is Guid guid && report.RestoreErrors.ContainsKey(guid))
                {
                    text += Environment.NewLine + Texts.Get("RestoreFailed");
                }

                line.Cells["Result"].Value = text;
                if (row.CanSelect)
                {
                    line.Cells["Selected"].Value = false;
                }
            }

            Grid.Columns["Result"].Visible = true;
            int sent = report.Results.Count(r => r.Status == SendStatus.Sent || r.Status == SendStatus.SentWithDeviations);
            string message = Texts.Format(report.Results.Count == 1 ? "SendSummary_One" : "SendSummary", sent, report.Results.Count);
            if (report.StoppedBy != null)
            {
                message += " " + Texts.Of(report.StoppedBy);
            }
            else if (report.WasCancelled)
            {
                message += " " + Texts.Get("Cancelled");
            }

            if (report.RestoreErrors.Count > 0)
            {
                message += " " + Texts.Count("RestoreFailedCount", report.RestoreErrors.Count);
            }

            Message = message + " " + Texts.Get(report.IsComplete ? "SavePlan" : "CompareAgain");
        }

        private void Unlink()
        {
            foreach (PreviewRow row in MissingRows().ToArray())
            {
                Adapter.Unlink(row.TaskGuid.Value);
                PlanTask task = Plan.Tasks.Single(t => t.Guid == row.TaskGuid);
                task.WorkPackageIdText = task.SyncStateText = "";
            }

            FillGrid(ShowChanges);
        }

        private IEnumerable<PreviewRow> MissingRows() => _syncPlan == null
            ? Enumerable.Empty<PreviewRow>()
            : Grid.SelectedRows.Cast<DataGridViewRow>().Select(l => l.Tag as PreviewRow)
                .Where(r => r?.Item?.Action == SyncAction.RemoteMissing);
    }
}
