using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using MSOPx.Core;
using MSOPx.OpenProject;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>Creates tasks from the work packages of OpenProject in an empty plan.</summary>
    internal sealed class ImportDialog : CompareDialog
    {
        private readonly Button _selectAll;
        private readonly Button _import;
        private ImportPlan _plan;

        public ImportDialog(MSProject.Project project, ConnectionSettings settings, string token)
            : this(project, settings, token,
                new Button { Name = "SelectAll", Text = Texts.Get("SelectAll"), AutoSize = true },
                new Button { Name = "Import", Text = Texts.Get("Import"), AutoSize = true })
        {
        }

        private ImportDialog(MSProject.Project project, ConnectionSettings settings, string token, Button selectAll, Button import)
            : base(project, settings, token, "ImportTitle", true,
                new[] { ("Task", 38), ("Type", 12), ("Start", 11), ("Finish", 11), ("Warning", 38) }, null, selectAll, import)
        {
            _selectAll = selectAll;
            _import = import;
            UpdateButtons();
            _selectAll.Click += (s, e) => FillGrid(() => Select(Grid.Rows.Cast<DataGridViewRow>(), true));
            _import.Click += async (s, e) => await RunAsync(ImportAsync);
            Grid.CellValueChanged += (s, e) => SelectRelated(e.RowIndex);
        }

        protected override void ClearChanges() => _plan = null;

        protected override void UpdateActions(bool idle)
        {
            if (_import != null)
            {
                _selectAll.Enabled = idle && _plan != null;
                _import.Enabled = idle && _plan != null && SelectedRows<ImportRow>().Any();
            }
        }

        protected override void ShowChanges()
        {
            Grid.Rows.Clear();
            if (Plan.Tasks.Count > 0)
            {
                _plan = null;
                Message = Texts.Get("PlanNotEmpty");
                return;
            }

            _plan = ImportPlan.Compute(Remote, Settings.Types, MilestoneTypes);
            foreach (ImportRow row in _plan.Rows)
            {
                DataGridViewRow line = AddRow(row, true);
                line.Cells["Selected"].Value = row.SelectedByDefault;
                line.Cells["Task"].Value = new string(' ', (row.Level - 1) * 4) + row.Name;
                line.Cells["Type"].Value = TypeNames.TryGetValue(row.WorkPackage.TypeId, out string type) ? type : "";
                line.Cells["Start"].Value = row.WorkPackage.StartDate?.ToShortDateString();
                line.Cells["Finish"].Value = row.WorkPackage.DueDate?.ToShortDateString();
                line.Cells["Warning"].Value = Lines(row.Notices.Select(n => Texts.Get("Import_" + n)));
            }

            Message = _plan.Rows.Count == 0 ? Texts.Get("NothingToImport")
                : Texts.Count("ImportFound", _plan.Rows.Count, _plan.Rows.Count(r => r.SelectedByDefault))
                    + Environment.NewLine + Texts.Get("ImportMeaning");
        }

        /// <summary>A child needs its parents, so they are selected and cleared together.</summary>
        private void SelectRelated(int index)
        {
            if (IsFilling || index < 0 || !(Grid.Rows[index].Tag is ImportRow changed))
            {
                return;
            }

            bool selected = Grid.Rows[index].Cells["Selected"].Value is true;
            var related = new List<DataGridViewRow>();
            int level = changed.Level;
            for (int i = index + (selected ? -1 : 1); i >= 0 && i < Grid.Rows.Count; i += selected ? -1 : 1)
            {
                int other = ((ImportRow)Grid.Rows[i].Tag).Level;
                if (!selected && other <= level)
                {
                    break;
                }

                if (!selected || other < level)
                {
                    related.Add(Grid.Rows[i]);
                    level = selected ? other : level;
                }
            }

            FillGrid(() => Select(related, selected));
        }

        private static void Select(IEnumerable<DataGridViewRow> lines, bool selected)
        {
            foreach (DataGridViewRow line in lines)
            {
                line.Cells["Selected"].Value = selected;
            }
        }

        private async Task ImportAsync(CancellationToken cancellation)
        {
            IsWriting = true;
            IReadOnlyList<ImportRow> rows = _plan.Importable(SelectedRows<ImportRow>().Select(r => r.WorkPackage.Id));
            Stopwatch watch = Stopwatch.StartNew();
            ImportResult result = Adapter.Import(_plan, rows, Texts.Get("ImportUndoLabel"));
            Log.Write($"Import: {result.Created} tasks, {result.Manual} manual, {result.Deviating} deviating, "
                + $"{result.FailedLinks} links refused, {watch.ElapsedMilliseconds} ms");
            _plan = null;
            Grid.Rows.Clear();

            string message = Texts.Count("Imported", result.Created);
            if (result.Manual > 0)
            {
                message += " " + Texts.Count("ImportedManually", result.Manual);
            }

            if (result.Deviating > 0)
            {
                message += " " + Texts.Count("ImportDeviating", result.Deviating);
            }

            if (result.FailedLinks > 0)
            {
                message += " " + Texts.Count("ImportLinksRefused", result.FailedLinks);
            }

            bool linked = false;
            try
            {
                linked = await LinkAsync(cancellation);
            }
            catch (OpenProjectException error)
            {
                message += " " + Texts.Of(error);
            }

            Message = message + Environment.NewLine + Texts.Get(linked ? "ImportSave" : "ImportNotLinked");
        }

        /// <summary>Marks the work packages with the GUIDs of their new tasks. If interrupted, sending completes it.</summary>
        private async Task<bool> LinkAsync(CancellationToken cancellation)
        {
            // Also after cancelling: the tasks exist now, and the sender stops by itself.
            await ReadBothAsync(CancellationToken.None);
            SyncPlan sync = SyncDiff.Compute(Plan, Remote, Settings.Types, Options);
            SyncItem[] items = sync.Items.Where(i => i.IsLinkOnly).ToArray();
            Progress.Style = ProgressBarStyle.Blocks;
            var progress = new UiProgress(p =>
            {
                Progress.Maximum = Math.Max(p.Total, 1);
                Progress.Value = p.Done;
                if (!cancellation.IsCancellationRequested)
                {
                    Message = Texts.Format("Linking", p.Done, p.Total);
                }
            });
            SendReport report = await new PlanSender(Client, Project, new NoStore()).SendAsync(Plan, Remote, sync, items,
                new RelationItem[0], progress, cancellation);
            Log.Write($"Linked: {report.Results.Count(r => r.Status == SendStatus.Sent)} of {items.Length}, complete {report.IsComplete}");
            return report.IsComplete;
        }

        /// <summary>
        /// The import has already stored the links, and marking does not change what they depend on. Writing them
        /// again would add undo steps after the import.
        /// </summary>
        private sealed class NoStore : IPlanStore
        {
            public void Store(Guid taskGuid, int workPackageId, string syncState)
            {
            }
        }
    }
}
