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
            _selectAll.Click += (s, e) => FillGrid(() => SelectLines(Grid.Rows.Cast<DataGridViewRow>(), true));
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

            _plan = ImportPlan.Compute(Remote, Settings.Types, MilestoneTypes, Plan, Options);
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
                    + Environment.NewLine + Texts.Get("ImportMeaning") + PeopleNote();
        }

        /// <summary>Changes nothing in OpenProject. The links are in the plan.</summary>
        private Task ImportAsync(CancellationToken cancellation)
        {
            Message = Texts.Get("Importing");
            Refresh();
            IReadOnlyList<ImportRow> rows = _plan.Importable(SelectedRows<ImportRow>().Select(r => r.WorkPackage.Id));
            Stopwatch watch = Stopwatch.StartNew();
            ImportResult result = Adapter.Import(_plan, rows, Texts.Get("ImportUndoLabel"));
            Log.Write($"Import: {result.Created} tasks, {result.Manual} manual, {result.Deviating} deviating, "
                + $"{result.FailedLinks} links refused, {watch.ElapsedMilliseconds} ms");
            _plan = null;
            Grid.Rows.Clear();

            string message = Describe(Texts.Count("Imported", result.Created), result);
            Message = message + Environment.NewLine + Texts.Get("ImportSave");
            return Task.CompletedTask;
        }
    }
}
