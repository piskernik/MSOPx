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
        /// <summary>Project draws only while the program waits.</summary>
        private const int DrawMilliseconds = 20;

        private readonly ComboBox _views;
        private readonly Button _selectAll;
        private readonly Button _import;
        private ImportPlan _plan;

        /// <summary>The view that sets the order, null to order by number.</summary>
        private ViewInfo _view;

        private IReadOnlyList<int> _viewOrder;
        private bool _hasViews;
        private bool _choosingView;

        public ImportDialog(MSProject.Project project, ConnectionSettings settings, string token)
            : this(project, settings, token,
                new ComboBox { Name = "View", DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = Texts.Get("ViewLabel") },
                new Button { Name = "SelectAll", Text = Texts.Get("SelectAll"), AutoSize = true },
                new Button { Name = "Import", Text = Texts.Get("Import"), AutoSize = true })
        {
        }

        private ImportDialog(MSProject.Project project, ConnectionSettings settings, string token, ComboBox views, Button selectAll,
            Button import)
            : base(project, settings, token, "ImportTitle", true,
                new[] { ("Task", 38), ("Type", 12), ("Start", 11), ("Finish", 11), ("Warning", 38) }, Option(views), selectAll, import)
        {
            _views = views;
            _selectAll = selectAll;
            _import = import;
            _views.Width = Font.Height * 24;

            // The box grows with the font only after the panel was measured.
            _views.Margin = new Padding(3, 3, 3, Font.Height / 2);
            ListViews(new ViewInfo[0]);
            UpdateButtons();
            _selectAll.Click += (s, e) => FillGrid(() => SelectLines(Grid.Rows.Cast<DataGridViewRow>(), true));
            _import.Click += async (s, e) => await RunAsync(ImportAsync);
            _views.SelectedIndexChanged += async (s, e) =>
            {
                if (!_choosingView)
                {
                    await RunAsync(ChangeViewAsync);
                }
            };
            Grid.CellValueChanged += (s, e) => SelectRelated(e.RowIndex);
        }

        protected override bool OffersPeople => true;

        private static Control Option(ComboBox views)
        {
            var panel = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            panel.Controls.Add(new Label { Text = Texts.Get("ViewLabel"), AutoSize = true, Anchor = AnchorStyles.Left });
            panel.Controls.Add(views);
            return panel;
        }

        protected override void ClearChanges() => _plan = null;

        protected override void UpdateActions(bool idle)
        {
            if (_import != null)
            {
                _selectAll.Visible = _import.Visible = !IsCompact;
                _selectAll.Enabled = _views.Enabled = idle && _plan != null;
                _import.Enabled = idle && _plan != null && SelectedRows<ImportRow>().Any();
            }
        }

        /// <summary>The import also works without views, for example if the user may not see them.</summary>
        protected override async Task LoadMoreAsync(CancellationToken cancellation)
        {
            IReadOnlyList<ViewInfo> views = new ViewInfo[0];
            _hasViews = true;
            try
            {
                views = await Client.GetViewsAsync(Settings.ProjectId, cancellation);
            }
            catch (OpenProjectException error) when (error.Kind != OpenProjectErrorKind.Network
                && error.Kind != OpenProjectErrorKind.Timeout && error.Kind != OpenProjectErrorKind.Authentication)
            {
                _hasViews = false;
            }

            _view = views.FirstOrDefault(v => v.QueryId == _view?.QueryId);
            _viewOrder = _view == null ? null : await Client.GetViewOrderAsync(_view.QueryId, cancellation);
            ListViews(views);
            Log.Write($"Views: {views.Count}, order {_viewOrder?.Count.ToString() ?? "by id"}");
        }

        /// <summary>Only the order is loaded again. Selected rows stay selected.</summary>
        private async Task ChangeViewAsync(CancellationToken cancellation)
        {
            ViewInfo view = ((ViewChoice)_views.SelectedItem).View;
            try
            {
                _viewOrder = view == null ? null : await Client.GetViewOrderAsync(view.QueryId, cancellation);
                _view = view;
            }
            catch
            {
                SelectView();
                throw;
            }

            ShowTable(true);
        }

        private void ListViews(IReadOnlyList<ViewInfo> views)
        {
            _choosingView = true;
            _views.Items.Clear();
            _views.Items.Add(new ViewChoice(null));
            _views.Items.AddRange(views.Select(v => new ViewChoice(v)).ToArray<object>());
            SelectView();
        }

        /// <summary>Shows the view that is in use.</summary>
        private void SelectView()
        {
            _choosingView = true;
            _views.SelectedItem = _views.Items.Cast<ViewChoice>().First(c => c.View?.QueryId == _view?.QueryId);
            _choosingView = false;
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

            _plan = ImportPlan.Compute(Remote, Settings.Types, MilestoneTypes, Plan, Options, _viewOrder);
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

            int outside = _plan.Rows.Count(r => r.Notices.Contains(ImportNotice.NotInView));
            Message = (outside > 0 ? Texts.Count("NotInView", outside, _plan.Rows.Count) + Environment.NewLine : "")
                + (_plan.Rows.Count == 0 ? Texts.Get("NothingToImport")
                    : Texts.Count("ImportFound", _plan.Rows.Count, _plan.Rows.Count(r => r.SelectedByDefault))
                        + Environment.NewLine + Texts.Get("ImportMeaning") + PeopleNote())
                + (_hasViews ? "" : Environment.NewLine + Texts.Get("ViewsUnavailable"));
        }

        /// <summary>Changes nothing in OpenProject. The links are in the plan.</summary>
        private async Task ImportAsync(CancellationToken cancellation)
        {
            IReadOnlyList<ImportRow> rows = _plan.Importable(SelectedRows<ImportRow>().Select(r => r.WorkPackage.Id));
            Stopwatch watch = Stopwatch.StartNew();
            int steps = 0;
            async Task ShowStep(int done)
            {
                steps++;
                ShowProgress(done < rows.Count ? "ImportProgress" : "ImportFinishing", done, rows.Count, cancellation);
                MainRibbon.ProjectWindow.Redraw(Handle);
                await Task.Delay(DrawMilliseconds, cancellation);
            }

            IsWriting = true;
            Message = Texts.Format("ImportProgress", 0, rows.Count);
            SetCompact(true);
            MainRibbon.ProjectWindow.Redraw(Handle);
            ImportResult result;
            try
            {
                result = await Adapter.ImportAsync(_plan, rows, PlannedPeople, Texts.Get("ImportUndoLabel"), ShowStep);
            }
            catch (OperationCanceledException)
            {
                SetCompact(false);
                Message = Texts.Get(Adapter.WasSavedMeanwhile ? "ImportCancelledSaved" : "ImportCancelled");
                return;
            }
            catch
            {
                SetCompact(false);
                throw;
            }

            Log.Write($"Import: {result.Created} tasks, {result.Manual} manual, {result.Deviating} deviating, "
                + $"{result.FailedLinks} links refused, {steps} steps, {watch.ElapsedMilliseconds} ms");
            SavePeople(result.People);
            _plan = null;
            Grid.Rows.Clear();
            Message = Describe(Texts.Count("Imported", result.Created), result)
                + (result.People.Count > 0 ? " " + Texts.Count("ResourcesAdded", result.People.Count) : "")
                + Environment.NewLine + Texts.Get("ImportSave");
            FitCompact();
        }

        private sealed class ViewChoice
        {
            public ViewChoice(ViewInfo view)
            {
                View = view;
            }

            /// <summary>Null for no view.</summary>
            public ViewInfo View { get; }

            public override string ToString() => View == null ? Texts.Get("NoView")
                : View.IsGantt ? Texts.Format("GanttView", View.Name) : View.Name;
        }
    }
}
