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
    /// <summary>Loads plan and OpenProject, shows a table of changes and runs one step at a time.</summary>
    internal abstract class CompareDialog : Form
    {
        private readonly DataGridView _grid = new DataGridView { Name = "Changes", Dock = DockStyle.Fill };
        private readonly Label _message = new Label { Name = "Message", AutoSize = true, Dock = DockStyle.Fill };
        private readonly ProgressBar _progress = new ProgressBar { Name = "Progress", Dock = DockStyle.Fill };
        private readonly Button _addPeople = new Button { Name = "AddPeople", AutoSize = true, Visible = false };
        private readonly Button _refresh = new Button { Name = "Refresh", AutoSize = true };
        private readonly Button _close = new Button { Name = "Close", AutoSize = true };
        private readonly ConnectionSettings _settings;
        private readonly ProjectAdapter _adapter;
        private readonly OpenProjectClient _client;

        /// <summary>People who get a resource when writing, by the GUID that stands for it until then.</summary>
        private readonly Dictionary<Guid, MissingPerson> _planned = new Dictionary<Guid, MissingPerson>();

        private readonly Control _option;
        private TableLayoutPanel _table;
        private Rectangle _fullBounds;
        private Size _fullMinimum;
        private int _missingPeople;
        private PersonNames _names = new PersonNames();
        private CancellationTokenSource _running;
        private bool _closeWhenDone;
        private bool _filling;
        private ProjectRef _project;
        private Dictionary<int, string> _typeNames = new Dictionary<int, string>();
        private HashSet<int> _milestoneTypes = new HashSet<int>();
        private PlanSnapshot _plan;
        private RemoteSnapshot _remote;
        private SyncOptions _options = new SyncOptions();

        /// <param name="selectable">Shows the check boxes.</param>
        /// <param name="columns">Name and relative width. Titles are the texts "Column_" plus name.</param>
        /// <param name="option">Shown below the table, may be null.</param>
        /// <param name="actions">Buttons of the derived dialog.</param>
        protected CompareDialog(MSProject.Project project, ConnectionSettings settings, string token, string title,
            bool selectable, IEnumerable<(string Name, int Weight)> columns, Control option, params Button[] actions)
        {
            _settings = settings;
            _adapter = new ProjectAdapter(project, settings.Fields);
            _client = new OpenProjectClient(settings.Url, token, log: Log.Write);
            _option = option;

            Text = "MSOPx – " + Texts.Format(title, settings.ProjectName);
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = ShowInTaskbar = ShowIcon = false;
            ClientSize = new Size(Font.Height * 70, Font.Height * 36);
            MinimumSize = new Size(Font.Height * 40, Font.Height * 18);
            BuildLayout(selectable, columns, option, actions);
            UpdateButtons();

            _refresh.Click += async (s, e) => await RunAsync(LoadAsync);
            _close.Click += (s, e) => Close();
            _addPeople.Click += (s, e) => AddPeople();
            _grid.SelectionChanged += (s, e) => UpdateButtons();
            _grid.CellValueChanged += (s, e) => UpdateButtons();
            _grid.CurrentCellDirtyStateChanged += (s, e) => _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        }

        protected DataGridView Grid => _grid;
        protected ConnectionSettings Settings => _settings;
        protected ProjectAdapter Adapter => _adapter;
        protected OpenProjectClient Client => _client;
        protected ProjectRef Project => _project;
        protected IReadOnlyDictionary<int, string> TypeNames => _typeNames;
        protected ISet<int> MilestoneTypes => _milestoneTypes;
        protected RemoteSnapshot Remote => _remote;
        protected SyncOptions Options => _options;

        protected PlanSnapshot Plan
        {
            get => _plan;
            set => _plan = value;
        }

        protected string Message
        {
            get => _message.Text;
            set => _message.Text = value;
        }

        /// <summary>Set while writing: closing then only cancels, so that the result stays visible.</summary>
        protected bool IsWriting { get; set; }

        /// <summary>True while the program fills the table, false while the user edits it.</summary>
        protected bool IsFilling => _filling;

        /// <summary>Whether to load the booked time entry by entry.</summary>
        protected virtual bool NeedsTimeEntries => false;

        /// <summary>Whether to offer resources for people who have none, and to follow their names.</summary>
        protected virtual bool OffersPeople => false;

        /// <summary>Has to be passed on when writing, followed by <see cref="SavePeople"/>.</summary>
        protected IReadOnlyDictionary<Guid, MissingPerson> PlannedPeople => _planned;

        protected PersonNames PersonNames => _names;

        protected string ListSeparator => _adapter.Project.Application.ListSeparator;

        /// <summary>True while only message, progress and one button are shown, so that the plan is visible.</summary>
        protected bool IsCompact { get; private set; }

        /// <summary>Loads what only the derived dialog needs, before the table is shown.</summary>
        protected virtual Task LoadMoreAsync(CancellationToken cancellation) => Task.CompletedTask;

        /// <summary>Forgets the last comparison.</summary>
        protected abstract void ClearChanges();

        /// <summary>Compares <see cref="Plan"/> and <see cref="Remote"/> and fills the table.</summary>
        protected abstract void ShowChanges();

        /// <summary>Also called by the constructor, before the one of the derived class has run.</summary>
        protected abstract void UpdateActions(bool idle);

        /// <summary>Tells what differs from the default settings, so that nobody misses it. Empty for the defaults.</summary>
        protected string SettingsNote(Func<PlanField, bool> isRelevant)
        {
            string Names(IEnumerable<PlanField> fields) =>
                string.Join(", ", fields.Where(isRelevant).OrderBy(f => f).Select(f => Texts.Get("Setting_" + f)));

            string off = Names(Enum.GetValues(typeof(PlanField)).Cast<PlanField>().Where(f => !_settings.Sync.IsSynced(f)));
            string wins = Names(_settings.Sync.OpenProjectWins.Where(_settings.Sync.IsSynced));
            return (off.Length == 0 ? "" : Environment.NewLine + Texts.Format("NoteOff", off))
                + (wins.Length == 0 ? "" : Environment.NewLine + Texts.Format("NoteOpenProjectWins", wins));
        }

        /// <summary>Tells who cannot be taken over without a resource, and who will get one. Empty if all have one.</summary>
        protected string PeopleNote() =>
            (_planned.Count == 0 ? "" : Environment.NewLine + Texts.Count("PeoplePlanned", _planned.Count))
                + (_missingPeople == 0 ? "" : Environment.NewLine + Texts.Count("PeopleWithoutResource", _missingPeople));

        /// <summary>Lets the user choose who gets a resource. It is created together with the selected rows.</summary>
        private void AddPeople()
        {
            IReadOnlyDictionary<int, int> counts = MissingPeople.WorkPackagesByPerson(_remote);
            IReadOnlyList<MissingPerson> missing = MissingPeople.Compute(_remote.Assignees.Where(p => counts.ContainsKey(p.Id)),
                _plan.Resources.Where(r => !_planned.ContainsKey(r.Key)).ToDictionary(r => r.Key, r => r.Value),
                _options.Assignees.Where(a => !_planned.ContainsKey(a.Key)).ToDictionary(a => a.Key, a => a.Value), ListSeparator);
            if (missing.All(p => p.HasNamesake))
            {
                Message = Texts.Count("PeopleToMap", missing.Count);
                return;
            }

            using (var dialog = new PeopleDialog(missing, _planned.Count == 0 ? null
                : new HashSet<int>(_planned.Values.Select(p => p.Person.Id)), counts, Texts.Get("PeopleHintHere"), "PeopleToMap"))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                ForgetPeople();
                foreach (MissingPerson person in dialog.Chosen)
                {
                    var guid = Guid.NewGuid();
                    _planned[guid] = person;
                    _plan.Resources[guid] = person.Name;
                    _options.Assignees[guid] = person.Person.Id;
                }
            }

            ShowTable(true);
        }

        private void ForgetPeople()
        {
            foreach (Guid guid in _planned.Keys)
            {
                _plan?.Resources.Remove(guid);
                _options.Assignees.Remove(guid);
            }

            _planned.Clear();
        }

        /// <summary>Stores for whom the resources were created. Call after writing.</summary>
        protected void SavePeople(IReadOnlyDictionary<Guid, Guid> created)
        {
            if (created.Count == 0)
            {
                return;
            }

            Dictionary<Guid, MissingPerson> people = _planned.ToDictionary(p => created[p.Key], p => p.Value);
            ForgetPeople();
            foreach (KeyValuePair<Guid, MissingPerson> person in people)
            {
                _options.Assignees[person.Key] = _settings.Assignees[person.Key] = person.Value.Person.Id;
                _names.Note(person.Value.Person);
            }

            _settings.Write(_adapter.Project);
            SaveNames();
            Log.Write($"Resources created: {created.Count}");
        }

        protected void SaveNames() => ConnectionSettings.WriteNames(_adapter.Project, _names);

        /// <summary>Remembers the names of people seen for the first time, and of those the plan names alike.</summary>
        private void ReadNames()
        {
            _names = ConnectionSettings.ReadNames(_adapter.Project);
            bool isNew = false;
            foreach (KeyValuePair<Guid, int> pair in _settings.Assignees)
            {
                RemotePrincipal person = _remote.Assignees.FirstOrDefault(p => p.Id == pair.Value);
                if (person != null && _plan.Resources.TryGetValue(pair.Key, out string name)
                    && (!_names.IsKnown(person.Id) || MissingPeople.IsNamesake(person, name, ListSeparator)))
                {
                    isNew |= _names.Note(person);
                }
            }

            if (isNew)
            {
                SaveNames();
            }
        }

        /// <summary>Compares and fills the table.</summary>
        /// <param name="keepSelection">Rows that were there before stay selected or cleared.</param>
        protected void ShowTable(bool keepSelection)
        {
            _missingPeople = OffersPeople && _remote.Assignees != null ? MissingPeople.CountAssigned(_plan, _remote, _options) : 0;
            Dictionary<object, bool> before = !keepSelection ? new Dictionary<object, bool>() : _grid.Rows.Cast<DataGridViewRow>()
                .Where(l => l.Cells["Selected"].Value is bool).ToDictionary(l => KeyOf(l.Tag), l => (bool)l.Cells["Selected"].Value);
            FillGrid(() =>
            {
                ShowChanges();
                foreach (DataGridViewRow line in _grid.Rows)
                {
                    if (line.Cells["Selected"].Value is bool && before.TryGetValue(KeyOf(line.Tag), out bool selected))
                    {
                        line.Cells["Selected"].Value = selected;
                    }
                }
            });
        }

        /// <summary>The same for the same row after comparing again.</summary>
        private static object KeyOf(object tag)
        {
            switch (tag)
            {
                case ImportRow row: return row.WorkPackage.Id;
                case PullItem item: return item.TaskGuid;
                case PullChange change: return (change.Task.Guid, change.Field);
                case RenamedPerson person: return (person.Resource, "Name");
                default: return tag;
            }
        }

        /// <summary>Shrinks the window to message, progress and one button, or brings everything back.</summary>
        protected void SetCompact(bool isCompact)
        {
            if (isCompact == IsCompact)
            {
                return;
            }

            IsCompact = isCompact;
            if (isCompact)
            {
                (_fullBounds, _fullMinimum) = (Bounds, MinimumSize);
                MinimumSize = Size.Empty;
            }

            _grid.Visible = !isCompact;
            if (_option != null)
            {
                _option.Visible = !isCompact;
            }

            UpdateButtons();
            if (isCompact)
            {
                FitCompact(4);
            }
            else
            {
                Bounds = _fullBounds;
                MinimumSize = _fullMinimum;
            }
        }

        /// <summary>Puts the small window at the lower edge of the screen, just high enough for the message.</summary>
        protected void FitCompact(int minimumLines = 0)
        {
            Rectangle screen = Screen.FromControl(this).WorkingArea;
            ClientSize = new Size(Font.Height * 40, ClientSize.Height);
            PerformLayout();
            int width = _table.ClientSize.Width - _table.Padding.Horizontal - _message.Margin.Horizontal;
            int text = Math.Max(_message.GetPreferredSize(new Size(width, 0)).Height, Font.Height * minimumLines);
            ClientSize = new Size(ClientSize.Width, text + Font.Height + _close.Height + Font.Height * 3);
            Location = new Point(screen.Left + (screen.Width - Width) / 2, screen.Bottom - Height - Font.Height * 2);
        }

        protected static string Lines(IEnumerable<string> lines) => string.Join(Environment.NewLine, lines);

        /// <summary>Adds a row. Without a check box if it cannot be selected.</summary>
        protected DataGridViewRow AddRow(object tag, bool canSelect)
        {
            DataGridViewRow line = _grid.Rows[_grid.Rows.Add()];
            line.Tag = tag;
            if (canSelect)
            {
                line.Cells["Selected"].Value = true;
            }
            else
            {
                line.Cells["Selected"] = new DataGridViewTextBoxCell { Value = "" };
                line.Cells["Selected"].ReadOnly = true;
            }

            return line;
        }

        /// <summary>A child needs its parents, so they are selected and cleared together.</summary>
        protected void SelectRelated(int index)
        {
            if (IsFilling || index < 0 || !(Grid.Rows[index].Tag is ImportRow changed))
            {
                return;
            }

            bool selected = Grid.Rows[index].Cells["Selected"].Value is true;
            var related = new List<DataGridViewRow>();
            int level = changed.Level;
            for (int i = index + (selected ? -1 : 1); i >= 0 && i < Grid.Rows.Count
                && Grid.Rows[i].Tag is ImportRow row; i += selected ? -1 : 1)
            {
                int other = row.Level;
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

            FillGrid(() => SelectLines(related, selected));
        }

        protected static void SelectLines(IEnumerable<DataGridViewRow> lines, bool selected)
        {
            foreach (DataGridViewRow line in lines)
            {
                line.Cells["Selected"].Value = selected;
            }
        }

        /// <summary>Appends what did not go as expected.</summary>
        protected static string Describe(string message, ImportResult result)
        {
            foreach ((string key, int count) in new[]
            {
                ("ImportedManually", result.Manual), ("ImportDeviating", result.Deviating), ("ImportLinksRefused", result.FailedLinks),
            })
            {
                message += count > 0 ? " " + Texts.Count(key, count) : "";
            }

            return message;
        }

        protected IEnumerable<T> SelectedRows<T>() where T : class => _grid.Rows.Cast<DataGridViewRow>()
            .Where(l => l.Tag is T && l.Cells["Selected"].Value is true).Select(l => (T)l.Tag);

        /// <summary>Changes many cells. The buttons are updated once at the end instead of after every cell.</summary>
        protected void FillGrid(Action fill)
        {
            _filling = true;
            try
            {
                fill();
            }
            finally
            {
                _filling = false;
                UpdateButtons();
            }
        }

        protected void UpdateButtons()
        {
            if (_filling)
            {
                return;
            }

            bool idle = _running == null;
            _refresh.Enabled = _addPeople.Enabled = idle;
            _refresh.Visible = !IsCompact;
            _addPeople.Visible = !IsCompact && OffersPeople && (_missingPeople > 0 || _planned.Count > 0);
            _close.Text = Texts.Get(idle ? "Close" : "Cancel");
            _progress.Visible = !idle;
            _grid.Columns["Selected"].ReadOnly = !idle;
            UpdateActions(idle);
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            await RunAsync(LoadAsync);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            base.OnFormClosing(e);
            if (_running != null)
            {
                // Wait for the current request, so that every created work package gets its link.
                e.Cancel = true;
                _closeWhenDone = !IsWriting;
                _message.Text = Texts.Get("Cancelling");

                // Last, because the step may end before this returns.
                _running.Cancel();
            }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _client.Dispose();
            base.OnFormClosed(e);
        }

        protected async Task RunAsync(Func<CancellationToken, Task> step)
        {
            if (_running != null)
            {
                return;
            }

            _running = new CancellationTokenSource();
            UseWaitCursor = true;
            _progress.Style = ProgressBarStyle.Marquee;
            _message.Text = Texts.Get("PleaseWait");
            UpdateButtons();
            Log.Write(GetType().Name + "." + step.Method.Name);
            Stopwatch watch = Stopwatch.StartNew();
            try
            {
                await step(_running.Token);
            }
            catch (OperationCanceledException)
            {
                _message.Text = Texts.Get("Cancelled");
            }
            catch (OpenProjectException error)
            {
                _message.Text = Texts.Of(error);
            }
            catch (Exception error)
            {
                Log.Write(error);
                _message.Text = error.Message;
            }
            finally
            {
                Log.Write($"{GetType().Name}.{step.Method.Name} ended after {watch.ElapsedMilliseconds} ms");
                _running.Dispose();
                _running = null;
                IsWriting = false;
                UseWaitCursor = false;
                _progress.Style = ProgressBarStyle.Blocks;
                UpdateButtons();
                if (_closeWhenDone)
                {
                    Close();
                }
            }
        }

        private async Task LoadAsync(CancellationToken cancellation)
        {
            ClearChanges();
            _grid.Rows.Clear();
            _progress.Value = 0;
            _missingPeople = 0;
            ForgetPeople();

            // The settings may be outdated: types and the custom field can change in OpenProject at any time.
            string guidField = null;
            var options = new SyncOptions { Settings = _settings.Sync };
            foreach (int type in new[] { _settings.Types.TaskTypeId, _settings.Types.MilestoneTypeId, _settings.Types.SummaryTypeId }.Distinct())
            {
                TypeCheck check = await _client.CheckTypeAsync(_settings.ProjectId, type, cancellation);
                if (check.GuidFieldState != GuidFieldState.Ok)
                {
                    _message.Text = Texts.Get("GuidField_" + check.GuidFieldState);
                    return;
                }

                guidField = check.GuidField;
                options.SendEffort &= check.CanWriteEffort;
                options.CanWriteProgress &= check.CanWriteProgress;
            }

            foreach (KeyValuePair<Guid, int> pair in _settings.Assignees)
            {
                options.Assignees[pair.Key] = pair.Value;
            }

            _options = options;
            _project = new ProjectRef(_settings.ProjectId, guidField);
            IReadOnlyList<TypeInfo> types = await _client.GetTypesAsync(_settings.ProjectId, cancellation);
            _typeNames = types.ToDictionary(t => t.Id, t => t.Name);
            _milestoneTypes = new HashSet<int>(types.Where(t => t.IsMilestone).Select(t => t.Id));
            await ReadBothAsync(cancellation);
            await LoadMoreAsync(cancellation);
            Stopwatch watch = Stopwatch.StartNew();
            ShowTable(false);
            Log.Write($"Table: {_grid.Rows.Count} rows, {watch.ElapsedMilliseconds} ms");
        }

        /// <summary>Reads the plan and loads OpenProject.</summary>
        private async Task ReadBothAsync(CancellationToken cancellation)
        {
            Stopwatch watch = Stopwatch.StartNew();
            _plan = _adapter.Read();
            if (_adapter.MayBeSavedCopy(_plan) && MessageBox.Show(this, Texts.Get("SavedCopyQuestion"), "MSOPx",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                _adapter.KeepLinks(_plan);
                _plan = _adapter.Read();
            }

            _adapter.SaveLedger();
            _settings.WritePeople(_adapter.Project);
            Log.Write($"Plan: {_plan.Tasks.Count} tasks, {watch.ElapsedMilliseconds} ms");
            DateTime[] dates = _plan.Tasks.SelectMany(t => new[] { t.Start, t.Finish }).Where(d => d != null)
                .Select(d => d.Value.Date).DefaultIfEmpty(DateTime.Today).ToArray();
            _remote = await _client.LoadAsync(_project, dates.Min().AddYears(-1), dates.Max().AddYears(1), cancellation,
                new Progress<LoadProgress>(p => ShowProgress("Loading", p.Done, p.Total, cancellation)));
            if (_options.Assignees.Count > 0 || OffersPeople)
            {
                try
                {
                    _remote.Assignees = (await _client.GetAssigneesAsync(_settings.ProjectId, cancellation)).ToList();
                    ReadNames();
                }
                catch (OpenProjectException error) when (error.Kind == OpenProjectErrorKind.Permission
                    || error.Kind == OpenProjectErrorKind.NotFound)
                {
                    // Everything else can still be compared. The rows concerned get a warning.
                }
            }

            if (NeedsTimeEntries)
            {
                try
                {
                    _remote.TimeEntries = (await _client.GetTimeEntriesAsync(_project, cancellation,
                        new Progress<LoadProgress>(p => ShowProgress("LoadingTime", p.Done, p.Total, cancellation)))).ToList();
                    Log.Write($"Time entries: {_remote.TimeEntries.Count}");
                }
                catch (OpenProjectException error) when (error.Kind == OpenProjectErrorKind.Permission
                    || error.Kind == OpenProjectErrorKind.NotFound)
                {
                    // Work packages with booked time are reported then.
                    _remote.TimeEntries = new List<TimeEntry>();
                }
            }

            Log.Write($"OpenProject: {_remote.WorkPackages.Count} work packages, {_remote.Relations.Count} relations");
        }

        protected void ShowProgress(string key, int done, int total, CancellationToken cancellation)
        {
            if (_running != null && !cancellation.IsCancellationRequested)
            {
                _progress.Style = ProgressBarStyle.Blocks;
                _progress.Maximum = Math.Max(total, 1);
                _progress.Value = Math.Min(done, _progress.Maximum);
                _message.Text = Texts.Format(key, done, total);
            }
        }

        private void BuildLayout(bool selectable, IEnumerable<(string Name, int Weight)> columns, Control option, Button[] actions)
        {
            _grid.AllowUserToAddRows = _grid.AllowUserToDeleteRows = _grid.AllowUserToResizeRows = false;
            _grid.RowHeadersVisible = false;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _grid.BackgroundColor = SystemColors.Window;
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            _grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCells;
            _grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            _grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopLeft;
            _grid.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "Selected", HeaderText = "", Width = Font.Height * 2, Visible = selectable,
                DefaultCellStyle = { Alignment = DataGridViewContentAlignment.TopCenter },
            });
            foreach ((string name, int weight) in columns)
            {
                _grid.Columns.Add(new DataGridViewTextBoxColumn
                {
                    Name = name, HeaderText = Texts.Get("Column_" + name), ReadOnly = true, FillWeight = weight,
                    AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, SortMode = DataGridViewColumnSortMode.NotSortable,
                });
            }

            _refresh.Text = Texts.Get("Refresh");
            _addPeople.Text = Texts.Get("AddPeople");
            _close.Text = Texts.Get("Close");

            var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right };
            buttons.Controls.Add(_refresh);
            buttons.Controls.Add(_addPeople);
            buttons.Controls.AddRange(actions);
            buttons.Controls.Add(_close);
            var table = _table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(12) };
            // Without it, a long message would widen the column and push the buttons out of the window.
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Absolute, Font.Height));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // With fixed positions, because hidden controls would let the following ones move up.
            table.Controls.Add(_grid, 0, 0);
            if (option != null)
            {
                table.Controls.Add(option, 0, 1);
            }

            table.Controls.Add(_message, 0, 2);
            table.Controls.Add(_progress, 0, 3);
            table.Controls.Add(buttons, 0, 4);
            Controls.Add(table);
        }

        /// <summary>Reports directly. <see cref="Progress{T}"/> would post and might arrive after the result.</summary>
        protected sealed class UiProgress : IProgress<SendProgress>
        {
            private readonly Action<SendProgress> _action;

            public UiProgress(Action<SendProgress> action)
            {
                _action = action;
            }

            public void Report(SendProgress value) => _action(value);
        }
    }
}
