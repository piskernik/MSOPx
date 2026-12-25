using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using MSOPx.Core;
using MSOPx.OpenProject;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>
    /// Maps the resources of the plan to users in OpenProject and creates missing ones. Equal names are only suggested.
    /// Nothing is written before the user clicks "Save".
    /// </summary>
    internal sealed class ResourceDialog : Form
    {
        private readonly MSProject.Project _project;
        private readonly ConnectionSettings _settings;
        private readonly string _token;
        private readonly CancellationTokenSource _closing = new CancellationTokenSource();
        private readonly DataGridView _grid = new DataGridView { Name = "Resources", Dock = DockStyle.Fill };
        private readonly Label _message = new Label { Name = "Message", AutoSize = true, Dock = DockStyle.Fill };
        private readonly Button _addPeople = new Button { Name = "AddPeople", AutoSize = true, Enabled = false };
        private readonly Button _suggest = new Button { Name = "UseSuggestions", AutoSize = true, Enabled = false };
        private readonly Button _save = new Button { Name = "Save", AutoSize = true, Enabled = false };
        private readonly Button _cancel = new Button { Name = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
        private readonly DataGridViewComboBoxColumn _users = new DataGridViewComboBoxColumn
        {
            Name = "User", ValueMember = "Key", DisplayMember = "Value", FlatStyle = FlatStyle.Flat,
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
        };

        private IReadOnlyList<RemotePrincipal> _people = new RemotePrincipal[0];
        private IReadOnlyDictionary<int, int> _counts;

        public ResourceDialog(MSProject.Project project, ConnectionSettings settings, string token)
        {
            _project = project;
            _settings = settings;
            _token = token;
            Text = "MSOPx – " + Texts.Format("ResourcesTitle", settings.ProjectName);
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = ShowInTaskbar = ShowIcon = false;
            ClientSize = new Size(Font.Height * 50, Font.Height * 26);
            MinimumSize = new Size(Font.Height * 34, Font.Height * 16);
            CancelButton = _cancel;
            BuildLayout();
            _addPeople.Click += (s, e) => AddPeople();
            _suggest.Click += (s, e) => UseSuggestions();
            _save.Click += (s, e) => Save();
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            _message.Text = Texts.Get("PleaseWait");
            try
            {
                using (var client = new OpenProjectClient(_settings.Url, _token, log: Log.Write))
                {
                    _people = await client.GetAssigneesAsync(_settings.ProjectId, _closing.Token);
                    try
                    {
                        _counts = await client.CountByAssigneeAsync(_settings.ProjectId, _closing.Token);
                    }
                    catch (OpenProjectException error)
                    {
                        // Only a help for choosing people.
                        Log.Write(error);
                    }

                    Fill(ProjectAdapter.ReadResources(_project), _people);
                }
            }
            catch (OperationCanceledException)
            {
                // The dialog was closed.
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
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _closing.Cancel();
            base.OnFormClosed(e);
        }

        private void Fill(IReadOnlyList<KeyValuePair<Guid, string>> resources, IReadOnlyList<RemotePrincipal> users)
        {
            var choices = new List<KeyValuePair<int, string>> { new KeyValuePair<int, string>(0, Texts.Get("NotMapped")) };
            choices.AddRange(users.OrderBy(u => u.Name).Select(u => new KeyValuePair<int, string>(u.Id,
                users.Count(o => o.Name == u.Name) > 1 ? $"{u.Name} (#{u.Id})" : u.Name)));

            // Keep choices that are no longer available visible instead of dropping them silently.
            choices.AddRange(_settings.Assignees.Values.Distinct().Where(id => users.All(u => u.Id != id))
                .Select(id => new KeyValuePair<int, string>(id, Texts.Format("NotAvailable", id))));
            _users.DataSource = choices;
            foreach (KeyValuePair<Guid, string> resource in resources)
            {
                DataGridViewRow line = _grid.Rows[_grid.Rows.Add()];
                RemotePrincipal[] same = users.Where(u => MissingPeople.IsNamesake(u, resource.Value, ListSeparator)).ToArray();
                bool isMapped = _settings.Assignees.TryGetValue(resource.Key, out int id);
                line.Tag = resource.Key;
                line.Cells["Resource"].Value = resource.Value;
                line.Cells["User"].Value = isMapped ? id : 0;
                if (!isMapped && same.Length == 1)
                {
                    line.Cells["Suggestion"].Value = same[0].Name;
                    line.Cells["Suggestion"].Tag = same[0].Id;
                }
            }

            _suggest.Enabled = Lines.Any(l => l.Cells["Suggestion"].Tag != null);
            _addPeople.Enabled = users.Count > 0;
            _save.Enabled = resources.Count > 0;
            _message.Text = Texts.Get(resources.Count > 0 ? "ResourcesHint" : "NoResources");
            Log.Write($"Resources: {resources.Count}, assignees {users.Count}, mapped {_settings.Assignees.Count}");
        }

        private string ListSeparator => _project.Application.ListSeparator;

        private IEnumerable<DataGridViewRow> Lines => _grid.Rows.Cast<DataGridViewRow>();

        /// <summary>Rows of resources that will be created by "Save".</summary>
        private List<DataGridViewRow> NewLines => Lines.Where(l => l.Tag is MissingPerson).ToList();

        private Dictionary<Guid, int> Mapped => Lines.Where(l => l.Tag is Guid && l.Cells["User"].Value is int id && id != 0)
            .ToDictionary(l => (Guid)l.Tag, l => (int)l.Cells["User"].Value);

        /// <summary>Asks for whom to create a resource, and replaces the choice made before.</summary>
        private void AddPeople()
        {
            _grid.EndEdit();
            IReadOnlyList<MissingPerson> missing = MissingPeople.Compute(_people, Lines.Where(l => l.Tag is Guid)
                .ToDictionary(l => (Guid)l.Tag, l => (string)l.Cells["Resource"].Value), Mapped, ListSeparator);
            List<DataGridViewRow> before = NewLines;
            if (before.Count == 0 && missing.All(p => p.HasNamesake))
            {
                _message.Text = missing.Count == 0 ? Texts.Get("PeopleComplete") : Texts.Count("PeopleNamesakes", missing.Count);
                return;
            }

            using (var dialog = new PeopleDialog(missing, before.Count == 0 ? null
                : new HashSet<int>(before.Select(l => ((MissingPerson)l.Tag).Person.Id)), _counts,
                Texts.Get("PeopleHint"), "PeopleNamesakes"))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                before.ForEach(_grid.Rows.Remove);
                foreach (MissingPerson person in dialog.Chosen)
                {
                    DataGridViewRow line = _grid.Rows[_grid.Rows.Add()];
                    line.Tag = person;
                    line.Cells["Resource"].Value = person.Name;
                    line.Cells["User"].Value = person.Person.Id;
                    line.Cells["User"].ReadOnly = true;
                    line.Cells["Suggestion"].Value = Texts.Get("WillBeCreated");
                }

                int count = dialog.Chosen.Count;
                _save.Enabled = _grid.Rows.Count > 0;
                _message.Text = count > 0 ? Texts.Count("PeopleChosen", count)
                    : Texts.Get(_grid.Rows.Count > 0 ? "ResourcesHint" : "NoResources");
            }
        }

        private void UseSuggestions()
        {
            foreach (DataGridViewRow line in _grid.Rows)
            {
                if (line.Cells["Suggestion"].Tag is int id && Equals(line.Cells["User"].Value, 0))
                {
                    line.Cells["User"].Value = id;
                }
            }
        }

        private void Save()
        {
            _grid.EndEdit();
            try
            {
                List<DataGridViewRow> created = NewLines;
                if (created.Count > 0)
                {
                    IReadOnlyList<Guid> guids = ProjectAdapter.CreateResources(_project,
                        created.Select(l => ((MissingPerson)l.Tag).Name), Texts.Get("ResourcesUndoLabel"));
                    for (int i = 0; i < guids.Count; i++)
                    {
                        // From now on like any other, so that a second "Save" does not create it again.
                        created[i].Tag = guids[i];
                        created[i].Cells["User"].ReadOnly = false;
                        created[i].Cells["Suggestion"].Value = null;
                    }
                }

                _settings.Assignees = Mapped;
                _settings.Write(_project);
                Log.Write($"Resources mapped: {_settings.Assignees.Count}, created {created.Count}");
                if (created.Count == 0)
                {
                    DialogResult = DialogResult.OK;
                    return;
                }

                // Stays open to tell what to do next.
                _message.Text = Texts.Count("ResourcesCreated", created.Count);
                _cancel.Text = Texts.Get("Close");
                _cancel.Focus();
            }
            catch (Exception error)
            {
                Log.Write(error);
                _message.Text = error.Message;
            }
        }

        private void BuildLayout()
        {
            DataGridViewTextBoxColumn Column(string name) => new DataGridViewTextBoxColumn
            {
                Name = name, HeaderText = Texts.Get("Column_" + name), ReadOnly = true,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, SortMode = DataGridViewColumnSortMode.NotSortable,
            };

            _grid.AllowUserToAddRows = _grid.AllowUserToDeleteRows = _grid.AllowUserToResizeRows = false;
            _grid.RowHeadersVisible = false;

            // The default is too low for larger fonts and cuts off letters such as "g".
            _grid.RowTemplate.Height = Font.Height * 5 / 4;
            _grid.BackgroundColor = SystemColors.Window;
            _grid.EditMode = DataGridViewEditMode.EditOnEnter;
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            _users.HeaderText = Texts.Get("Column_User");
            _grid.Columns.AddRange(Column("Resource"), _users, Column("Suggestion"));

            _addPeople.Text = Texts.Get("AddPeople");
            _suggest.Text = Texts.Get("UseSuggestions");
            _save.Text = Texts.Get("Save");
            _cancel.Text = Texts.Get("Cancel");
            var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right };
            buttons.Controls.AddRange(new Control[] { _addPeople, _suggest, _save, _cancel });
            var table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(12) };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(_grid);
            table.Controls.Add(_message);
            table.Controls.Add(buttons);
            Controls.Add(table);
        }
    }
}
