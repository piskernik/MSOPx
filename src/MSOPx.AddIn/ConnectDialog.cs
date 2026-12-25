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
    /// <summary>Connects the plan with an OpenProject project.</summary>
    internal sealed class ConnectDialog : Form
    {
        private readonly MSProject.Project _project;
        private readonly ConnectionSettings _old;
        private readonly CancellationTokenSource _closing = new CancellationTokenSource();

        private readonly TextBox _url = new TextBox { Name = "Url" };
        private readonly TextBox _token = new TextBox { Name = "Token", UseSystemPasswordChar = true };
        private readonly CheckBox _default = new CheckBox { Name = "UseAsDefault", AutoSize = true };
        private readonly Button _check = new Button { Name = "Check", AutoSize = true };
        private readonly ComboBox _projects = DropDown("Project");
        private readonly ComboBox _taskType = DropDown("TaskType");
        private readonly ComboBox _milestoneType = DropDown("MilestoneType");
        private readonly ComboBox _summaryType = DropDown("SummaryType");
        private readonly NumericUpDown _idField = FieldNumber("FieldId");
        private readonly NumericUpDown _statusField = FieldNumber("FieldStatus");
        private readonly NumericUpDown _stateField = FieldNumber("FieldState");
        private readonly NumericUpDown _spentField = new NumericUpDown { Name = "FieldSpent", Minimum = 0, Maximum = 20, Width = 60 };
        private readonly Label _message = new Label { Name = "Message", AutoSize = true };
        private readonly Button _ok = new Button { Name = "Ok", AutoSize = true, Enabled = false };
        private readonly Button _cancel = new Button { Name = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };

        /// <summary>Which inputs are usable after the current step.</summary>
        private readonly Dictionary<Control, bool> _enabled = new Dictionary<Control, bool>();

        private OpenProjectClient _client;
        private string _checkedUrl;
        private string _checkedToken;
        private bool _choosingDefault;

        public ConnectDialog(MSProject.Project project)
        {
            _project = project;
            _old = ConnectionSettings.Read(project);
            FieldNumbers fields = _old?.Fields ?? new FieldNumbers();
            _url.Text = _old?.Url ?? DefaultConnection.Url ?? "https://";
            _default.Checked = SuggestsDefault;
            _idField.Value = fields.Id;
            _statusField.Value = fields.Status;
            _stateField.Value = fields.State;
            _spentField.Value = _old?.Fields.Spent ?? 20;

            Text = "MSOPx – " + Texts.Get("ConnectTitle");
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MinimizeBox = MaximizeBox = ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            AcceptButton = _ok;
            CancelButton = _cancel;
            BuildLayout();

            // Whatever was checked no longer applies once address or token change.
            _url.TextChanged += (s, e) => Reset();
            _url.TextChanged += (s, e) => _default.Checked = _choosingDefault ? _default.Checked : SuggestsDefault;
            _default.Click += (s, e) => _choosingDefault = true;
            _token.TextChanged += (s, e) => Reset();
            _check.Click += async (s, e) => await RunAsync(CheckAsync);
            _projects.SelectedIndexChanged += async (s, e) => await RunAsync(LoadTypesAsync);
            _ok.Click += async (s, e) => await RunAsync(SaveAsync);
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_old != null || TokenStore.Read(_url.Text) != null)
            {
                await RunAsync(CheckAsync);
                if (_projects.Enabled && _projects.SelectedItem == null)
                {
                    _projects.Focus();
                }
            }
        }

        /// <summary>The token of the plan is only meant for the address it was entered for.</summary>
        private string PlanKey => _old != null && DefaultConnection.IsSame(_url.Text, _old.Url) ? _old.TokenKey : null;

        /// <summary>True if there is no default yet, or if the plan uses it.</summary>
        private bool SuggestsDefault => DefaultConnection.Url == null
            || (DefaultConnection.IsSame(_url.Text, DefaultConnection.Url) && PlanKey == null);

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            _closing.Cancel();
            _client?.Dispose();
            base.OnFormClosed(e);
        }

        private static ComboBox DropDown(string name) =>
            new ComboBox { Name = name, DropDownStyle = ComboBoxStyle.DropDownList, Enabled = false };

        private static NumericUpDown FieldNumber(string name) =>
            new NumericUpDown { Name = name, Minimum = 1, Maximum = 30, Width = 60 };

        private void BuildLayout()
        {
            int width = Font.Height * 26;
            var table = new TableLayoutPanel
            {
                ColumnCount = 2, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(12),
            };

            void Row(string key, Control control)
            {
                if (!(control is Button) && !(control is NumericUpDown))
                {
                    control.Width = width;
                }

                control.AccessibleName = Texts.Get(key);
                table.Controls.Add(new Label { Text = Texts.Get(key), AutoSize = true, Anchor = AnchorStyles.Left });
                table.Controls.Add(control);
            }

            void Wide(Control control)
            {
                table.Controls.Add(control);
                table.SetColumnSpan(control, 2);
            }

            _check.Text = Texts.Get("Check");
            _ok.Text = Texts.Get("Connect");
            _cancel.Text = Texts.Get("Cancel");
            _message.MaximumSize = new Size(width + Font.Height * 10, 0);
            _message.MinimumSize = new Size(0, Font.Height * 3);

            Row("Address", _url);
            Row("Token", _token);
            Wide(new Label { Text = Texts.Get("TokenHint"), AutoSize = true, MaximumSize = _message.MaximumSize });
            _default.Text = Texts.Get("UseAsDefault");
            Wide(_default);
            table.Controls.Add(new Label());
            table.Controls.Add(_check);
            Row("OpenProjectProject", _projects);
            Row("TaskType", _taskType);
            Row("MilestoneType", _milestoneType);
            Row("SummaryType", _summaryType);
            Row("FieldId", _idField);
            Row("FieldStatus", _statusField);
            Row("FieldState", _stateField);
            Row("FieldSpent", _spentField);
            Wide(_message);

            var version = new LinkLabel { Name = "Log", AutoSize = true, Anchor = AnchorStyles.Left };
            string showLog = Texts.Get("ShowLog");
            version.Text = "MSOPx " + Log.Version + " – " + showLog;
            version.LinkArea = new LinkArea(version.Text.Length - showLog.Length, showLog.Length);
            version.LinkClicked += (s, e) => Process.Start("explorer.exe", "/select,\"" + Log.Path + "\"");
            table.Controls.Add(version);

            var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right };
            buttons.Controls.Add(_ok);
            buttons.Controls.Add(_cancel);
            table.Controls.Add(buttons);
            Controls.Add(table);
        }

        private void Reset()
        {
            _ok.Enabled = false;
            foreach (ComboBox box in new[] { _projects, _taskType, _milestoneType, _summaryType })
            {
                box.Enabled = false;
            }
        }

        /// <summary>Runs one step, shows failures in the dialog and blocks input meanwhile.</summary>
        private async Task RunAsync(Func<CancellationToken, Task> step)
        {
            if (UseWaitCursor)
            {
                return;
            }

            UseWaitCursor = true;
            Control[] inputs = { _url, _token, _check, _projects, _taskType, _milestoneType, _summaryType, _ok };
            try
            {
                foreach (Control input in inputs)
                {
                    _enabled[input] = input.Enabled;
                    input.Enabled = false;
                }

                _message.Text = Texts.Get("PleaseWait");
                await step(_closing.Token);
            }
            catch (OperationCanceledException)
            {
                // The dialog was closed.
            }
            catch (OpenProjectException error)
            {
                _message.Text = Texts.Of(error);
            }
            catch (ArgumentException)
            {
                _message.Text = Texts.Get("InvalidAddress");
            }
            catch (Exception error)
            {
                Log.Write(error);
                _message.Text = error.Message;
            }
            finally
            {
                if (!IsDisposed)
                {
                    foreach (Control input in inputs)
                    {
                        input.Enabled = _enabled[input];
                    }

                    UseWaitCursor = false;
                }
            }
        }

        private void Allow(bool allowed, params Control[] controls)
        {
            foreach (Control control in controls)
            {
                _enabled[control] = allowed;
            }
        }

        private async Task CheckAsync(CancellationToken cancellation)
        {
            Allow(false, _projects, _taskType, _milestoneType, _summaryType, _ok);
            string url = _url.Text.Trim();
            string token = _token.Text.Length > 0 ? _token.Text.Trim() : TokenStore.Read(url, PlanKey);
            if (string.IsNullOrEmpty(token))
            {
                _message.Text = Texts.Get("TokenMissing");
                return;
            }

            _client?.Dispose();
            _client = new OpenProjectClient(url, token, log: Log.Write);
            ServerInfo server = await _client.TestConnectionAsync(cancellation);
            IReadOnlyList<ProjectInfo> projects = await _client.GetProjectsAsync(cancellation);
            _checkedUrl = url;
            _checkedToken = token;

            Fill(_projects, projects.OrderBy(p => p.Name).Select(p => new Choice(p.Id, p.Name)), _old?.ProjectId ?? 0, false);
            Allow(projects.Count > 0, _projects);
            if (_projects.SelectedItem != null)
            {
                await LoadTypesAsync(cancellation);
            }

            string version = server.Version == null ? "" : " " + server.Version;
            _message.Text = Texts.Format(projects.Count == 0 ? "NoProjects" : "SignedIn", server.UserName, version);
        }

        private async Task LoadTypesAsync(CancellationToken cancellation)
        {
            if (!(_projects.SelectedItem is Choice project))
            {
                return;
            }

            Allow(false, _taskType, _milestoneType, _summaryType, _ok);
            IReadOnlyList<TypeInfo> types = await _client.GetTypesAsync(project.Id, cancellation);
            Choice[] normal = types.Where(t => !t.IsMilestone).Select(t => new Choice(t.Id, t.Name)).ToArray();
            Choice[] milestones = types.Where(t => t.IsMilestone).Select(t => new Choice(t.Id, t.Name)).ToArray();
            Fill(_taskType, normal, _old?.Types.TaskTypeId ?? 0, true);
            Fill(_milestoneType, milestones, _old?.Types.MilestoneTypeId ?? 0, true);
            Fill(_summaryType, normal, _old?.Types.SummaryTypeId ?? (normal.Length > 1 ? normal[1].Id : 0), true);

            bool usable = normal.Length > 0 && milestones.Length > 0;
            Allow(usable, _taskType, _milestoneType, _summaryType, _ok);
            _message.Text = usable ? "" : Texts.Get("TypesMissing");
        }

        private async Task SaveAsync(CancellationToken cancellation)
        {
            var project = (Choice)_projects.SelectedItem;
            Choice[] types = new[] { _taskType, _milestoneType, _summaryType }.Select(b => (Choice)b.SelectedItem).ToArray();
            var problems = new List<string>();
            foreach (Choice type in types.GroupBy(t => t.Id).Select(g => g.First()))
            {
                TypeCheck check = await _client.CheckTypeAsync(project.Id, type.Id, cancellation);
                if (check.GuidFieldState != GuidFieldState.Ok)
                {
                    problems.Add(type + ": " + Texts.Get("GuidField_" + check.GuidFieldState));
                }

                problems.AddRange(check.Blockers.Select(b => type + ": " + b.Message));
            }

            if (problems.Count > 0)
            {
                _message.Text = string.Join(Environment.NewLine, problems);
                return;
            }

            var fields = new FieldNumbers
            {
                Id = (int)_idField.Value, Status = (int)_statusField.Value, State = (int)_stateField.Value,
                Spent = (int)_spentField.Value,
            };
            if (new[] { fields.Id, fields.Status, fields.State }.Distinct().Count() < 3)
            {
                _message.Text = Texts.Get("FieldsNotDistinct");
                return;
            }

            var adapter = new ProjectAdapter(_project, fields);
            bool sameFields = _old != null && _old.Fields.Id == fields.Id && _old.Fields.Status == fields.Status
                && _old.Fields.State == fields.State;
            ISet<string> occupied = adapter.FindOccupiedFields(!sameFields, _old?.Fields.Spent != fields.Spent);
            if (occupied.Count > 0 && !Confirm(Texts.Format("FieldsOccupied", string.Join(", ", occupied))))
            {
                _message.Text = Texts.Get("ChooseOtherFields");
                return;
            }

            bool otherTarget = _old != null && (_old.ProjectId != project.Id || !DefaultConnection.IsSame(_old.Url, _checkedUrl));
            if (otherTarget)
            {
                // The ids belong to the old project. Without this every task would look deleted.
                if (!Confirm(Texts.Get("OtherTarget")))
                {
                    _message.Text = "";
                    return;
                }

                foreach (PlanTask task in adapter.Read().Tasks.Where(t => SyncState.TryParse(t.SyncStateText, out _)))
                {
                    adapter.Unlink(task.Guid);
                }

                adapter.ForgetLedger();
                ConnectionSettings.WriteNames(_project, new PersonNames());
            }

            new ConnectionSettings
            {
                Url = _checkedUrl,
                TokenKey = SaveToken(),
                ProjectId = project.Id,
                ProjectName = project.ToString(),
                Types = new TypeMapping(types[0].Id, types[1].Id, types[2].Id),
                Fields = fields,
                Sync = _old == null ? new SyncSettings() : _old.Sync,
                UnknownSync = _old?.UnknownSync,
                Assignees = _old == null || otherTarget ? new Dictionary<Guid, int>() : _old.Assignees,
            }.Write(_project);
            adapter.NameSpentField();
            DialogResult = DialogResult.OK;
        }

        /// <summary>Returns the key of the token if the plan needs one of its own, otherwise null.</summary>
        private string SaveToken()
        {
            string shared = TokenStore.Read(_checkedUrl), key = null;
            if (_default.Checked)
            {
                TokenStore.Write(_checkedUrl, _checkedToken);
                DefaultConnection.Url = _checkedUrl;
            }
            else if (shared == null)
            {
                // Another instance. Its other plans can use the token too.
                TokenStore.Write(_checkedUrl, _checkedToken);
            }
            else if (shared != _checkedToken)
            {
                key = _old?.TokenKey ?? Guid.NewGuid().ToString("N");
                TokenStore.Write(_checkedUrl, _checkedToken, key);
            }

            if (_old?.TokenKey != null && (key == null || !DefaultConnection.IsSame(_old.Url, _checkedUrl)))
            {
                TokenStore.Delete(_old.Url, _old.TokenKey);
            }

            return key;
        }

        private bool Confirm(string question) => MessageBox.Show(this, question, "MSOPx", MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;

        private static void Fill(ComboBox box, IEnumerable<Choice> choices, int selected, bool orFirst)
        {
            box.Items.Clear();
            box.Items.AddRange(choices.Cast<object>().ToArray());
            Choice match = box.Items.Cast<Choice>().FirstOrDefault(c => c.Id == selected);
            box.SelectedItem = match ?? (orFirst ? box.Items.Cast<Choice>().FirstOrDefault() : null);
        }

        private sealed class Choice
        {
            private readonly string _name;

            public Choice(int id, string name)
            {
                Id = id;
                _name = name;
            }

            public int Id { get; }

            public override string ToString() => _name;
        }
    }
}
