using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using MSOPx.Core;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>Chooses for each field whether it is compared and who wins a conflict. Stored in the plan.</summary>
    internal sealed class SettingsDialog : Form
    {
        private readonly MSProject.Project _project;
        private readonly ConnectionSettings _settings;
        private readonly DataGridView _grid = new DataGridView { Name = "Settings", Dock = DockStyle.Fill };
        private readonly CheckBox _earnedValue = new CheckBox { Name = "EarnedValue", AutoSize = true };
        private readonly Label _message = new Label { Name = "Message", AutoSize = true, Dock = DockStyle.Fill };
        private readonly Button _defaults = new Button { Name = "Defaults", AutoSize = true };
        private readonly Button _save = new Button { Name = "Save", AutoSize = true };
        private readonly Button _cancel = new Button { Name = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };

        public SettingsDialog(MSProject.Project project, ConnectionSettings settings)
        {
            _project = project;
            _settings = settings;
            Text = "MSOPx – " + Texts.Get("SettingsTitle");
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = ShowInTaskbar = ShowIcon = false;
            ClientSize = new Size(Font.Height * 46, Font.Height * 28);
            MinimumSize = new Size(Font.Height * 34, Font.Height * 26);
            CancelButton = _cancel;
            BuildLayout();
            Fill(settings.Sync ?? new SyncSettings());

            _grid.CurrentCellDirtyStateChanged += (s, e) => _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            _grid.CellValueChanged += (s, e) => Check();
            _defaults.Click += (s, e) => Fill(new SyncSettings());
            _save.Click += (s, e) => Save();
        }

        private void Fill(SyncSettings settings)
        {
            _earnedValue.Checked = settings.EarnedValue;
            _grid.Rows.Clear();
            foreach (PlanField field in Enum.GetValues(typeof(PlanField)))
            {
                DataGridViewRow line = _grid.Rows[_grid.Rows.Add()];
                line.Tag = field;
                line.Cells["Field"].Value = Texts.Get("Setting_" + field);
                bool isOnlySent = field == PlanField.Type || field == PlanField.Outline || field == PlanField.Relations;
                line.Cells["Direction"].Value = Texts.Get(field == PlanField.Progress || field == PlanField.Status ? "DirectionGet"
                    : isOnlySent ? "DirectionSend" : "DirectionBoth");
                line.Cells["Synced"].Value = !settings.Off.Contains(field);
                if (SyncSettings.CanConflict(field))
                {
                    line.Cells["Winner"].Value = settings.OpenProjectWins.Contains(field);
                }
                else
                {
                    line.Cells["Winner"] = new DataGridViewTextBoxCell { Value = "–" };
                    line.Cells["Winner"].ReadOnly = true;
                }
            }

            Check();
        }

        private SyncSettings Read()
        {
            var settings = new SyncSettings { EarnedValue = _earnedValue.Checked };
            foreach (DataGridViewRow line in _grid.Rows)
            {
                if (line.Cells["Synced"].Value is false)
                {
                    settings.Off.Add((PlanField)line.Tag);
                }

                if (line.Cells["Winner"].Value is true)
                {
                    settings.OpenProjectWins.Add((PlanField)line.Tag);
                }
            }

            return settings;
        }

        private void Check()
        {
            bool isValid = !Read().RelationsLackDates;
            _save.Enabled = isValid;
            _message.Text = Texts.Get(isValid ? "SettingsHint" : "RelationsNeedDates");
        }

        private void Save()
        {
            try
            {
                SyncSettings sync = Read();
                if (sync.EarnedValue && ProjectAdapter.CalculatesCosts(_project))
                {
                    if (MessageBox.Show(this, Texts.Get("StopCalculatingQuestion"), "MSOPx", MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                    {
                        return;
                    }

                    ProjectAdapter.StopCalculatingCosts(_project);
                }

                _settings.Sync = sync;
                _settings.Write(_project);
                Log.Write("Settings: " + (_settings.Sync.IsDefault ? "default" : _settings.Sync.ToString()));
                DialogResult = DialogResult.OK;
            }
            catch (Exception error)
            {
                Log.Write(error);
                _message.Text = error.Message;
            }
        }

        private void BuildLayout()
        {
            T Column<T>(string name, int weight, T column) where T : DataGridViewColumn
            {
                column.Name = name;
                column.HeaderText = Texts.Get("Column_" + name);
                column.FillWeight = weight;
                column.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                column.SortMode = DataGridViewColumnSortMode.NotSortable;
                return column;
            }

            _grid.AllowUserToAddRows = _grid.AllowUserToDeleteRows = _grid.AllowUserToResizeRows = false;
            _grid.RowHeadersVisible = false;

            // The default is too low for larger fonts and cuts off letters such as "g".
            _grid.RowTemplate.Height = Font.Height * 5 / 4;
            _grid.BackgroundColor = SystemColors.Window;
            _grid.EditMode = DataGridViewEditMode.EditOnEnter;
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            _grid.Columns.AddRange(
                Column("Field", 32, new DataGridViewTextBoxColumn { ReadOnly = true }),
                Column("Direction", 18, new DataGridViewTextBoxColumn { ReadOnly = true }),
                Column("Synced", 18, new DataGridViewCheckBoxColumn()),
                Column("Winner", 32, new DataGridViewComboBoxColumn
                {
                    ValueMember = "Key", DisplayMember = "Value", FlatStyle = FlatStyle.Flat,
                    DataSource = new List<KeyValuePair<bool, string>>
                    {
                        new KeyValuePair<bool, string>(false, "Project"), new KeyValuePair<bool, string>(true, "OpenProject"),
                    },
                }));

            _earnedValue.Text = Texts.Get("EarnedValueOption");
            _defaults.Text = Texts.Get("Defaults");
            _save.Text = Texts.Get("Save");
            _cancel.Text = Texts.Get("Cancel");
            var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right };
            buttons.Controls.AddRange(new Control[] { _defaults, _save, _cancel });
            var table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(12) };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(_grid);
            table.Controls.Add(_earnedValue);
            table.Controls.Add(_message);
            table.Controls.Add(buttons);
            Controls.Add(table);
        }
    }
}
