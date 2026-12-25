using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using MSOPx.Core;

namespace MSOPx.AddIn
{
    /// <summary>Lets the user choose for whom to create a resource. Changes nothing itself.</summary>
    internal sealed class PeopleDialog : Form
    {
        private readonly DataGridView _grid = new DataGridView { Name = "People", Dock = DockStyle.Fill };
        private readonly Button _ok = new Button { Name = "Add", AutoSize = true, DialogResult = DialogResult.OK };
        private readonly Button _cancel = new Button { Name = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };

        /// <param name="people">Those without a resource.</param>
        /// <param name="chosen">Ids chosen before. Null for the default selection.</param>
        /// <param name="counts">Work packages by person, null if unknown.</param>
        /// <param name="hint">Tells when the resources are created.</param>
        /// <param name="namesakeKey">Text that tells what to do with people whose name is taken.</param>
        public PeopleDialog(IReadOnlyList<MissingPerson> people, ISet<int> chosen, IReadOnlyDictionary<int, int> counts,
            string hint, string namesakeKey)
        {
            Text = "MSOPx – " + Texts.Get("PeopleTitle");
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = ShowInTaskbar = ShowIcon = false;
            ClientSize = new Size(Font.Height * 44, Font.Height * 24);
            MinimumSize = new Size(Font.Height * 30, Font.Height * 14);
            AcceptButton = _ok;
            CancelButton = _cancel;
            int namesakes = people.Count(p => p.HasNamesake);
            BuildLayout(hint + (namesakes > 0 ? Environment.NewLine + Texts.Count(namesakeKey, namesakes) : ""));

            int CountOf(MissingPerson person) => counts != null && counts.TryGetValue(person.Person.Id, out int count) ? count : 0;
            foreach (MissingPerson person in people.Where(p => !p.HasNamesake).OrderByDescending(CountOf))
            {
                DataGridViewRow line = _grid.Rows[_grid.Rows.Add()];
                line.Tag = person;
                line.Cells["Selected"].Value = chosen?.Contains(person.Person.Id) ?? person.SelectedByDefault;
                line.Cells["Person"].Value = person.Person.Name;
                line.Cells["Kind"].Value = Texts.Get("Kind_" + person.Person.Kind);
                line.Cells["WorkPackages"].Value = counts == null ? "?" : CountOf(person).ToString();
                line.Cells["NewResource"].Value = person.Name;
                if (person.IsRenamed)
                {
                    line.Cells["NewResource"].Style.Font = new Font(Font, FontStyle.Bold);
                }
            }

            _grid.CurrentCellDirtyStateChanged += (s, e) => _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        }

        public IReadOnlyList<MissingPerson> Chosen => _grid.Rows.Cast<DataGridViewRow>()
            .Where(l => l.Cells["Selected"].Value is true).Select(l => (MissingPerson)l.Tag).ToList();

        private void BuildLayout(string hint)
        {
            _grid.AllowUserToAddRows = _grid.AllowUserToDeleteRows = _grid.AllowUserToResizeRows = false;
            _grid.RowHeadersVisible = false;
            _grid.RowTemplate.Height = Font.Height * 5 / 4;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _grid.BackgroundColor = SystemColors.Window;
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Selected", HeaderText = "", Width = Font.Height * 2 });
            foreach ((string name, int weight) in new[] { ("Person", 34), ("Kind", 16), ("WorkPackages", 16), ("NewResource", 34) })
            {
                _grid.Columns.Add(new DataGridViewTextBoxColumn
                {
                    Name = name, HeaderText = Texts.Get("Column_" + name), ReadOnly = true, FillWeight = weight,
                    AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, SortMode = DataGridViewColumnSortMode.NotSortable,
                });
            }

            _ok.Text = Texts.Get("PeopleAdd");
            _cancel.Text = Texts.Get("Cancel");
            var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right };
            buttons.Controls.AddRange(new Control[] { _ok, _cancel });
            var table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(12) };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(_grid);
            table.Controls.Add(new Label { Name = "Message", Text = hint, AutoSize = true, Dock = DockStyle.Fill });
            table.Controls.Add(buttons);
            Controls.Add(table);
        }
    }
}
