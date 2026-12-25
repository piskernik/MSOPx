using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using MSOPx.Core;
using MSOPx.OpenProject;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>
    /// Reads the open plan and writes links back. Use on the UI thread only.
    /// All rules live in MSOPx.Core, this class just copies values.
    /// </summary>
    internal sealed class ProjectAdapter : IPlanStore
    {
        private readonly MSProject.Project _project;
        private readonly FieldNumbers _numbers;
        private readonly MSProject.PjField _id;
        private readonly MSProject.PjField _status;
        private readonly MSProject.PjField _state;
        private readonly MSProject.PjField? _spent;
        private readonly Dictionary<Guid, int> _uniqueIds = new Dictionary<Guid, int>();
        private LinkLedger _ledger;
        private string _savedLedger;
        private LinkNumbers _numbersOfTasks;

        /// <summary>Null if the plan has none.</summary>
        private string _savedNumbers;

        public ProjectAdapter(MSProject.Project project, FieldNumbers numbers)
        {
            _project = project;
            _numbers = numbers;
            _id = Field("Text", numbers.Id);
            _status = Field("Text", numbers.Status);
            _state = Field("Text", numbers.State);
            _spent = numbers.Spent == 0 ? (MSProject.PjField?)null : Field("Number", numbers.Spent);
            LoadLedger();
        }

        /// <summary>Call after links have been added. The plan has to be saved by the user as always.</summary>
        public void SaveLedger()
        {
            string text = _ledger.ToString();
            if (text != _savedLedger)
            {
                ConnectionSettings.WriteLedger(_project, _ledger);
                _savedLedger = text;
            }

            string numbers = _numbersOfTasks.ToString();
            if (numbers != _savedNumbers)
            {
                ConnectionSettings.WriteNumbers(_project, _numbersOfTasks);
                _savedNumbers = numbers;
            }
        }

        /// <summary>True if only the user can tell whether the links are still valid.</summary>
        public bool MayBeSavedCopy(PlanSnapshot plan) => _savedNumbers == null && LinkNumbers.LooksLikeSavedCopy(plan);

        /// <summary>Takes effect with the next <see cref="Read"/>.</summary>
        public void KeepLinks(PlanSnapshot plan) => _numbersOfTasks = LinkNumbers.Assume(plan);

        /// <summary>The ids of another OpenProject project mean nothing.</summary>
        public void ForgetLedger()
        {
            _ledger = new LinkLedger();
            _numbersOfTasks = new LinkNumbers();
            SaveLedger();
        }

        private void LoadLedger()
        {
            _ledger = ConnectionSettings.ReadLedger(_project);
            _savedLedger = _ledger.ToString();
            LinkNumbers numbers = ConnectionSettings.ReadNumbers(_project);
            _numbersOfTasks = numbers ?? new LinkNumbers();
            _savedNumbers = numbers?.ToString();
        }

        public MSProject.Project Project => _project;

        public PlanSnapshot Read()
        {
            var plan = new PlanSnapshot { MinutesPerDay = (int)Math.Round(_project.HoursPerDay * 60), Ledger = _ledger };
            _uniqueIds.Clear();
            foreach (MSProject.Task task in Tasks())
            {
                Guid guid = Guid.Parse(task.Guid);
                _uniqueIds[guid] = task.UniqueID;

                // The top level hangs below the project summary task, which is not part of the plan.
                MSProject.Task parent = task.OutlineParent;
                var planTask = new PlanTask
                {
                    Guid = guid,
                    UniqueId = task.UniqueID,
                    ParentGuid = parent == null || parent.UniqueID == 0 ? (Guid?)null : Guid.Parse(parent.Guid),
                    Name = task.Name ?? "",
                    IsSummary = Convert.ToBoolean(task.Summary),
                    IsMilestone = Convert.ToBoolean(task.Milestone),
                    IsActive = task.Active,

                    // Manually scheduled tasks may hold a text or nothing instead of a date.
                    Start = task.Start as DateTime?,
                    Finish = task.Finish as DateTime?,
                    DurationMinutes = ToDouble(task.Duration),
                    PercentComplete = (int)ToDouble(task.PercentComplete),
                    WorkPackageIdText = task.GetField(_id),
                    SyncStateText = task.GetField(_state),
                    StatusText = task.GetField(_status),
                    WorkMinutes = ToDouble(task.Work),
                    SpentHours = _spent == null ? (double?)null : ReadNumber(task, _spent.Value),
                };
                plan.Tasks.Add(planTask);
                if (WorkPackageLink.IdOf(planTask) is int linked)
                {
                    // Also completes plans of versions before 0.14.
                    _ledger.Add(linked);
                }

                foreach (MSProject.Assignment assignment in task.Assignments)
                {
                    if (assignment.ResourceType == MSProject.PjResourceTypes.pjResourceTypeWork
                        && Guid.TryParse(assignment.ResourceGuid, out Guid resource) && resource != Guid.Empty)
                    {
                        planTask.Assignments.Add(new PlanAssignment(resource, ToDouble(assignment.Work)));
                    }
                }

                foreach (MSProject.TaskDependency dependency in task.TaskDependencies)
                {
                    // Every link is listed at both of its tasks.
                    if (dependency.To.UniqueID == task.UniqueID && !IsExternal(dependency.To))
                    {
                        plan.Links.Add(ReadLink(dependency, guid));
                    }
                }
            }

            _numbersOfTasks.Restore(plan);
            return plan;
        }

        /// <summary>The work package of the first selected task, null if there is none.</summary>
        public static int? SelectedWorkPackage(MSProject.Project project, FieldNumbers numbers)
        {
            // Null in views without tasks. Blank rows are null too.
            MSProject.Tasks selected = project.Application.ActiveSelection.Tasks;
            MSProject.Task task = selected?.Cast<MSProject.Task>().FirstOrDefault(t => t != null);
            return task == null || IsExternal(task) ? null : WorkPackageLink.IdOf(new PlanTask
            {
                Guid = Guid.Parse(task.Guid),
                UniqueId = task.UniqueID,
                WorkPackageIdText = task.GetField(Field("Text", numbers.Id)),
                SyncStateText = task.GetField(Field("Text", numbers.State)),
            }, ConnectionSettings.ReadNumbers(project) ?? new LinkNumbers());
        }

        /// <summary>People and machines of the plan. Blank rows are null.</summary>
        public static IReadOnlyList<KeyValuePair<Guid, string>> ReadResources(MSProject.Project project) =>
            project.Resources.Cast<MSProject.Resource>()
                .Where(r => r != null && r.Type == MSProject.PjResourceTypes.pjResourceTypeWork)
                .Select(r => new KeyValuePair<Guid, string>(Guid.Parse(r.Guid), r.Name ?? "")).ToList();

        public void Store(Guid taskGuid, int workPackageId, string syncState)
        {
            MSProject.Task task = _project.Tasks.UniqueID[_uniqueIds[taskGuid]];
            task.SetField(_id, workPackageId.ToString(CultureInfo.InvariantCulture));
            task.SetField(_state, syncState);
            _ledger.Add(workPackageId);
            _numbersOfTasks.Set(workPackageId, _uniqueIds[taskGuid]);
        }

        /// <summary>Removes the link to the work package. The next comparison treats the task as new.</summary>
        public void Unlink(Guid taskGuid)
        {
            MSProject.Task task = _project.Tasks.UniqueID[_uniqueIds[taskGuid]];
            task.SetField(_id, "");
            task.SetField(_state, "");
        }

        /// <summary>
        /// Gives the number field for spent time a readable column name. A name chosen by the user stays.
        /// Works on the active plan.
        /// </summary>
        public void NameSpentField()
        {
            if (_spent == null)
            {
                return;
            }

            MSProject.Application application = _project.Application;
            var field = (MSProject.PjCustomField)_spent.Value;
            string name = Texts.Get("SpentColumn");
            bool alerts = application.DisplayAlerts;
            try
            {
                application.DisplayAlerts = false;
                if (!string.IsNullOrEmpty(application.CustomFieldGetName(field)))
                {
                    return;
                }

                // Names are unique. The field chosen before may still have this one.
                foreach (int number in Enumerable.Range(1, 20))
                {
                    var other = (MSProject.PjCustomField)Field("Number", number);
                    if (application.CustomFieldGetName(other) == name)
                    {
                        application.CustomFieldRename(other, "");
                    }
                }

                application.CustomFieldRename(field, name);
            }
            catch (COMException error)
            {
                // Only the heading is missing, the values are not affected.
                Log.Write(error);
            }
            finally
            {
                application.DisplayAlerts = alerts;
            }
        }

        /// <summary>
        /// Takes over progress, status and spent time and adds the rows as new tasks, all as a single undo step. If that
        /// moves any other task, everything is undone: dates are led by Project and must not change here.
        /// </summary>
        public PullResult Apply(IReadOnlyList<PullItem> items, ImportPlan import, IReadOnlyList<ImportRow> rows, string undoLabel)
        {
            NameSpentField();
            MSProject.Application application = _project.Application;
            MSProject.PjCalculation calculation = application.Calculation;
            var result = new PullResult();
            bool completed = false, changed = false;
            application.OpenUndoTransaction(undoLabel);
            try
            {
                Dictionary<Guid, string> before = ReadDates();
                foreach (PullItem item in items)
                {
                    MSProject.Task task = _project.Tasks.UniqueID[_uniqueIds[item.TaskGuid]];
                    if (item.NewPercent != item.OldPercent)
                    {
                        task.PercentComplete = item.NewPercent;
                        changed = true;
                    }

                    if ((item.NewStatus ?? "") != (item.OldStatus ?? ""))
                    {
                        task.SetField(_status, item.NewStatus ?? "");
                        changed = true;
                    }

                    if (item.NewSpentHours is double hours && item.NewSpentHours != item.OldSpentHours)
                    {
                        changed = true;
                        WriteNumber(task, _spent.Value, hours);
                    }
                }

                result.Moved = Moved(before, ReadDates());
                if (result.Moved.Count == 0 && rows.Count > 0)
                {
                    changed = true;
                    application.ScreenUpdating = false;
                    application.Calculation = MSProject.PjCalculation.pjManual;

                    // Otherwise pending changes of the user would look like an effect of the new tasks.
                    application.CalculateProject();
                    AddToPlan(import, rows, result);
                }

                completed = result.Moved.Count == 0 && result.Culprits.Count == 0;
                if (completed)
                {
                    SaveLedger();
                }

                return result;
            }
            finally
            {
                application.Calculation = calculation;
                application.ScreenUpdating = true;
                application.CloseUndoTransaction();
                // Undoing an empty transaction would hit the last change made by the user.
                if (changed && !completed)
                {
                    LoadLedger();
                    application.EditUndo();
                }
            }
        }

        private void AddToPlan(ImportPlan import, IReadOnlyList<ImportRow> rows, PullResult result)
        {
            PlanSnapshot before = Read();
            Dictionary<Guid, string> dates = ReadDates(false);
            var tasks = new Dictionary<int, MSProject.Task>();
            var parents = new HashSet<int?>(rows.Select(r => r.WorkPackage.ParentId));
            foreach (ImportRow row in rows)
            {
                MSProject.Task parent = row.Level > 1 ? tasks[row.WorkPackage.ParentId.Value]
                    : row.ParentTaskGuid is Guid guid ? _project.Tasks.UniqueID[_uniqueIds[guid]] : null;
                tasks[row.WorkPackage.Id] = Create(row, parents.Contains(row.WorkPackage.Id), AddLastChild(row.Name, parent));
            }

            var created = new HashSet<int>(tasks.Keys);
            foreach (KeyValuePair<int, Guid> pair in import.TasksInPlan)
            {
                tasks[pair.Key] = _project.Tasks.UniqueID[_uniqueIds[pair.Value]];
            }

            // Links that push other tasks of the plan are tried at the end.
            int refused = AddLinks(import.Links.Where(l => created.Contains(l.SuccessorId)), tasks).Refused;
            int manual = KeepDates(import, rows);
            ISet<Guid> moved = Moved(dates, ReadDates(false));
            if (moved.Count == 0)
            {
                (List<MSProject.TaskDependency> added, int alsoRefused) =
                    AddLinks(import.Links.Where(l => !created.Contains(l.SuccessorId)), tasks);
                refused += alsoRefused;
                while (added.Count > 0)
                {
                    _project.Application.CalculateProject();
                    ISet<Guid> pushed = Moved(dates, ReadDates(false));
                    if (pushed.Count == 0)
                    {
                        break;
                    }

                    List<MSProject.TaskDependency> causes = added.Where(d => pushed.Contains(Guid.Parse(d.To.Guid))).ToList();
                    foreach (MSProject.TaskDependency link in causes.Count > 0 ? causes : added.ToList())
                    {
                        added.Remove(link);
                        link.Delete();
                        result.LinksLeftOut++;
                    }
                }
            }

            int deviating = Finish(import, rows, tasks);
            PlanSnapshot after = Read();
            Dictionary<Guid, Guid?> outline = after.Tasks.ToDictionary(t => t.Guid, t => t.ParentGuid);
            if (before.Tasks.Any(t => outline[t.Guid] != t.ParentGuid))
            {
                throw new InvalidOperationException(Texts.Get("OutlineChanged"));
            }

            if (moved.Count > 0 || Moved(dates, ReadDates(false)).Count > 0)
            {
                result.Culprits = import.FindCulprits(rows, before);
            }

            result.Import = new ImportResult(created.Count, manual, deviating, refused);
        }

        /// <summary>Adds a task below the last one of the branch, or at the end of the plan if there is no parent.</summary>
        private MSProject.Task AddLastChild(string name, MSProject.Task parent)
        {
            if (parent == null)
            {
                return SetLevel(_project.Tasks.Add(name), 1);
            }

            MSProject.Task last = parent;
            while (last.OutlineChildren.Count > 0)
            {
                last = last.OutlineChildren[last.OutlineChildren.Count];
            }

            MSProject.Task task = last.ID < _project.Tasks.Count ? _project.Tasks.Add(name, last.ID + 1) : _project.Tasks.Add(name);
            return SetLevel(task, parent.OutlineLevel + 1);
        }

        private static MSProject.Task SetLevel(MSProject.Task task, int level)
        {
            task.OutlineLevel = (short)level;
            return task;
        }

        private static ISet<Guid> Moved(Dictionary<Guid, string> before, Dictionary<Guid, string> after) =>
            new HashSet<Guid>(before.Where(p => after.TryGetValue(p.Key, out string dates) && dates != p.Value).Select(p => p.Key));

        /// <summary>
        /// Creates the rows as tasks, as a single undo step. Tasks are scheduled automatically. Where that
        /// would move the dates of OpenProject, the task is scheduled manually instead.
        /// </summary>
        public ImportResult Import(ImportPlan import, IReadOnlyList<ImportRow> rows, string undoLabel)
        {
            NameSpentField();
            MSProject.Application application = _project.Application;
            MSProject.PjCalculation calculation = application.Calculation;
            bool completed = false, changed = false;
            var tasks = new Dictionary<int, MSProject.Task>();
            application.OpenUndoTransaction(undoLabel);
            try
            {
                application.ScreenUpdating = false;
                application.Calculation = MSProject.PjCalculation.pjManual;

                // Project starts no automatically scheduled task before the start of the plan.
                if (rows.Min(r => r.Start) is DateTime first)
                {
                    changed = true;
                    _project.ProjectStart = At(first, DayStart);
                }

                var parents = new HashSet<int?>(rows.Select(r => r.WorkPackage.ParentId));
                foreach (ImportRow row in rows)
                {
                    changed = true;
                    tasks[row.WorkPackage.Id] = Create(row, parents.Contains(row.WorkPackage.Id),
                        SetLevel(_project.Tasks.Add(row.Name), row.Level));
                }

                int failedLinks = AddLinks(import.Links, tasks).Refused;
                int manual = KeepDates(import, rows);
                int deviating = Finish(import, rows, tasks);
                SaveLedger();
                completed = true;
                return new ImportResult(tasks.Count, manual, deviating, failedLinks);
            }
            finally
            {
                application.Calculation = calculation;
                application.ScreenUpdating = true;
                application.CloseUndoTransaction();
                if (changed && !completed)
                {
                    LoadLedger();
                    application.EditUndo();
                }
            }
        }

        private (List<MSProject.TaskDependency> Added, int Refused) AddLinks(IEnumerable<ImportLink> links,
            IReadOnlyDictionary<int, MSProject.Task> tasks)
        {
            var added = new List<MSProject.TaskDependency>();
            int refused = 0;
            foreach (ImportLink link in links)
            {
                if (tasks.TryGetValue(link.PredecessorId, out MSProject.Task predecessor)
                    && tasks.TryGetValue(link.SuccessorId, out MSProject.Task successor))
                {
                    try
                    {
                        // Minutes. Project accepts whole numbers only, no double.
                        added.Add(successor.TaskDependencies.Add(predecessor, MSProject.PjTaskLinkType.pjFinishToStart,
                            (int)Math.Round(link.LagDays * _project.HoursPerDay * 60)));
                    }
                    catch (COMException error)
                    {
                        // Project refuses links that are circular by way of a summary.
                        Log.Write(error);
                        refused++;
                    }
                }
            }

            return (added, refused);
        }

        /// <summary>Schedules tasks manually until all have the dates of OpenProject. Returns how many.</summary>
        private int KeepDates(ImportPlan import, IReadOnlyList<ImportRow> rows)
        {
            int manual = 0;
            Dictionary<int, ImportRow> byId = rows.ToDictionary(r => r.WorkPackage.Id);
            while (true)
            {
                _project.Application.CalculateProject();
                IReadOnlyList<Guid> deviations = import.FindDeviations(Read());
                int before = manual;
                foreach (Guid guid in deviations)
                {
                    MSProject.Task task = _project.Tasks.UniqueID[_uniqueIds[guid]];
                    if (!Convert.ToBoolean(task.Manual))
                    {
                        ImportRow row = byId[int.Parse(task.GetField(_id), CultureInfo.InvariantCulture)];
                        task.Manual = true;
                        task.Start = StartOf(row);
                        task.Finish = row.IsMilestone ? StartOf(row) : At(row.Finish.Value, DayEnd);
                        manual++;
                    }
                }

                if (manual == before)
                {
                    return manual;
                }
            }
        }

        /// <summary>Progress comes last, because it fixes the start. Returns how many tasks have other dates than in OpenProject.</summary>
        private int Finish(ImportPlan import, IReadOnlyList<ImportRow> rows, IReadOnlyDictionary<int, MSProject.Task> tasks)
        {
            var parents = new HashSet<int?>(rows.Select(r => r.WorkPackage.ParentId));
            foreach (ImportRow row in rows)
            {
                if (!parents.Contains(row.WorkPackage.Id) && row.Start != null && row.WorkPackage.PercentageDone > 0)
                {
                    tasks[row.WorkPackage.Id].PercentComplete = row.WorkPackage.PercentageDone.Value;
                }

                _ledger.Add(row.WorkPackage);
            }

            _project.Application.CalculateProject();
            return import.FindDeviations(Read()).Count;
        }

        private MSProject.Task Create(ImportRow row, bool isSummary, MSProject.Task task)
        {
            task.Manual = false;
            if (!isSummary && row.IsMilestone)
            {
                task.Duration = 0;
            }

            if (!isSummary && row.Start != null)
            {
                task.Start = StartOf(row);
                if (!row.IsMilestone)
                {
                    object minutes = _project.Application.DateDifference(
                        StartOf(row), At(row.Finish.Value, DayEnd), (object)_project.Calendar);

                    // Zero would turn work on a weekend into a milestone.
                    task.Duration = Math.Max(Convert.ToInt32(minutes), 1);
                }
            }

            var planTask = new PlanTask { Guid = Guid.Parse(task.Guid), IsSummary = isSummary };
            task.SetField(_id, row.WorkPackage.Id.ToString(CultureInfo.InvariantCulture));
            task.SetField(_state, SyncState.For(planTask, row.WorkPackage, null).ToString());
            task.SetField(_status, row.WorkPackage.StatusName ?? "");
            if (_spent != null && row.WorkPackage.SpentHours > 0)
            {
                WriteNumber(task, _spent.Value, (double)row.WorkPackage.SpentHours.Value);
            }

            return task;
        }

        // As object: with the dynamic values of the interop types, calls would be bound at run time,
        // which Project does not support.
        private object DayStart => _project.DefaultStartTime;
        private object DayEnd => _project.DefaultFinishTime;

        private DateTime StartOf(ImportRow row) => At(row.Start.Value, DayStart);

        private static DateTime At(DateTime day, object time) => day.Date + Convert.ToDateTime(time).TimeOfDay;

        private Dictionary<Guid, string> ReadDates(bool withSummaries = true)
        {
            var dates = new Dictionary<Guid, string>();
            foreach (MSProject.Task task in Tasks())
            {
                if (!withSummaries && Convert.ToBoolean(task.Summary))
                {
                    continue;
                }

                object start = task.Start, finish = task.Finish;
                dates[Guid.Parse(task.Guid)] = string.Format(CultureInfo.InvariantCulture, "{0:s}|{1:s}", start, finish);
            }

            return dates;
        }

        /// <summary>Names of the chosen fields that already hold content not written by MSOPx.</summary>
        public ISet<string> FindOccupiedFields(bool checkTexts, bool checkNumber)
        {
            var occupied = new SortedSet<string>();
            if (checkNumber && _spent != null)
            {
                // A calculated field looks empty at times, but cannot be written.
                if (!string.IsNullOrEmpty(_project.Application.CustomFieldGetFormula((MSProject.PjCustomField)_spent.Value))
                    || Tasks().Any(t => ReadNumber(t, _spent.Value) != 0))
                {
                    occupied.Add("Number" + _numbers.Spent);
                }
            }

            if (!checkTexts)
            {
                return occupied;
            }

            foreach (MSProject.Task task in Tasks())
            {
                string state = task.GetField(_state);
                if (SyncState.TryParse(state, out _))
                {
                    continue;
                }

                void Check(MSProject.PjField field, int number)
                {
                    if (!string.IsNullOrEmpty(task.GetField(field)))
                    {
                        occupied.Add("Text" + number);
                    }
                }

                Check(_id, _numbers.Id);
                Check(_status, _numbers.Status);
                Check(_state, _numbers.State);
            }

            return occupied;
        }

        /// <summary>Tasks of this plan. Blank rows are null, tasks of other plans are shown as external.</summary>
        private IEnumerable<MSProject.Task> Tasks()
        {
            foreach (MSProject.Task task in _project.Tasks)
            {
                if (task != null && !IsExternal(task))
                {
                    yield return task;
                }
            }
        }

        private static bool IsExternal(MSProject.Task task) => Convert.ToBoolean(task.ExternalTask);

        private static PlanLink ReadLink(MSProject.TaskDependency dependency, Guid successor)
        {
            MSProject.Task from = dependency.From;
            bool isExternal = IsExternal(from);
            var link = new PlanLink
            {
                PredecessorGuid = isExternal ? Guid.Empty : Guid.Parse(from.Guid),
                SuccessorGuid = successor,
                IsExternal = isExternal,
                Type = ReadLinkType(dependency.Type),
                Lag = ToDouble(dependency.Lag),
                LagKind = LagKind.Working,
            };

            // PjFormatUnit. The values from 35 on mean "estimated". Lags are minutes, except for percent.
            switch ((int)dependency.LagType)
            {
                case 4: case 6: case 8: case 10: case 12:
                case 36: case 38: case 40: case 42: case 44:
                    link.LagKind = LagKind.Elapsed;
                    break;
                case 19: case 51:
                    link.LagKind = LagKind.Percent;
                    break;
                case 20: case 52:
                    link.LagKind = LagKind.Elapsed;
                    link.Lag = link.Lag / 100 * ToDouble(from.Duration);
                    break;
            }

            return link;
        }

        private static LinkType ReadLinkType(MSProject.PjTaskLinkType type)
        {
            switch (type)
            {
                case MSProject.PjTaskLinkType.pjStartToStart: return LinkType.StartToStart;
                case MSProject.PjTaskLinkType.pjFinishToFinish: return LinkType.FinishToFinish;
                case MSProject.PjTaskLinkType.pjStartToFinish: return LinkType.StartToFinish;
                default: return LinkType.FinishToStart;
            }
        }

        /// <summary>By enum name, because the field names shown in Project depend on its language.</summary>
        private static MSProject.PjField Field(string kind, int number) => (MSProject.PjField)Enum.Parse(
            typeof(MSProject.PjField), "pjTask" + kind + number.ToString(CultureInfo.InvariantCulture));

        /// <summary>Project takes and returns field contents as text in the format of Windows.</summary>
        private static double ReadNumber(MSProject.Task task, MSProject.PjField field) =>
            double.TryParse(task.GetField(field), NumberStyles.Number, CultureInfo.CurrentCulture, out double value) ? value : 0;

        private static void WriteNumber(MSProject.Task task, MSProject.PjField field, double value)
        {
            task.SetField(field, value.ToString("0.##", CultureInfo.CurrentCulture));
            if (Math.Abs(ReadNumber(task, field) - value) > 0.005)
            {
                throw new InvalidOperationException(Texts.Get("NumberNotStored"));
            }
        }

        private static double ToDouble(object value) =>
            value is string || value == null ? 0 : Convert.ToDouble(value, CultureInfo.InvariantCulture);
    }

    /// <summary>If <see cref="Moved"/> or <see cref="Culprits"/> has entries, nothing was taken over.</summary>
    internal sealed class PullResult
    {
        /// <summary>Tasks whose dates changed because of progress.</summary>
        public ISet<Guid> Moved { get; set; } = new HashSet<Guid>();

        /// <summary>New rows that would have moved other tasks.</summary>
        public IReadOnlyList<ImportRow> Culprits { get; set; } = new ImportRow[0];

        /// <summary>Relations to tasks of the plan that would have moved them.</summary>
        public int LinksLeftOut { get; set; }

        /// <summary>Null if no tasks were added.</summary>
        public ImportResult Import { get; set; }
    }

    internal sealed class ImportResult
    {
        public ImportResult(int created, int manual, int deviating, int failedLinks)
        {
            Created = created;
            Manual = manual;
            Deviating = deviating;
            FailedLinks = failedLinks;
        }

        public int Created { get; }

        /// <summary>Tasks scheduled manually to keep their dates.</summary>
        public int Manual { get; }

        /// <summary>Tasks whose dates still differ from OpenProject.</summary>
        public int Deviating { get; }

        public int FailedLinks { get; }
    }
}
