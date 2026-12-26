using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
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
        private readonly TaskWriter _writer;
        private readonly MSProject.PjField _id;
        private readonly MSProject.PjField _status;
        private readonly MSProject.PjField _state;
        private readonly MSProject.PjField? _spent;
        private readonly Dictionary<Guid, int> _uniqueIds = new Dictionary<Guid, int>();

        /// <summary>The resources created for people who had none, by the GUID that stands for them in the preview.</summary>
        private readonly Dictionary<Guid, Guid> _created = new Dictionary<Guid, Guid>();

        private LinkLedger _ledger;
        private string _savedLedger;
        private LinkNumbers _numbersOfTasks;

        /// <summary>Null if the plan has none.</summary>
        private string _savedNumbers;

        public ProjectAdapter(MSProject.Project project, FieldNumbers numbers)
        {
            _project = project;
            _numbers = numbers;
            _writer = new TaskWriter(project);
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

        /// <summary>Also reads what the earned value needs. Takes longer, so only on demand.</summary>
        public bool ReadsCosts { get; set; }

        public string CurrencySymbol => _project.CurrencySymbol;

        public static bool CalculatesCosts(MSProject.Project project) => Convert.ToBoolean((object)project.AutoCalcCosts);

        /// <summary>
        /// Allows to write actual costs. Project sets those of finished tasks to zero then, so they are put back.
        /// </summary>
        public static void StopCalculatingCosts(MSProject.Project project)
        {
            MSProject.Application application = project.Application;
            bool completed = false;
            application.OpenUndoTransaction(Texts.Get("Setting_EarnedValue"));
            try
            {
                var costs = new List<(MSProject.Task Task, double Sum, List<(MSProject.Assignment Assignment, double Cost)> Parts)>();
                foreach (MSProject.Task task in project.Tasks)
                {
                    if (task != null && !IsExternal(task) && !Convert.ToBoolean(task.Summary) && ToDouble((object)task.ActualCost) != 0)
                    {
                        costs.Add((task, ToDouble((object)task.ActualCost), task.Assignments.Cast<MSProject.Assignment>()
                            .Select(a => (a, ToDouble((object)a.ActualCost))).ToList()));
                    }
                }

                project.AutoCalcCosts = false;
                foreach ((MSProject.Task task, double sum, List<(MSProject.Assignment Assignment, double Cost)> parts) in costs)
                {
                    foreach ((MSProject.Assignment assignment, double cost) in parts)
                    {
                        if (Math.Abs(ToDouble((object)assignment.ActualCost) - cost) > 0.005)
                        {
                            assignment.ActualCost = cost;
                        }
                    }

                    if (Math.Abs(ToDouble((object)task.ActualCost) - sum) > 0.005)
                    {
                        task.ActualCost = sum;
                    }
                }

                completed = true;
            }
            finally
            {
                application.CloseUndoTransaction();
                if (!completed)
                {
                    application.EditUndo();
                }
            }
        }

        public PlanSnapshot Read()
        {
            var plan = new PlanSnapshot { MinutesPerDay = (int)Math.Round(_project.HoursPerDay * 60), Ledger = _ledger };
            _uniqueIds.Clear();
            foreach (KeyValuePair<Guid, string> resource in ReadResources(_project))
            {
                plan.Resources[resource.Key] = resource.Value;
            }

            if (ReadsCosts)
            {
                // Without a date Project returns a text.
                plan.StatusDate = (object)_project.StatusDate as DateTime?;
                plan.CanWriteCosts = !CalculatesCosts(_project);
                ReadRates(plan);
            }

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
                    HasStarted = (object)task.ActualStart is DateTime,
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
                        planTask.Assignments.Add(new PlanAssignment(resource, ToDouble(assignment.Work),
                            ReadsCosts ? Convert.ToInt32((object)assignment.CostRateTable, CultureInfo.InvariantCulture) : 0));
                    }
                }

                if (ReadsCosts)
                {
                    planTask.Costs = ReadCosts(task);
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

        private void ReadRates(PlanSnapshot plan)
        {
            foreach (MSProject.Resource resource in _project.Resources)
            {
                if (resource == null || resource.Type != MSProject.PjResourceTypes.pjResourceTypeWork)
                {
                    continue;
                }

                var rates = new List<PlanRate>();
                for (int table = 1; table <= 5; table++)
                {
                    foreach (MSProject.PayRate rate in resource.CostRateTables[table].PayRates)
                    {
                        object from = rate.EffectiveDate, text = rate.StandardRate;
                        if (PlanRate.Parse(text as string, _project.CurrencySymbol, CultureInfo.CurrentCulture) is decimal perHour)
                        {
                            rates.Add(new PlanRate(table - 1, from as DateTime? ?? DateTime.MinValue, perHour));
                        }
                    }
                }

                plan.Rates[Guid.Parse(resource.Guid)] = rates;
            }
        }

        private static PlanCosts ReadCosts(MSProject.Task task)
        {
            decimal Money(object value) => Math.Round((decimal)ToDouble(value), 4);
            return new PlanCosts
            {
                Actual = Money(task.ActualCost),
                Performed = Money(task.ACWP),
                HasBaseline = (object)task.BaselineStart is DateTime,
                Baseline = Money(task.BaselineCost),
                Earned = Money(task.BCWP),
                PhysicalPercent = (int)ToDouble(task.PhysicalPercentComplete),
                UsesPhysicalPercent = task.EarnedValueMethod == MSProject.PjEarnedValueMethod.pjPhysicalPercentComplete,
                HasOtherCosts = ToDouble(task.FixedCost) != 0 || task.Assignments.Cast<MSProject.Assignment>()
                    .Any(a => a.ResourceType != MSProject.PjResourceTypes.pjResourceTypeWork),
            };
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

        /// <summary>Creates work resources with the default values of Project, all of them or none. One step to undo.</summary>
        public static IReadOnlyList<Guid> CreateResources(MSProject.Project project, IEnumerable<string> names, string undoLabel)
        {
            MSProject.Application application = project.Application;
            var created = new List<Guid>();
            bool completed = false;
            application.OpenUndoTransaction(undoLabel);
            try
            {
                foreach (string name in names)
                {
                    created.Add(AddResource(project, name));
                }

                completed = true;
            }
            finally
            {
                application.CloseUndoTransaction();
                if (!completed && created.Count > 0)
                {
                    application.EditUndo();
                }
            }

            return created;
        }

        private static Guid AddResource(MSProject.Project project, string name) => Guid.Parse(project.Resources.Add(name).Guid);

        /// <summary>Call within an undo transaction. Returns true if the plan was changed.</summary>
        private bool CreatePeople(IReadOnlyDictionary<Guid, MissingPerson> people)
        {
            _created.Clear();
            foreach (KeyValuePair<Guid, MissingPerson> person in people)
            {
                _created[person.Key] = AddResource(_project, person.Value.Name);
            }

            return people.Count > 0;
        }

        /// <summary>The resource in the plan, also for people who had none in the preview.</summary>
        private Guid? InPlan(Guid? resource) =>
            resource is Guid guid && _created.TryGetValue(guid, out Guid created) ? created : resource;

        public void Store(Guid taskGuid, int workPackageId, string syncState)
        {
            MSProject.Task task = TaskOf(taskGuid);
            task.SetField(_id, workPackageId.ToString(CultureInfo.InvariantCulture));
            task.SetField(_state, syncState);
            _ledger.Add(workPackageId);
            _numbersOfTasks.Set(workPackageId, _uniqueIds[taskGuid]);
        }

        /// <summary>Removes the link to the work package. The next comparison treats the task as new.</summary>
        public void Unlink(Guid taskGuid)
        {
            MSProject.Task task = TaskOf(taskGuid);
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
        /// Takes over the values and adds the rows as new tasks, all as a single undo step. Dates change only where
        /// the user has chosen it. If anything else moves, everything is undone.
        /// </summary>
        /// <param name="people">Gets a resource each, by the GUID used in the changes and rows.</param>
        /// <param name="mayPush">
        /// False: if the chosen dates move other tasks along, undo everything and return <see cref="PullResult.Pushed"/>.
        /// </param>
        public PullResult Apply(IReadOnlyList<PullItem> items, IReadOnlyList<PullChange> changes, ImportPlan import,
            IReadOnlyList<ImportRow> rows, IReadOnlyDictionary<Guid, MissingPerson> people, IReadOnlyList<RenamedPerson> renamed,
            bool mayPush, string undoLabel)
        {
            NameSpentField();
            MSProject.Application application = _project.Application;
            MSProject.PjCalculation calculation = application.Calculation;
            var result = new PullResult();
            bool completed = false, changed = false;
            application.OpenUndoTransaction(undoLabel);
            try
            {
                if (changes.Count > 0 || rows.Count > 0 || items.Any(i => i.NewCosts != null || i.NewPhysicalPercent != null))
                {
                    application.ScreenUpdating = false;
                    application.Calculation = MSProject.PjCalculation.pjManual;

                    // Otherwise pending changes of the user would look like an effect of this.
                    application.CalculateProject();
                }

                PullChange[] dates = changes.Where(c => c.Field == PlanField.Dates).ToArray();
                if (dates.Length > 0)
                {
                    PlanSnapshot before = Read();
                    foreach (PullChange change in dates)
                    {
                        changed = true;
                        _writer.SetDates(TaskOf(change.Task.Guid), change.NewStart.Value, change.NewFinish.Value);
                    }

                    application.CalculateProject();
                    PlanSnapshot after = Read();
                    result.Reject(PullDiff.FindUnreachable(dates, after), "DateNotReachable");
                    IReadOnlyList<PlanMove> pushed = PullDiff.FindPushed(dates, before, after);
                    if (result.Rejected.Count == 0 && !mayPush)
                    {
                        result.Pushed = pushed;
                    }

                    if (result.Rejected.Count > 0 || result.Pushed.Count > 0)
                    {
                        return result;
                    }
                }

                changed |= CreatePeople(people);
                foreach (RenamedPerson person in renamed)
                {
                    changed = true;
                    ResourceOf(person.Resource).Name = person.NewName;
                }

                // Less progress makes room for less effort, more progress needs the effort first.
                changed |= Write(items.Where(i => i.NewPercent < i.OldPercent).ToList(), result);
                PullChange[] values = changes.Where(c => c.Field != PlanField.Dates).ToArray();
                if (result.Rejected.Count == 0 && values.Length > 0)
                {
                    changed = true;
                    Write(values, result);
                }

                if (result.Rejected.Count == 0)
                {
                    changed |= Write(items.Where(i => i.NewPercent >= i.OldPercent).ToList(), result);
                }

                if (result.Rejected.Count == 0)
                {
                    // Last, because a person that goes takes the costs along.
                    changed |= WriteEarnedValue(items.Where(i => i.NewCosts != null || i.NewPhysicalPercent != null).ToList(), result);
                }

                if (result.Rejected.Count == 0)
                {
                    foreach (IGrouping<Guid, PullChange> task in changes.GroupBy(c => c.Task.Guid))
                    {
                        TaskOf(task.Key).SetField(_state, PullDiff.StateAfter(task.First().Task, task));
                    }

                    if (rows.Count > 0)
                    {
                        changed = true;
                        AddToPlan(import, rows, result);
                    }
                }

                completed = result.Rejected.Count == 0;
                if (completed)
                {
                    SaveLedger();
                    result.People = new Dictionary<Guid, Guid>(_created);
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

        /// <summary>Progress, status and spent time. Returns false if there was nothing to write.</summary>
        private bool Write(IReadOnlyList<PullItem> items, PullResult result)
        {
            if (items.Count == 0)
            {
                return false;
            }

            Dictionary<Guid, string> before = ReadDates();
            foreach (PullItem item in items)
            {
                MSProject.Task task = TaskOf(item.TaskGuid);
                if (item.NewPercent != item.OldPercent)
                {
                    task.PercentComplete = item.NewPercent;
                }

                if ((item.NewStatus ?? "") != (item.OldStatus ?? ""))
                {
                    task.SetField(_status, item.NewStatus ?? "");
                }

                if (item.NewSpentHours is double hours && item.NewSpentHours != item.OldSpentHours)
                {
                    WriteNumber(task, _spent.Value, hours);
                }
            }

            RecalculateIfManual();
            var culprits = new HashSet<Guid>(PullDiff.FindCulprits(items, Moved(before, ReadDates())));
            result.Reject(items.Where(i => culprits.Contains(i.TaskGuid)), "WouldMoveDates");
            return true;
        }

        /// <summary>
        /// Actual costs and physical progress. Day by day, because Project would spread a sum over the planned time, and
        /// costs of a task planned after the status date would not count.
        /// </summary>
        private bool WriteEarnedValue(IReadOnlyList<PullItem> items, PullResult result)
        {
            if (items.Count == 0)
            {
                return false;
            }

            Dictionary<Guid, string> before = ReadDates(withDurations: true);
            foreach (PullItem item in items)
            {
                MSProject.Task task = TaskOf(item.TaskGuid);
                if (item.NewPhysicalPercent is int percent)
                {
                    // Project spreads the value up to the current status date, but only if it changes.
                    task.EarnedValueMethod = MSProject.PjEarnedValueMethod.pjPhysicalPercentComplete;
                    task.PhysicalPercentComplete = 0;
                    if (percent > 0)
                    {
                        task.PhysicalPercentComplete = percent;
                    }
                }

                if (item.NewCosts != null)
                {
                    WriteCosts(task, item.NewCosts);
                }
            }

            RecalculateIfManual();
            ISet<Guid> moved = Moved(before, ReadDates(withDurations: true));
            result.Reject(items.Where(i => moved.Contains(i.TaskGuid)), "CostsWouldMoveDates");
            return true;
        }

        private static void WriteCosts(MSProject.Task task, IReadOnlyList<DayCost> costs)
        {
            List<MSProject.Assignment> assignments = task.Assignments.Cast<MSProject.Assignment>()
                .Where(a => a.ResourceType == MSProject.PjResourceTypes.pjResourceTypeWork).ToList();
            if (assignments.Count == 0)
            {
                task.ActualCost = (double)costs.Sum(c => c.Cost);
                return;
            }

            task.ActualCost = 0;

            // Costs of somebody who is not assigned go to the first one. Writing a day replaces its value.
            int IndexOf(Guid resource) => Math.Max(0, assignments.FindIndex(a =>
                Guid.TryParse(a.ResourceGuid, out Guid guid) && guid == resource));
            foreach (var part in costs.GroupBy(c => (c.Day, Index: IndexOf(c.Resource))))
            {
                MSProject.TimeScaleValues values = assignments[part.Key.Index].TimeScaleData(part.Key.Day, part.Key.Day,
                    MSProject.PjAssignmentTimescaledData.pjAssignmentTimescaledActualCost, MSProject.PjTimescaleUnit.pjTimescaleDays, 1);
                values[1].Value = (double)part.Sum(c => c.Cost);
            }
        }

        /// <summary>Name, effort and person.</summary>
        private void Write(IReadOnlyList<PullChange> changes, PullResult result)
        {
            Dictionary<Guid, string> before = ReadDates(withDurations: true);

            // A person can only go together with the effort, and an effort has to be there before the person comes.
            foreach (PullChange change in changes.OrderBy(c =>
                c.Field == PlanField.Effort ? 1 : c.Field == PlanField.Assignee && c.NewResource != null ? 2 : 0))
            {
                MSProject.Task task = TaskOf(change.Task.Guid);
                switch (change.Field)
                {
                    case PlanField.Name:
                        task.Name = change.NewName;
                        break;
                    case PlanField.Effort:
                        _writer.SetEffort(task, change.NewHours);
                        break;
                    case PlanField.Assignee:
                        double cost = ToDouble((object)task.ActualCost);
                        if (!_writer.SetPerson(task, InPlan(change.NewResource)))
                        {
                            result.Reject(new[] { change }, "WouldLoseActualWork");
                        }
                        else if (ReadsCosts && !CalculatesCosts(_project) && Math.Abs(ToDouble((object)task.ActualCost) - cost) > 0.005)
                        {
                            task.ActualCost = cost;
                        }

                        break;
                    default:
                        throw new ArgumentOutOfRangeException(nameof(changes));
                }
            }

            RecalculateIfManual();
            result.Reject(PullDiff.FindCulprits(changes, Moved(before, ReadDates(withDurations: true))), "WouldChangeDuration");
        }

        private void RecalculateIfManual()
        {
            if (_project.Application.Calculation == MSProject.PjCalculation.pjManual)
            {
                _project.Application.CalculateProject();
            }
        }

        private MSProject.Resource ResourceOf(Guid guid) => _project.Resources.Cast<MSProject.Resource>()
            .First(r => r != null && Guid.Parse(r.Guid) == guid);

        private MSProject.Task TaskOf(Guid guid) => _project.Tasks.UniqueID[_uniqueIds[guid]];

        private void AddToPlan(ImportPlan import, IReadOnlyList<ImportRow> rows, PullResult result)
        {
            PlanSnapshot before = Read();
            Dictionary<Guid, string> dates = ReadDates(withSummaries: false);
            var tasks = new Dictionary<int, MSProject.Task>();
            var parents = new HashSet<int?>(rows.Select(r => r.WorkPackage.ParentId));
            foreach (ImportRow row in rows)
            {
                MSProject.Task parent = row.Level > 1 ? tasks[row.WorkPackage.ParentId.Value]
                    : row.ParentTaskGuid is Guid guid ? TaskOf(guid) : null;
                tasks[row.WorkPackage.Id] = Create(row, parents.Contains(row.WorkPackage.Id), AddLastChild(row.Name, parent));
            }

            var created = new HashSet<int>(tasks.Keys);
            foreach (KeyValuePair<int, Guid> pair in import.TasksInPlan)
            {
                tasks[pair.Key] = TaskOf(pair.Value);
            }

            // Links that push other tasks of the plan are tried at the end.
            int refused = AddLinks(import.Links.Where(l => created.Contains(l.SuccessorId)), tasks).Refused;
            int manual = KeepDates(import, rows);
            ISet<Guid> moved = Moved(dates, ReadDates(withSummaries: false));
            if (moved.Count == 0)
            {
                (List<MSProject.TaskDependency> added, int alsoRefused) =
                    AddLinks(import.Links.Where(l => !created.Contains(l.SuccessorId)), tasks);
                refused += alsoRefused;
                while (added.Count > 0)
                {
                    _project.Application.CalculateProject();
                    ISet<Guid> pushed = Moved(dates, ReadDates(withSummaries: false));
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

            if (moved.Count > 0 || Moved(dates, ReadDates(withSummaries: false)).Count > 0)
            {
                result.Reject(import.FindCulprits(rows, before), "WouldMoveOthers");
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
        /// would move the dates of OpenProject, the task is scheduled manually instead. Nothing can be saved meanwhile.
        /// </summary>
        /// <param name="people">Gets a resource each, by the GUID used in the rows.</param>
        /// <param name="onStep">
        /// Called several times a second with the number of tasks so far, and at the end with all of them. Project draws
        /// until it has completed. If it throws, everything is undone.
        /// </param>
        public async Task<ImportResult> ImportAsync(ImportPlan import, IReadOnlyList<ImportRow> rows,
            IReadOnlyDictionary<Guid, MissingPerson> people, string undoLabel, Func<int, Task> onStep)
        {
            const int StepMilliseconds = 200, VisibleRows = 20;
            NameSpentField();
            ShowTasks();
            MSProject.Application application = _project.Application;
            MSProject.PjCalculation calculation = application.Calculation;
            bool completed = false, changed = false;
            var tasks = new Dictionary<int, MSProject.Task>();
            DateTime projectStart = Convert.ToDateTime((object)_project.ProjectStart);

            // Between the steps Project may save automatically. After that it can undo nothing of the import.
            void HoldSave(MSProject.Project project, bool saveAs, ref bool cancel)
            {
                cancel = true;
                Log.Write("Import: saving held back");
            }

            WasSavedMeanwhile = false;
            application.ProjectBeforeSave += HoldSave;
            application.OpenUndoTransaction(undoLabel);
            try
            {
                application.Calculation = MSProject.PjCalculation.pjManual;
                changed = CreatePeople(people);
                application.ScreenUpdating = false;

                // Project starts no automatically scheduled task before the start of the plan.
                if (rows.Min(r => r.Start) is DateTime first)
                {
                    changed = true;
                    _project.ProjectStart = _writer.StartOf(first);
                }

                var parents = new HashSet<int?>(rows.Select(r => r.WorkPackage.ParentId));
                IntPtr window = new MainRibbon.ProjectWindow().Handle;
                Stopwatch watch = Stopwatch.StartNew();
                foreach (ImportRow row in rows)
                {
                    changed = true;
                    tasks[row.WorkPackage.Id] = Create(row, parents.Contains(row.WorkPackage.Id),
                        SetLevel(_project.Tasks.Add(row.Name), row.Level));
                    if (watch.ElapsedMilliseconds >= StepMilliseconds || tasks.Count == rows.Count)
                    {
                        application.ScreenUpdating = true;
                        // The row ends up at the top. The newest ones shall be seen below it.
                        GoTo(Math.Max(1, tasks.Count - VisibleRows), null);
                        await onStep(tasks.Count);

                        // Meanwhile Project has only begun to draw again. That would leave an empty table until the next step.
                        MainRibbon.ProjectWindow.Redraw(window);
                        application.ScreenUpdating = false;
                        watch.Restart();
                    }
                }


                int failedLinks = AddLinks(import.Links, tasks).Refused;
                int manual = KeepDates(import, rows);
                int deviating = Finish(import, rows, tasks);
                SaveLedger();
                completed = true;
                return new ImportResult(tasks.Count, manual, deviating, failedLinks) { People = new Dictionary<Guid, Guid>(_created) };
            }
            finally
            {
                application.Calculation = calculation;
                application.ScreenUpdating = true;
                if (completed)
                {
                    // Project can undo this too. As a step of its own it would hide the import from the user.
                    GoTo(1, _project.ProjectStart);
                }

                application.CloseUndoTransaction();
                try
                {
                    if (changed && !completed)
                    {
                        LoadLedger();
                        UndoImport(undoLabel, projectStart);
                    }
                }
                finally
                {
                    application.ProjectBeforeSave -= HoldSave;
                }
            }
        }

        /// <summary>True if the last import could not be undone and was removed from the plan instead.</summary>
        public bool WasSavedMeanwhile { get; private set; }

        /// <summary>The plan had no tasks before. If it has been saved all the same, Project cannot undo any more.</summary>
        private void UndoImport(string undoLabel, DateTime projectStart)
        {
            MSProject.Application application = _project.Application;
            try
            {
                application.EditUndo();
                return;
            }
            catch (COMException error)
            {
                Log.Write(error);
            }

            WasSavedMeanwhile = true;
            application.OpenUndoTransaction(undoLabel);
            try
            {
                // From the end, because a summary takes its children along.
                for (int i = _project.Tasks.Count; i > 0; i--)
                {
                    _project.Tasks[i]?.Delete();
                }

                foreach (Guid resource in _created.Values)
                {
                    ResourceOf(resource).Delete();
                }

                _project.ProjectStart = projectStart;
            }
            finally
            {
                application.CloseUndoTransaction();
            }
        }

        /// <summary>Shows the Gantt chart unless a view with a table of tasks is active.</summary>
        private void ShowTasks()
        {
            try
            {
                var tables = new[] { MSProject.PjViewScreen.pjGantt, MSProject.PjViewScreen.pjTaskSheet, MSProject.PjViewScreen.pjTaskUsage };
                string current = _project.CurrentView;
                if (!_project.Views.Cast<MSProject.View>().Any(v => v.Name == current && v.Single && tables.Contains(v.Screen)))
                {
                    // By number, because the names depend on the language.
                    _project.Application.ViewApplyEx(BuiltInView: MSProject.PjViewType.pjViewGantt);
                }
            }
            catch (COMException error)
            {
                // Only the display is concerned.
                Log.Write(error);
            }
        }

        private void GoTo(int id, object date)
        {
            try
            {
                _project.Application.EditGoTo(id, date ?? Type.Missing);
            }
            catch (COMException error)
            {
                Log.Write(error);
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
                    MSProject.Task task = TaskOf(guid);
                    if (!Convert.ToBoolean(task.Manual))
                    {
                        ImportRow row = byId[int.Parse(task.GetField(_id), CultureInfo.InvariantCulture)];
                        _writer.Pin(task, row.Start.Value, row.Finish.Value, row.IsMilestone);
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
                _writer.SetNewDates(task, row.Start.Value, row.Finish.Value, row.IsMilestone);
            }

            if (row.EstimatedHours != null)
            {
                _writer.SetEffort(task, row.EstimatedHours);
            }

            if (row.ResourceGuid != null)
            {
                _writer.SetPerson(task, InPlan(row.ResourceGuid));
            }

            var planTask = new PlanTask { Guid = Guid.Parse(task.Guid), IsSummary = isSummary };
            task.SetField(_id, row.WorkPackage.Id.ToString(CultureInfo.InvariantCulture));
            task.SetField(_state, row.StateFor(planTask).ToString());
            task.SetField(_status, row.WorkPackage.StatusName ?? "");
            if (_spent != null && row.WorkPackage.SpentHours > 0)
            {
                WriteNumber(task, _spent.Value, (double)row.WorkPackage.SpentHours.Value);
            }

            return task;
        }

        private Dictionary<Guid, string> ReadDates(bool withSummaries = true, bool withDurations = false)
        {
            var dates = new Dictionary<Guid, string>();
            foreach (MSProject.Task task in Tasks())
            {
                if (!withSummaries && Convert.ToBoolean(task.Summary))
                {
                    continue;
                }

                object start = task.Start, finish = task.Finish;
                dates[Guid.Parse(task.Guid)] = string.Format(CultureInfo.InvariantCulture, "{0:s}|{1:s}", start, finish)
                    + (withDurations ? "|" + ToDouble(task.Duration).ToString(CultureInfo.InvariantCulture) : "");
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

    /// <summary>If <see cref="Rejected"/> or <see cref="Pushed"/> has entries, nothing was taken over.</summary>
    internal sealed class PullResult
    {
        /// <summary>Items, changes and rows to leave out, with the key of the text that tells why.</summary>
        public Dictionary<object, string> Rejected { get; } = new Dictionary<object, string>();

        /// <summary>Tasks that the chosen dates move along. The user has to agree first.</summary>
        public IReadOnlyList<PlanMove> Pushed { get; set; } = new PlanMove[0];

        /// <summary>Relations to tasks of the plan that would have moved them.</summary>
        public int LinksLeftOut { get; set; }

        /// <summary>Null if no tasks were added.</summary>
        public ImportResult Import { get; set; }

        /// <summary>The created resources by the GUID that stood for them before.</summary>
        public IReadOnlyDictionary<Guid, Guid> People { get; set; } = new Dictionary<Guid, Guid>();

        public void Reject(IEnumerable<object> tags, string reason)
        {
            foreach (object tag in tags)
            {
                Rejected[tag] = reason;
            }
        }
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

        /// <summary>The created resources by the GUID that stood for them before.</summary>
        public IReadOnlyDictionary<Guid, Guid> People { get; set; } = new Dictionary<Guid, Guid>();
    }
}
