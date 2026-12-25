using System;
using System.Globalization;
using System.Linq;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>
    /// Writes values of OpenProject into tasks. Project derives duration, work and units from each other, so one of
    /// them is held while another one is set. The order of the steps was measured, see phase 12 of the plan.
    /// </summary>
    internal sealed class TaskWriter
    {
        private readonly MSProject.Project _project;

        public TaskWriter(MSProject.Project project)
        {
            _project = project;
        }

        // As object: with the dynamic values of the interop types, calls would be bound at run time,
        // which Project does not support.
        private object DayStart => _project.DefaultStartTime;
        private object DayEnd => _project.DefaultFinishTime;

        public DateTime StartOf(DateTime day) => At(day, DayStart);

        /// <summary>Sets the dates of a new task. It has neither effort nor resources yet.</summary>
        public void SetNewDates(MSProject.Task task, DateTime start, DateTime finish, bool isMilestone)
        {
            task.Start = StartOf(start);
            if (!isMilestone)
            {
                task.Duration = Minutes(StartOf(start), finish);
            }
        }

        /// <summary>
        /// Moves a task and keeps its effort. The duration changes only if the task would end on another day.
        /// Project may still move it, for example behind a predecessor.
        /// </summary>
        public void SetDates(MSProject.Task task, DateTime start, DateTime finish)
        {
            if (Convert.ToBoolean(task.Milestone))
            {
                // The end of a day would become the start of the next one.
                task.Start = StartOf(start);
                return;
            }

            object old = task.Start;
            DateTime begin = old is DateTime time ? start.Date + time.TimeOfDay : StartOf(start);
            Hold(task, MSProject.PjTaskFixedType.pjFixedWork, () =>
            {
                task.Start = begin;
                object end = task.Finish;
                if (end is DateTime day && day.Date == finish.Date)
                {
                    return;
                }

                if (Convert.ToBoolean(task.Manual))
                {
                    task.Finish = At(finish, DayEnd);
                }
                else
                {
                    task.Duration = Minutes(begin, finish);
                }
            });
        }

        /// <summary>Schedules a new task manually, so that nothing moves it.</summary>
        public void Pin(MSProject.Task task, DateTime start, DateTime finish, bool isMilestone) =>
            Hold(task, MSProject.PjTaskFixedType.pjFixedWork, () =>
            {
                task.Manual = true;
                task.Start = StartOf(start);
                task.Finish = isMilestone ? StartOf(start) : At(finish, DayEnd);
            });

        /// <summary>Changes the work and keeps the duration.</summary>
        public void SetEffort(MSProject.Task task, decimal? hours) =>

            // Work that comes new to a finished task would count as not done, and Project would extend the task.
            KeepProgress(task, WorkOf(task) <= 0, () => Hold(task, MSProject.PjTaskFixedType.pjFixedDuration,
                () => task.Work = (double)(hours ?? 0) * 60));

        /// <summary>
        /// Exchanges, adds or removes the only person and keeps work, duration and progress. Without any work
        /// Project sets the duration as work.
        /// </summary>
        /// <param name="resource">Null removes the person.</param>
        /// <returns>False if actual work entered by hand would be lost. The caller has to undo the change then.</returns>
        public bool SetPerson(MSProject.Task task, Guid? resource)
        {
            MSProject.Assignment assignment = task.Assignments.Cast<MSProject.Assignment>()
                .SingleOrDefault(a => a.ResourceType == MSProject.PjResourceTypes.pjResourceTypeWork);
            int id = resource == null ? 0 : _project.Resources.Cast<MSProject.Resource>()
                .First(r => r != null && Guid.Parse(r.Guid) == resource).ID;
            if (assignment != null && resource != null)
            {
                assignment.ResourceID = id;
                return true;
            }

            // Project drops the progress when the first person comes, and halves the duration.
            double work = WorkOf(task), done = ToDouble(task.ActualWork);
            KeepProgress(task, resource != null, () => Hold(task, MSProject.PjTaskFixedType.pjFixedDuration, () =>
            {
                if (resource == null)
                {
                    assignment?.Delete();
                }
                else
                {
                    task.Assignments.Add(task.ID, id);
                }

                if (work > 0)
                {
                    task.Work = work;
                }
            }));

            // The progress has whole percents only, so it does not restore the actual work to the minute.
            return work <= 0 || Math.Abs(ToDouble(task.ActualWork) - done) <= work / 100;
        }

        private static double WorkOf(MSProject.Task task) => ToDouble(task.Work);

        private static double ToDouble(object value) => Convert.ToDouble(value, CultureInfo.InvariantCulture);

        /// <summary>Takes the progress away during the change if needed. Only for tasks without a person.</summary>
        private static void KeepProgress(MSProject.Task task, bool isNeeded, Action change)
        {
            object percent = task.PercentComplete;
            if (!isNeeded || Convert.ToInt32(percent, CultureInfo.InvariantCulture) == 0)
            {
                change();
                return;
            }

            task.PercentComplete = 0;
            change();
            task.PercentComplete = percent;
        }

        private static void Hold(MSProject.Task task, MSProject.PjTaskFixedType what, Action change)
        {
            MSProject.PjTaskFixedType type = task.Type;
            bool isEffortDriven = Convert.ToBoolean((object)task.EffortDriven);
            task.Type = what;
            change();
            task.Type = type;

            // Fixed work switches it on, and does not allow anything else.
            if (type != MSProject.PjTaskFixedType.pjFixedWork && Convert.ToBoolean((object)task.EffortDriven) != isEffortDriven)
            {
                task.EffortDriven = isEffortDriven;
            }
        }

        /// <summary>Zero would turn work on a weekend into a milestone.</summary>
        private int Minutes(DateTime start, DateTime finish)
        {
            object minutes = _project.Application.DateDifference(start, At(finish, DayEnd), (object)_project.Calendar);
            return Math.Max(Convert.ToInt32(minutes, CultureInfo.InvariantCulture), 1);
        }

        private static DateTime At(DateTime day, object time) => day.Date + Convert.ToDateTime(time).TimeOfDay;
    }
}
