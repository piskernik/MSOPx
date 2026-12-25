using System.Globalization;

namespace MSOPx.Core
{
    public static class WorkPackageLink
    {
        /// <summary>The work package of the task, null if it is not linked. A copied task carries the link of another one.</summary>
        public static int? IdOf(PlanTask task) => TaskLinker.StateOf(task) != null
            && int.TryParse(task.WorkPackageIdText, NumberStyles.None, CultureInfo.InvariantCulture, out int id) ? id : (int?)null;
    }
}
