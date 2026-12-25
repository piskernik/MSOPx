using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>What to compare besides the fixed rules.</summary>
    public sealed class SyncOptions
    {
        /// <summary>False if the field cannot be written in OpenProject.</summary>
        public bool SendEffort { get; set; } = true;

        /// <summary>False if OpenProject derives the progress from the status.</summary>
        public bool CanWriteProgress { get; set; } = true;

        /// <summary>User, group or placeholder id by resource. Empty: assignees are not compared.</summary>
        public Dictionary<Guid, int> Assignees { get; } = new Dictionary<Guid, int>();

        public SyncSettings Settings { get; set; } = new SyncSettings();

        /// <summary>The resource of the plan for a person. Null if there is none or more than one.</summary>
        internal Guid? ResourceFor(int assigneeId, PlanSnapshot plan)
        {
            List<Guid> resources = Assignees.Where(p => p.Value == assigneeId && plan.Resources.ContainsKey(p.Key))
                .Select(p => p.Key).ToList();
            return resources.Count == 1 ? resources[0] : (Guid?)null;
        }
    }
}
