using System;
using System.Collections.Generic;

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
    }
}
