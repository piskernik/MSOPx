using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>What the user can switch off. Stored by name, so do not rename.</summary>
    public enum PlanField
    {
        Name,
        Type,
        Outline,

        /// <summary>Start, finish and the way OpenProject schedules.</summary>
        Dates,

        Relations,
        Effort,
        Assignee,
        Progress,
        Status,
    }

    /// <summary>Which fields are compared and who wins if both sides changed one. Stored per plan.</summary>
    public sealed class SyncSettings
    {
        private const string Version = "1";

        /// <summary>
        /// Fields that are not compared. Existing work packages keep their values. New ones still get name,
        /// type and parent.
        /// </summary>
        public HashSet<PlanField> Off { get; } = new HashSet<PlanField>();

        /// <summary>Fields that keep the value of OpenProject if they were changed there. The plan stays as it is.</summary>
        public HashSet<PlanField> OpenProjectWins { get; } = new HashSet<PlanField>();

        /// <summary>
        /// Takes over actual costs and the progress for the earned value. Off by default, and stored only if it is on:
        /// older versions refuse such a plan, all others stay readable for them.
        /// </summary>
        public bool EarnedValue { get; set; }

        public bool IsDefault => Off.Count == 0 && OpenProjectWins.Count == 0 && !EarnedValue;

        /// <summary>
        /// Relations move their successors in OpenProject. Without dates nothing would put them back, so
        /// relations are left out then.
        /// </summary>
        public bool RelationsLackDates => Off.Contains(PlanField.Dates) && !Off.Contains(PlanField.Relations);

        public bool IsSynced(PlanField field) =>
            !Off.Contains(field) && !(field == PlanField.Relations && Off.Contains(PlanField.Dates));

        /// <summary>True for fields led by Project that can also be changed in OpenProject.</summary>
        public static bool CanConflict(PlanField field) =>
            field != PlanField.Relations && field != PlanField.Progress && field != PlanField.Status;

        /// <summary>Empty for the defaults.</summary>
        public override string ToString() =>
            IsDefault ? "" : $"{Version};Off={Names(Off)};OpenProject={Names(OpenProjectWins)}{(EarnedValue ? ";" + nameof(EarnedValue) : "")}";

        /// <summary>
        /// False for anything unknown, for example settings of a newer version. Ignoring them could overwrite
        /// what the user wanted to protect.
        /// </summary>
        public static bool TryParse(string? text, out SyncSettings settings)
        {
            settings = new SyncSettings();
            if (string.IsNullOrEmpty(text))
            {
                return true;
            }

            string[] parts = text!.Split(';');
            settings.EarnedValue = parts.Length == 4 && parts[3] == nameof(EarnedValue);
            return parts.Length == (settings.EarnedValue ? 4 : 3) && parts[0] == Version && Read(parts[1], "Off=", settings.Off)
                && Read(parts[2], "OpenProject=", settings.OpenProjectWins);
        }

        private static string Names(IEnumerable<PlanField> fields) => string.Join(",", fields.OrderBy(f => f));

        private static bool Read(string text, string prefix, ISet<PlanField> fields)
        {
            if (!text.StartsWith(prefix, StringComparison.Ordinal))
            {
                return false;
            }

            foreach (string name in text.Substring(prefix.Length).Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
            {
                // Enum.TryParse would accept numbers too.
                if (!Enum.TryParse(name, out PlanField field) || field.ToString() != name)
                {
                    return false;
                }

                fields.Add(field);
            }

            return true;
        }
    }
}
