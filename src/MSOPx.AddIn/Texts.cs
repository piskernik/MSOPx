using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using MSOPx.AddIn.Properties;
using MSOPx.Core;
using MSOPx.OpenProject;

namespace MSOPx.AddIn
{
    /// <summary>Localized texts from Resources.resx.</summary>
    internal static class Texts
    {
        /// <summary>A missing text shows its key instead of an empty label.</summary>
        public static string Get(string key) => Resources.ResourceManager.GetString(key) ?? key;

        public static string Format(string key, params object[] values) => string.Format(Get(key), values);

        /// <summary>The number is {0}. For 1 the text with the suffix "_One" is used if there is one.</summary>
        public static string Count(string key, int number, params object[] more)
        {
            string text = (number == 1 ? Resources.ResourceManager.GetString(key + "_One") : null) ?? Get(key);
            return string.Format(text, new object[] { number }.Concat(more).ToArray());
        }

        public static string Of(OpenProjectException error)
        {
            string text = Get("Error_" + error.Kind);
            string[] details = error.Details.Select(d => d.Message).Where(m => m.Length > 0).DefaultIfEmpty(error.Message)
                .Distinct().ToArray();
            bool hasDetails = error.Kind == OpenProjectErrorKind.Network
                || (error.StatusCode != null && error.Kind != OpenProjectErrorKind.UnexpectedResponse);
            return hasDetails ? text + " " + string.Join(" ", details) : text;
        }

        public static string Of(SyncWarning warning)
        {
            string text = warning.Field == null ? Get("Warning_" + warning.Code)
                : Format("Warning_" + warning.Code, Get("Setting_" + warning.Field));
            return warning.WorkPackageId is int id ? text + " (#" + id.ToString(CultureInfo.InvariantCulture) + ")" : text;
        }

        public static string Of(SendResult result)
        {
            string text = Get("Status_" + result.Status);
            if (result.Error != null)
            {
                return text + ": " + Of(result.Error);
            }

            return result.Deviations.Count == 0 ? text : text + ": " + string.Join(", ", result.Deviations);
        }

        public static string Action(PreviewRow row) =>
            row.Relation != null ? Get("Action_Relation" + row.Relation.Action)
            : row.Item != null ? Get("Action_" + row.Item.Action)
            : Get("Action_Notice");

        public static string Value(SyncField field, string value, IReadOnlyDictionary<int, string> typeNames,
            IReadOnlyDictionary<int, string> userNames)
        {
            if (string.IsNullOrEmpty(value))
            {
                return "–";
            }

            switch (field)
            {
                case SyncField.StartDate:
                case SyncField.DueDate:
                    return DateTime.ParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture).ToShortDateString();
                case SyncField.Type:
                    return typeNames.TryGetValue(int.Parse(value, CultureInfo.InvariantCulture), out string name) ? name : value;
                case SyncField.Assignee:
                    return userNames.TryGetValue(int.Parse(value, CultureInfo.InvariantCulture), out string user) ? user : "#" + value;
                case SyncField.EstimatedTime:
                    return Format("Hours", decimal.Parse(value, CultureInfo.InvariantCulture));
                case SyncField.PercentageDone:
                    return value + " %";
                case SyncField.Parent:
                    return "#" + value;
                case SyncField.ScheduleManually:
                case SyncField.IgnoreNonWorkingDays:
                    return Get(value == "true" ? "Yes" : "No");
                default:
                    return value;
            }
        }
    }
}
