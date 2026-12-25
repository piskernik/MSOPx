using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using MSOPx.Core;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>Numbers of the custom fields used by MSOPx, for example 30 for Text30.</summary>
    internal sealed class FieldNumbers
    {
        public int Id = 30;
        public int Status = 29;
        public int State = 28;

        /// <summary>Number field for spent time, 0 for none. Plans connected before version 0.11 have none.</summary>
        public int Spent;
    }

    /// <summary>Connection of one plan, stored in its document properties. Never contains the token.</summary>
    internal sealed class ConnectionSettings
    {
        private const string Prefix = "MSOPx.";
        private const string Resource = "Resource.";
        private const string Ledger = "Known";
        private const string Numbers = "Tasks";
        private const string People = "People";
        private const string Names = "Names";
        private const string Nothing = "-";
        private const int MaxLength = 30000; // Measured: saving cuts texts after 32,767 characters without an error.
        private const int StringProperty = 4; // msoPropertyTypeString

        public string Url;

        /// <summary>Set if the plan has a token of its own, see <see cref="TokenStore"/>. No secret itself.</summary>
        public string TokenKey;

        public int ProjectId;
        public string ProjectName;
        public TypeMapping Types;
        public FieldNumbers Fields = new FieldNumbers();

        /// <summary>User, group or placeholder id by resource. One property each, their length is limited.</summary>
        public Dictionary<Guid, int> Assignees = new Dictionary<Guid, int>();

        /// <summary>What to compare. Null if the plan holds settings this version does not understand.</summary>
        public SyncSettings Sync = new SyncSettings();

        /// <summary>Kept as it is while <see cref="Sync"/> is null.</summary>
        public string UnknownSync;

        /// <summary>Null if the plan is not connected.</summary>
        public static ConnectionSettings Read(MSProject.Project project)
        {
            Dictionary<string, string> values = ReadAll(project);
            string Text(string name) => values.TryGetValue(name, out string value) ? value : null;
            int Number(string name, int fallback) =>
                int.TryParse(Text(name), NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : fallback;

            if (string.IsNullOrEmpty(Text("Url")) || Number("ProjectId", 0) == 0 || Number("TaskType", 0) == 0
                || Number("MilestoneType", 0) == 0 || Number("SummaryType", 0) == 0)
            {
                return null;
            }

            var defaults = new FieldNumbers();
            var assignees = new Dictionary<Guid, int>();
            foreach (string name in values.Keys.Where(k => k.StartsWith(Resource, StringComparison.Ordinal)))
            {
                if (Guid.TryParse(name.Substring(Resource.Length), out Guid guid) && Number(name, 0) > 0)
                {
                    assignees[guid] = Number(name, 0);
                }
            }

            RestoreAssignees(project, ReadLong(values, People), assignees);
            bool isReadable = SyncSettings.TryParse(Text("Settings"), out SyncSettings sync);
            return new ConnectionSettings
            {
                Url = Text("Url"),
                TokenKey = string.IsNullOrEmpty(Text("TokenKey")) ? null : Text("TokenKey"),
                ProjectId = Number("ProjectId", 0),
                ProjectName = Text("ProjectName") ?? "",
                Types = new TypeMapping(Number("TaskType", 0), Number("MilestoneType", 0), Number("SummaryType", 0)),
                Fields = new FieldNumbers
                {
                    Id = Number("FieldId", defaults.Id),
                    Status = Number("FieldStatus", defaults.Status),
                    State = Number("FieldState", defaults.State),
                    Spent = Number("FieldSpent", 0),
                },
                Assignees = assignees,
                Sync = isReadable ? sync : null,
                UnknownSync = isReadable ? null : Text("Settings"),
            };
        }

        public void Write(MSProject.Project project)
        {
            // The document properties are only available late bound.
            dynamic properties = project.CustomDocumentProperties;
            Dictionary<string, string> existing = ReadAll(project);
            void Set(string name, object value)
            {
                string text = Convert.ToString(value, CultureInfo.InvariantCulture);
                if (existing.ContainsKey(name))
                {
                    properties[Prefix + name].Value = text;
                }
                else
                {
                    properties.Add(Prefix + name, false, StringProperty, text);
                }
            }

            Set("Url", Url);
            Set("ProjectId", ProjectId);
            Set("ProjectName", ProjectName);
            Set("TaskType", Types.TaskTypeId);
            Set("MilestoneType", Types.MilestoneTypeId);
            Set("SummaryType", Types.SummaryTypeId);
            Set("FieldId", Fields.Id);
            Set("FieldStatus", Fields.Status);
            Set("FieldState", Fields.State);
            Set("FieldSpent", Fields.Spent);
            void SetOrDelete(string name, string text)
            {
                if (!string.IsNullOrEmpty(text))
                {
                    Set(name, text);
                }
                else if (existing.ContainsKey(name))
                {
                    properties[Prefix + name].Delete();
                }
            }

            SetOrDelete("TokenKey", TokenKey);
            SetOrDelete("Settings", Sync == null ? UnknownSync : Sync.ToString());

            foreach (KeyValuePair<Guid, int> pair in Assignees)
            {
                Set(Resource + pair.Key.ToString("D"), pair.Value);
            }

            WritePeople(project);
            foreach (string name in existing.Keys.Where(k => k.StartsWith(Resource, StringComparison.Ordinal)))
            {
                if (!Guid.TryParse(name.Substring(Resource.Length), out Guid guid) || !Assignees.ContainsKey(guid))
                {
                    properties[Prefix + name].Delete();
                }
            }
        }

        public static LinkLedger ReadLedger(MSProject.Project project) => LinkLedger.Parse(ReadLong(ReadAll(project), Ledger));

        public static void WriteLedger(MSProject.Project project, LinkLedger ledger) => WriteLong(project, Ledger, ledger.ToString());

        /// <summary>Null if the plan has none, which means it was last used with a version before 0.14.</summary>
        public static LinkNumbers ReadNumbers(MSProject.Project project)
        {
            string text = ReadLong(ReadAll(project), Numbers);
            return text == null ? null : LinkNumbers.Parse(text);
        }

        public static void WriteNumbers(MSProject.Project project, LinkNumbers numbers) =>
            WriteLong(project, Numbers, numbers.ToString());

        /// <summary>The names the mapped people had at the last comparison.</summary>
        public static PersonNames ReadNames(MSProject.Project project) => PersonNames.Parse(ReadLong(ReadAll(project), Names));

        public static void WriteNames(MSProject.Project project, PersonNames names) => WriteLong(project, Names, names.ToString());

        /// <summary>
        /// Notes the assignees by unique id as well. When the plan is saved under another name, Project gives all
        /// resources new GUIDs.
        /// </summary>
        public void WritePeople(MSProject.Project project)
        {
            string text = string.Join(",", Resources(project).Where(r => Assignees.ContainsKey(Guid.Parse(r.Guid)))
                .Select(r => string.Format(CultureInfo.InvariantCulture, "{0}={1}", r.UniqueID, Assignees[Guid.Parse(r.Guid)])));
            if (text != (ReadLong(ReadAll(project), People) ?? ""))
            {
                WriteLong(project, People, text);
            }
        }

        private static void RestoreAssignees(MSProject.Project project, string people, Dictionary<Guid, int> assignees)
        {
            List<MSProject.Resource> resources = Resources(project).ToList();
            if (string.IsNullOrEmpty(people) || assignees.Count == 0 || resources.Any(r => assignees.ContainsKey(Guid.Parse(r.Guid))))
            {
                return;
            }

            Dictionary<string, string> users = people.Split(',').Select(p => p.Split('=')).Where(p => p.Length == 2)
                .GroupBy(p => p[0]).ToDictionary(g => g.Key, g => g.First()[1]);
            foreach (MSProject.Resource resource in resources)
            {
                if (users.TryGetValue(resource.UniqueID.ToString(CultureInfo.InvariantCulture), out string user)
                    && int.TryParse(user, NumberStyles.None, CultureInfo.InvariantCulture, out int id) && id > 0)
                {
                    assignees[Guid.Parse(resource.Guid)] = id;
                }
            }
        }

        private static IEnumerable<MSProject.Resource> Resources(MSProject.Project project) =>
            project.Resources.Cast<MSProject.Resource>().Where(r => r != null);

        /// <summary>Null if there is none. <see cref="Nothing"/> stands for an empty text.</summary>
        private static string ReadLong(Dictionary<string, string> values, string name)
        {
            var parts = new List<string>();
            while (values.TryGetValue(PartName(name, parts.Count), out string part))
            {
                parts.Add(part);
            }

            string text = string.Join(",", parts);
            return parts.Count == 0 ? null : text == Nothing ? "" : text;
        }

        private static void WriteLong(MSProject.Project project, string name, string text)
        {
            dynamic properties = project.CustomDocumentProperties;
            Dictionary<string, string> values = ReadAll(project);
            IReadOnlyList<string> parts = LongText.Split(text.Length == 0 ? Nothing : text, MaxLength);
            for (int i = 0; i < parts.Count; i++)
            {
                if (values.ContainsKey(PartName(name, i)))
                {
                    properties[Prefix + PartName(name, i)].Value = parts[i];
                }
                else
                {
                    properties.Add(Prefix + PartName(name, i), false, StringProperty, parts[i]);
                }
            }

            for (int i = parts.Count; values.ContainsKey(PartName(name, i)); i++)
            {
                properties[Prefix + PartName(name, i)].Delete();
            }
        }

        private static string PartName(string name, int index) => name + (index == 0 ? "" : "." + (index + 1));

        private static Dictionary<string, string> ReadAll(MSProject.Project project)
        {
            var values = new Dictionary<string, string>(StringComparer.Ordinal);
            dynamic properties = project.CustomDocumentProperties;
            foreach (dynamic property in properties)
            {
                string name = property.Name;
                if (name.StartsWith(Prefix, StringComparison.Ordinal))
                {
                    values[name.Substring(Prefix.Length)] = Convert.ToString(property.Value, CultureInfo.InvariantCulture);
                }
            }

            return values;
        }
    }
}
