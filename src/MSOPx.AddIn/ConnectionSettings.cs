using System;
using System.Collections.Generic;
using System.Globalization;
using MSOPx.Core;
using MSProject = Microsoft.Office.Interop.MSProject;

namespace MSOPx.AddIn
{
    /// <summary>Numbers of the custom text fields used by MSOPx, for example 30 for Text30.</summary>
    internal sealed class FieldNumbers
    {
        public int Id = 30;
        public int Status = 29;
        public int State = 28;
    }

    /// <summary>Connection of one plan, stored in its document properties. Never contains the token.</summary>
    internal sealed class ConnectionSettings
    {
        private const string Prefix = "MSOPx.";
        private const int StringProperty = 4; // msoPropertyTypeString

        public string Url;
        public int ProjectId;
        public string ProjectName;
        public TypeMapping Types;
        public FieldNumbers Fields = new FieldNumbers();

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
            return new ConnectionSettings
            {
                Url = Text("Url"),
                ProjectId = Number("ProjectId", 0),
                ProjectName = Text("ProjectName") ?? "",
                Types = new TypeMapping(Number("TaskType", 0), Number("MilestoneType", 0), Number("SummaryType", 0)),
                Fields = new FieldNumbers
                {
                    Id = Number("FieldId", defaults.Id),
                    Status = Number("FieldStatus", defaults.Status),
                    State = Number("FieldState", defaults.State),
                },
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
        }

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
