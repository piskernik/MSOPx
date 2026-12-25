using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using MSOPx.Core;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace MSOPx.OpenProject
{
    /// <summary>Client for API v3. Behaviour measured against OpenProject 17.1.0.</summary>
    public sealed class OpenProjectClient : IOpenProjectClient, IDisposable
    {
        public const string GuidFieldName = "MSP GUID";

        private const string TableView = "Views::WorkPackagesTable", GanttView = "Views::Gantt";
        private const int PageSize = 200;

        /// <summary>The ids are part of the address, whose length is limited.</summary>
        private const int RelationChunk = 100;

        private readonly ApiConnection _api;

        /// <param name="instanceUrl">Address of the instance. Plain http is accepted for this computer only.</param>
        /// <param name="handler">For tests. Must not follow redirects.</param>
        /// <param name="timeout">Per request, 100 seconds by default.</param>
        /// <param name="log">Receives one line per request, free of addresses, names and tokens.</param>
        public OpenProjectClient(string instanceUrl, string token, HttpMessageHandler? handler = null,
            TimeSpan? timeout = null, Action<string>? log = null)
        {
            _api = new ApiConnection(instanceUrl, token, handler, timeout ?? TimeSpan.FromSeconds(100), log);
        }

        public void Dispose() => _api.Dispose();

        /// <summary>The page of a work package for the browser.</summary>
        /// <exception cref="ArgumentException">The address is not a plain https address.</exception>
        public static Uri WorkPackageUrl(string instanceUrl, int id) => new Uri(
            ApiConnection.ParseInstanceUrl(instanceUrl).AbsoluteUri.TrimEnd('/') + "/work_packages/"
                + id.ToString(CultureInfo.InvariantCulture));

        public async Task<ServerInfo> TestConnectionAsync(CancellationToken cancellation = default)
        {
            JObject root = await _api.GetAsync("", cancellation).ConfigureAwait(false);
            if (root.Text("_type") != "Root")
            {
                throw ApiConnection.Unexpected("There is no OpenProject API at this address.");
            }

            JObject user = await _api.GetAsync("/users/me", cancellation).ConfigureAwait(false);
            return new ServerInfo(root.Text("instanceName") ?? "", root.Text("coreVersion"), user.Text("name") ?? "");
        }

        public async Task<IReadOnlyList<ProjectInfo>> GetProjectsAsync(CancellationToken cancellation = default)
        {
            List<JObject> projects = await _api.GetAllAsync("/projects?pageSize=" + PageSize, cancellation)
                .ConfigureAwait(false);
            return projects.Where(p => p.Bool("active"))
                .Select(p => new ProjectInfo(p.Id(), p.Text("identifier") ?? "", p.Text("name") ?? "")).ToList();
        }

        public async Task<IReadOnlyList<TypeInfo>> GetTypesAsync(int projectId, CancellationToken cancellation = default)
        {
            List<JObject> types = await _api.GetAllAsync($"/workspaces/{projectId}/types", cancellation).ConfigureAwait(false);
            return types.Select(t => new TypeInfo(t.Id(), t.Text("name") ?? "", t.Bool("isMilestone"))).ToList();
        }

        public async Task<IReadOnlyList<StatusInfo>> GetStatusesAsync(CancellationToken cancellation = default)
        {
            List<JObject> statuses = await _api.GetAllAsync("/statuses", cancellation).ConfigureAwait(false);
            return statuses.Select(s => new StatusInfo(s.Id(), s.Text("name") ?? "", s.Bool("isClosed"))).ToList();
        }

        public async Task<TypeCheck> CheckTypeAsync(int projectId, int typeId, CancellationToken cancellation = default)
        {
            var body = new JObject { ["subject"] = "MSOPx", ["_links"] = new JObject { ["type"] = Link("types", typeId) } };
            JObject form = await _api.PostAsync($"/workspaces/{projectId}/work_packages/form", body, cancellation)
                .ConfigureAwait(false);
            if (!(form.SelectToken("_embedded.schema") is JObject schema)
                || !(form.SelectToken("_embedded.payload") is JObject payload))
            {
                throw ApiConnection.Unexpected("The form has no schema.");
            }

            if (payload.LinkId("type") != typeId)
            {
                // OpenProject falls back to the default type without an error.
                throw new OpenProjectException(OpenProjectErrorKind.NotFound, "The type is not available in this project.");
            }

            List<ErrorDetail> blockers = (form.SelectToken("_embedded.validationErrors") as JObject)?.Properties()
                .Select(p => new ErrorDetail(p.Name, (p.Value as JObject)?.Text("message") ?? "")).ToList()
                ?? new List<ErrorDetail>();

            bool canWriteEffort = (schema["estimatedTime"] as JObject)?.Bool("writable") == true;
            bool canWriteProgress = (schema["percentageDone"] as JObject)?.Bool("writable") == true;
            JProperty? field = schema.Properties().FirstOrDefault(p =>
                p.Name.StartsWith("customField", StringComparison.Ordinal)
                && (p.Value as JObject)?.Text("name") == GuidFieldName);
            if (field == null)
            {
                return new TypeCheck(GuidFieldState.Missing, null, blockers, canWriteEffort, canWriteProgress);
            }

            var definition = (JObject)field.Value;
            GuidFieldState state = definition.Text("type") != "String" ? GuidFieldState.WrongFormat
                : !definition.Bool("writable") ? GuidFieldState.ReadOnly
                : GuidFieldState.Ok;
            return new TypeCheck(state, field.Name, blockers, canWriteEffort, canWriteProgress);
        }

        public async Task<IReadOnlyList<RemotePrincipal>> GetAssigneesAsync(int projectId, CancellationToken cancellation = default)
        {
            List<JObject> principals = await _api.GetAllAsync($"/workspaces/{projectId}/available_assignees", cancellation)
                .ConfigureAwait(false);
            return principals.Select(p => new RemotePrincipal(p.Id(), p.Text("name") ?? "",
                p.Text("_type") == "Group" ? "groups" : p.Text("_type") == "PlaceholderUser" ? "placeholder_users" : "users")).ToList();
        }

        public async Task<IReadOnlyDictionary<int, int>> CountByAssigneeAsync(int projectId, CancellationToken cancellation = default)
        {
            JObject answer = await _api.GetAsync($"/workspaces/{projectId}/work_packages?pageSize=1&includeSubprojects=false"
                + $"&groupBy=assignee&filters={Encode(new JArray())}", cancellation).ConfigureAwait(false);
            var counts = new Dictionary<int, int>();
            foreach (JObject group in (answer["groups"] as JArray ?? new JArray()).OfType<JObject>())
            {
                // The only links in the form of a list. The group of the unassigned has none.
                string? href = (group.SelectToken("_links.valueLink[0]") as JObject)?.Text("href");
                if (href != null && int.TryParse(href.Substring(href.LastIndexOf('/') + 1), NumberStyles.None,
                    CultureInfo.InvariantCulture, out int id))
                {
                    counts[id] = group.Int("count") ?? 0;
                }
            }

            return counts;
        }

        public async Task<IReadOnlyList<ViewInfo>> GetViewsAsync(int projectId, CancellationToken cancellation = default)
        {
            string filters = Encode(new JArray(Filter("project", "=", new[] { Number(projectId) })));
            List<JObject> views = await _api.GetAllAsync($"/views?pageSize={PageSize}&filters={filters}", cancellation).ConfigureAwait(false);

            // The others, such as the team planner, do not order work packages.
            return views.Where(v => v.Text("_type") == TableView || v.Text("_type") == GanttView)
                .Select(v => new ViewInfo(v.RequiredLinkId("query"), v.LinkTitle("query") ?? "", v.Text("_type") == GanttView))
                .OrderBy(v => v.Name, StringComparer.CurrentCultureIgnoreCase).ThenBy(v => v.QueryId).ToList();
        }

        public async Task<IReadOnlyList<int>> GetViewOrderAsync(int queryId, CancellationToken cancellation = default)
        {
            JObject view = await GetViewPageAsync(queryId, 1, "", cancellation).ConfigureAwait(false);
            bool isManual = (view.SelectToken("_links.sortBy") as JArray ?? new JArray()).OfType<JObject>()
                .Any(s => s.Text("href")?.Contains("/manualSorting-") == true);
            string sort = "";
            if (isManual)
            {
                // Measured: these views always answer with the first 250 only. The positions are a separate document.
                sort = "&sortBy=" + Encode(new JArray { new JArray("id", "asc") });
                view = await GetViewPageAsync(queryId, 1, sort, cancellation).ConfigureAwait(false);
            }

            var ids = new List<int>();
            for (int page = 2; ; page++)
            {
                // The link to the next page does not lead to the view any more, so the pages are counted here.
                if (!(view.SelectToken("_embedded.results") is JObject results)
                    || !(results.SelectToken("_embedded.elements") is JArray elements) || !(results.Int("total") is int total))
                {
                    throw ApiConnection.Unexpected("The view has no results.");
                }

                ids.AddRange(elements.OfType<JObject>().Select(e => e.Id()));
                if (ids.Count >= total || elements.Count == 0)
                {
                    if (ids.Count != total || ids.Distinct().Count() != total)
                    {
                        throw ApiConnection.Unexpected("The view changed while it was being loaded.");
                    }

                    break;
                }

                view = await GetViewPageAsync(queryId, page, sort, cancellation).ConfigureAwait(false);
            }

            if (!isManual)
            {
                return ids;
            }

            JObject positions = await _api.GetAsync($"/queries/{Number(queryId)}/order", cancellation).ConfigureAwait(false);
            return ids.OrderBy(id => positions.Int(Number(id)) ?? int.MaxValue).ThenBy(id => id).ToList();
        }

        private Task<JObject> GetViewPageAsync(int queryId, int page, string sort, CancellationToken cancellation) =>
            _api.GetAsync($"/queries/{Number(queryId)}?pageSize={PageSize}&offset={Number(page)}{sort}", cancellation);

        public async Task<RemoteSnapshot> LoadAsync(ProjectRef project, DateTime from, DateTime to,
            CancellationToken cancellation = default, IProgress<LoadProgress>? progress = null)
        {
            var snapshot = new RemoteSnapshot();
            snapshot.WorkPackages.AddRange(await QueryAsync(project, new JArray(), cancellation, progress).ConfigureAwait(false));

            var relationIds = new HashSet<int>();
            for (int i = 0; i < snapshot.WorkPackages.Count; i += RelationChunk)
            {
                var ids = snapshot.WorkPackages.Skip(i).Take(RelationChunk).Select(w => Number(w.Id));
                string filters = Encode(new JArray(Filter("involved", "=", ids)));
                List<JObject> relations = await _api
                    .GetAllAsync($"/relations?pageSize={PageSize}&filters={filters}", cancellation).ConfigureAwait(false);

                // A relation between two chunks is found twice.
                snapshot.Relations.AddRange(relations.Select(ReadRelation).Where(r => relationIds.Add(r.Id)));
            }

            await LoadCalendarAsync(snapshot.Calendar, from, to, cancellation).ConfigureAwait(false);
            return snapshot;
        }

        public async Task<IReadOnlyList<TimeEntry>> GetTimeEntriesAsync(ProjectRef project,
            CancellationToken cancellation = default, IProgress<LoadProgress>? progress = null)
        {
            string filters = Encode(new JArray(Filter("project_id", "=", new[] { Number(project.Id) })));
            string sort = Encode(new JArray { new JArray("id", "asc") });
            List<JObject> found = await _api.GetAllAsync($"/time_entries?pageSize={PageSize}&sortBy={sort}&filters={filters}",
                cancellation, progress).ConfigureAwait(false);

            // The filter for running entries did not work in 17.1.0. Time can also be booked on meetings.
            return found.Where(e => !e.Bool("ongoing") && IsOnWorkPackage(e)).Select(e => new TimeEntry(
                e.LinkId("entity") ?? e.RequiredLinkId("workPackage"), e.RequiredLinkId("user"),
                e.Date("spentOn") ?? throw ApiConnection.Unexpected("A time entry has no date."), e.ExactHours("hours") ?? 0)).ToList();
        }

        private static bool IsOnWorkPackage(JObject entry) =>
            (entry.Href("entity") ?? entry.Href("workPackage"))?.Contains("/work_packages/") == true;

        public async Task<RemoteWorkPackage> GetWorkPackageAsync(ProjectRef project, int id,
            CancellationToken cancellation = default) =>
            ReadWorkPackage(await _api.GetAsync($"/work_packages/{id}", cancellation).ConfigureAwait(false), project);

        public async Task<IReadOnlyList<RemoteWorkPackage>> FindByTaskGuidAsync(ProjectRef project, Guid taskGuid,
            CancellationToken cancellation = default)
        {
            var filters = new JArray(Filter(project.GuidField, "=", new[] { SyncState.FormatGuid(taskGuid) }));
            return await QueryAsync(project, filters, cancellation).ConfigureAwait(false);
        }

        public async Task<WriteResult> CreateWorkPackageAsync(ProjectRef project, Guid taskGuid,
            DesiredWorkPackage desired, int? parentId, CancellationToken cancellation = default)
        {
            JObject body = Body(project, taskGuid, desired, parentId);

            // Summaries too: OpenProject rejects false as long as there are no children.
            body["scheduleManually"] = true;
            JObject answer = await _api
                .PostAsync($"/workspaces/{project.Id}/work_packages?notify=false", body, cancellation).ConfigureAwait(false);
            return Result(answer, project, taskGuid, desired, parentId);
        }

        public async Task<WriteResult> UpdateWorkPackageAsync(ProjectRef project, int id, int lockVersion, Guid taskGuid,
            DesiredWorkPackage desired, int? parentId, CancellationToken cancellation = default)
        {
            JObject body = Body(project, taskGuid, desired, parentId);
            body["lockVersion"] = lockVersion;
            JObject answer = await _api.PatchAsync($"/work_packages/{id}?notify=false", body, cancellation)
                .ConfigureAwait(false);
            return Result(answer, project, taskGuid, desired, parentId);
        }

        public async Task<RemoteRelation> CreateRelationAsync(int fromId, int toId, string type, int lag,
            CancellationToken cancellation = default)
        {
            JObject body = RelationBody(type, lag);
            body["description"] = RemoteRelation.OwnMarker;
            body["_links"] = new JObject { ["to"] = Link("work_packages", toId) };
            return ReadRelation(await _api.PostAsync($"/work_packages/{fromId}/relations", body, cancellation)
                .ConfigureAwait(false));
        }

        public async Task<RemoteRelation> UpdateRelationAsync(int id, string type, int lag,
            CancellationToken cancellation = default) =>
            ReadRelation(await _api.PatchAsync($"/relations/{id}", RelationBody(type, lag), cancellation)
                .ConfigureAwait(false));

        private async Task<List<RemoteWorkPackage>> QueryAsync(ProjectRef project, JArray filters,
            CancellationToken cancellation, IProgress<LoadProgress>? progress = null)
        {
            // Without explicit filters OpenProject leaves out closed work packages. The order by id keeps
            // the pages stable while others create work packages.
            string sort = Encode(new JArray { new JArray("id", "asc") });
            List<JObject> found = await _api.GetAllAsync($"/workspaces/{project.Id}/work_packages?pageSize={PageSize}"
                + $"&includeSubprojects=false&sortBy={sort}&filters={Encode(filters)}", cancellation, progress).ConfigureAwait(false);
            return found.Select(w => ReadWorkPackage(w, project)).ToList();
        }

        private async Task LoadCalendarAsync(WorkCalendar calendar, DateTime from, DateTime to,
            CancellationToken cancellation)
        {
            List<JObject> week = await _api.GetAllAsync("/days/week", cancellation).ConfigureAwait(false);
            calendar.NonWorkingWeekdays.Clear();
            foreach (JObject day in week.Where(d => !d.Bool("working")))
            {
                // OpenProject counts from Monday = 1 to Sunday = 7.
                int number = day.Int("day") ?? throw ApiConnection.Unexpected("A weekday has no number.");
                calendar.NonWorkingWeekdays.Add((DayOfWeek)(number % 7));
            }

            string filters = Encode(new JArray(Filter("date", "<>d", new[] { Date(from)!, Date(to)! })));
            List<JObject> holidays = await _api.GetAllAsync("/days/non_working?filters=" + filters, cancellation)
                .ConfigureAwait(false);
            foreach (JObject holiday in holidays)
            {
                calendar.Holidays.Add(holiday.Date("date") ?? throw ApiConnection.Unexpected("A holiday has no date."));
            }
        }

        private JObject Body(ProjectRef project, Guid taskGuid, DesiredWorkPackage desired, int? parentId)
        {
            var body = new JObject
            {
                ["subject"] = desired.Subject,
                [project.GuidField] = SyncState.FormatGuid(taskGuid),
                ["_links"] = new JObject
                {
                    ["type"] = Link("types", desired.TypeId),
                    ["parent"] = parentId is int parent ? Link("work_packages", parent) : new JObject { ["href"] = null },
                },
            };

            // OpenProject derives the schedule of summaries from their children.
            if (!desired.IsSummary && desired.SendsSchedule)
            {
                body["scheduleManually"] = desired.ScheduleManually;
                body["ignoreNonWorkingDays"] = desired.IgnoreNonWorkingDays;
                if (desired.IsMilestone)
                {
                    body["date"] = Date(desired.DueDate);
                }
                else
                {
                    body["startDate"] = Date(desired.StartDate);
                    body["dueDate"] = Date(desired.DueDate);
                }
            }

            if (desired.EstimatedHours != null || desired.ClearsEffort)
            {
                // Seconds, because hundredths of an hour are always whole seconds.
                body["estimatedTime"] = desired.EstimatedHours is decimal hours ? $"PT{Number((int)(hours * 3600))}S" : null;
            }

            if (desired.InitialPercentageDone != null)
            {
                body["percentageDone"] = desired.InitialPercentageDone;
            }

            if (desired.Assignee != null || desired.ClearsAssignee)
            {
                body["_links"]!["assignee"] = desired.Assignee == null ? new JObject { ["href"] = null }
                    : Link(desired.Assignee.Kind, desired.Assignee.Id);
            }

            return body;
        }

        private static WriteResult Result(JObject answer, ProjectRef project, Guid taskGuid, DesiredWorkPackage desired,
            int? parentId)
        {
            RemoteWorkPackage wp = ReadWorkPackage(answer, project);
            var deviations = new List<string>();

            void Check(string field, bool equal)
            {
                if (!equal)
                {
                    deviations.Add(field);
                }
            }

            Check("subject", wp.Subject == desired.Subject);
            Check("type", wp.TypeId == desired.TypeId);
            Check("parent", wp.ParentId == parentId);
            Check(project.GuidField, wp.MspGuid == SyncState.FormatGuid(taskGuid));
            if (!desired.IsSummary && desired.SendsSchedule)
            {
                Check("scheduleManually", wp.ScheduleManually == desired.ScheduleManually);
                Check("ignoreNonWorkingDays", wp.IgnoreNonWorkingDays == desired.IgnoreNonWorkingDays);
                Check("startDate", wp.StartDate == desired.StartDate);
                Check("dueDate", wp.DueDate == desired.DueDate);
            }

            Check("estimatedTime", wp.EstimatedHours == desired.EstimatedHours || (desired.EstimatedHours == null && !desired.ClearsEffort));
            Check("assignee", wp.AssigneeId == desired.Assignee?.Id || (desired.Assignee == null && !desired.ClearsAssignee));

            return new WriteResult(wp, deviations);
        }

        private static RemoteWorkPackage ReadWorkPackage(JObject json, ProjectRef project)
        {
            // Milestones have a single "date" instead of start and due date.
            bool isMilestone = json.ContainsKey("date");
            return new RemoteWorkPackage
            {
                Id = json.Id(),
                LockVersion = json.Int("lockVersion") ?? throw ApiConnection.Unexpected("The answer has no lock version."),
                Subject = json.Text("subject") ?? "",
                TypeId = json.RequiredLinkId("type"),
                IsMilestone = isMilestone,
                ParentId = json.LinkId("parent"),
                StartDate = json.Date(isMilestone ? "date" : "startDate"),
                DueDate = json.Date(isMilestone ? "date" : "dueDate"),
                ScheduleManually = json.Bool("scheduleManually"),
                IgnoreNonWorkingDays = json.Bool("ignoreNonWorkingDays"),
                MspGuid = json.Text(project.GuidField),
                PercentageDone = json.Int("percentageDone"),
                StatusName = json.LinkTitle("status"),
                EstimatedHours = json.Hours("estimatedTime"),
                SpentHours = json.Hours("spentTime"),
                AssigneeId = json.LinkId("assignee"),
                AssigneeName = json.LinkTitle("assignee"),
            };
        }

        private static RemoteRelation ReadRelation(JObject json) => new RemoteRelation
        {
            Id = json.Id(),
            FromId = json.RequiredLinkId("from"),
            ToId = json.RequiredLinkId("to"),
            Type = json.Text("type") ?? throw ApiConnection.Unexpected("The relation has no type."),
            Lag = json.Int("lag") ?? 0,
            Description = json.Text("description"),
        };

        private static JObject RelationBody(string type, int lag)
        {
            var body = new JObject { ["type"] = type };
            if (type == RemoteRelation.Follows)
            {
                body["lag"] = lag;
            }

            return body;
        }

        private JObject Link(string resource, int id) => new JObject { ["href"] = $"{_api.Root}/{resource}/{Number(id)}" };

        private static JObject Filter(string name, string op, IEnumerable<string> values) => new JObject
        {
            [name] = new JObject { ["operator"] = op, ["values"] = new JArray(values) },
        };

        private static string Encode(JArray json) => Uri.EscapeDataString(json.ToString(Formatting.None));

        private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);

        private static string? Date(DateTime? date) => date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }
}
