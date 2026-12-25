using System.Text;
using MSOPx.Core;

namespace MSOPx.OpenProject.Tests;

public class ReadTests
{
    private static readonly ProjectRef Project = new(8, "customField4");
    private static readonly DateTime From = new(2027, 1, 1), To = new(2027, 12, 31);

    private const string Week = """
        {"day":1,"working":true},{"day":2,"working":true},{"day":3,"working":true},{"day":4,"working":true},
        {"day":5,"working":false},{"day":6,"working":true},{"day":7,"working":false}
        """;

    private static FakeServer WithCalendar(FakeServer server, params string[] holidays) => server
        .On("GET", "/days/week", Json.Page(7, null, Week))
        .On("GET", "/days/non_working", Json.List(holidays));

    [Fact]
    public async Task Connection_test_signs_in_with_basic_and_returns_user_and_version()
    {
        var server = new FakeServer()
            .On("GET", "/users/me", """{"_type":"User","id":20,"name":"Test"}""")
            .On("GET", "/api/v3", """{"_type":"Root","instanceName":"OpenProject","coreVersion":"17.1.0"}""");

        ServerInfo info = await server.Client().TestConnectionAsync();

        Assert.Equal(("OpenProject", "17.1.0", "Test"), (info.InstanceName, info.Version, info.UserName));
        string expected = "Basic " + Convert.ToBase64String(Encoding.ASCII.GetBytes("apikey:secret-token-123"));
        Assert.All(server.Calls, c => Assert.Equal(expected, c.Authorization));
    }

    [Fact]
    public async Task Version_is_null_for_users_without_admin_rights()
    {
        var server = new FakeServer()
            .On("GET", "/users/me", """{"name":"Test"}""")
            .On("GET", "/api/v3", """{"_type":"Root","instanceName":"OpenProject"}""");

        Assert.Null((await server.Client().TestConnectionAsync()).Version);
    }

    [Fact]
    public async Task Connection_test_rejects_other_json_apis()
    {
        var server = new FakeServer().On("GET", "/api/v3", """{"hello":"world"}""");
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => server.Client().TestConnectionAsync());
        Assert.Equal(OpenProjectErrorKind.UnexpectedResponse, error.Kind);
    }

    [Fact]
    public async Task Projects_types_and_statuses_are_read()
    {
        var server = new FakeServer()
            .On("GET", "/projects", Json.List(
                """{"id":8,"identifier":"p","name":"P","active":true}""",
                """{"id":9,"identifier":"old","name":"Old","active":false}"""))
            .On("GET", "/workspaces/8/types", Json.List("""{"id":2,"name":"Meilenstein","isMilestone":true}"""))
            .On("GET", "/statuses", Json.List("""{"id":4,"name":"Erledigt","isClosed":true}"""));
        OpenProjectClient client = server.Client();

        ProjectInfo project = Assert.Single(await client.GetProjectsAsync());
        Assert.Equal((8, "p", "P"), (project.Id, project.Identifier, project.Name));
        TypeInfo type = Assert.Single(await client.GetTypesAsync(8));
        Assert.Equal((2, "Meilenstein", true), (type.Id, type.Name, type.IsMilestone));
        StatusInfo status = Assert.Single(await client.GetStatusesAsync());
        Assert.Equal((4, "Erledigt", true), (status.Id, status.Name, status.IsClosed));
    }

    [Theory]
    [InlineData(""" "customField4":{"type":"String","name":"MSP GUID","writable":true} """, GuidFieldState.Ok)]
    [InlineData(""" "customField4":{"type":"Formattable","name":"MSP GUID","writable":true} """, GuidFieldState.WrongFormat)]
    [InlineData(""" "customField4":{"type":"String","name":"MSP GUID","writable":false} """, GuidFieldState.ReadOnly)]
    [InlineData(""" "customField5":{"type":"String","name":"Other","writable":true} """, GuidFieldState.Missing)]
    public async Task Type_check_finds_the_guid_field_by_name(string field, GuidFieldState expected)
    {
        TypeCheck check = await Form(field, "", 1).Client().CheckTypeAsync(8, 1);

        Assert.Equal(expected, check.GuidFieldState);
        Assert.Equal(expected == GuidFieldState.Missing ? null : "customField4", check.GuidField);
        Assert.Equal(expected == GuidFieldState.Ok, check.IsUsable);
    }

    [Fact]
    public async Task Type_check_reports_required_fields()
    {
        FakeServer server = Form(""" "customField4":{"type":"String","name":"MSP GUID","writable":true} """,
            """ "customField7":{"message":"Kostenstelle muss ausgefüllt werden."} """, 1);

        TypeCheck check = await server.Client().CheckTypeAsync(8, 1);

        Assert.False(check.IsUsable);
        Assert.Equal("customField7", Assert.Single(check.Blockers).Attribute);
    }

    [Fact]
    public async Task Type_check_notices_the_silent_fallback_to_the_default_type()
    {
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => Form("", "", 1).Client().CheckTypeAsync(8, 999));
        Assert.Equal(OpenProjectErrorKind.NotFound, error.Kind);
    }

    private static FakeServer Form(string schema, string errors, int type) => new FakeServer().On("POST",
        "/workspaces/8/work_packages/form",
        $$$$"""{"_type":"Form","_embedded":{"payload":{"_links":{"type":{"href":"/api/v3/types/{{{{type}}}}"}}},"schema":{ {{{{schema}}}} },"validationErrors":{ {{{{errors}}}} } } }""");

    [Theory]
    [InlineData(""" "estimatedTime":{"writable":true},"percentageDone":{"writable":false} """, true, false)]
    [InlineData(""" "percentageDone":{"writable":true} """, false, true)]
    public async Task Type_check_tells_whether_effort_and_progress_can_be_written(string schema, bool effort, bool progress)
    {
        TypeCheck check = await Form(schema, "", 1).Client().CheckTypeAsync(8, 1);
        Assert.Equal((effort, progress), (check.CanWriteEffort, check.CanWriteProgress));
    }

    [Fact]
    public async Task Assignees_keep_their_kind()
    {
        var server = new FakeServer().On("GET", "/workspaces/8/available_assignees", Json.List(
            """{"_type":"User","id":20,"name":"U"}""", """{"_type":"Group","id":21,"name":"G"}""",
            """{"_type":"PlaceholderUser","id":22,"name":"P"}"""));
        Assert.Equal([(20, "U", "users"), (21, "G", "groups"), (22, "P", "placeholder_users")],
            (await server.Client().GetAssigneesAsync(8)).Select(p => (p.Id, p.Name, p.Kind)));
    }

    [Fact]
    public async Task Work_packages_are_counted_per_assignee_with_one_request()
    {
        var server = new FakeServer().On("GET", "/workspaces/8/work_packages", """
            {"_type":"WorkPackageCollection","total":9,"groups":[
              {"value":"U","count":3,"_links":{"valueLink":[{"href":"/api/v3/users/20"}]}},
              {"value":"G","count":2,"_links":{"valueLink":[{"href":"/api/v3/groups/21"}]}},
              {"value":null,"count":4,"_links":{"valueLink":[{"href":null}]}},
              {"value":null,"count":0,"_links":{"valueLink":[]}}],"_embedded":{"elements":[]},"_links":{}}
            """);
        Assert.Equal(new Dictionary<int, int> { [20] = 3, [21] = 2 }, await server.Client().CountByAssigneeAsync(8));
        string query = Assert.Single(server.Calls).PathAndQuery;
        Assert.Contains("groupBy=assignee", query);
        Assert.Contains("filters=[]", query);
    }

    [Fact]
    public async Task Missing_groups_mean_no_counts()
    {
        var server = new FakeServer().On("GET", "/workspaces/8/work_packages", Json.List());
        Assert.Empty(await server.Client().CountByAssigneeAsync(8));
    }

    [Theory]
    [InlineData("P1DT8H", 32)]
    [InlineData("PT10H19M48S", 10.33)]
    [InlineData("PT3H49M59S", 3.83)]
    [InlineData("P100DT4H30M", 2404.5)]
    public async Task Durations_are_read_as_hours(string text, double hours)
    {
        string wp = Json.Wp(7, $"\"estimatedTime\":\"{text}\",\"spentTime\":\"{text}\"");
        RemoteWorkPackage read = await new FakeServer().On("GET", "/work_packages/7", wp).Client().GetWorkPackageAsync(Project, 7);
        Assert.Equal(((decimal)hours, (decimal)hours), (read.EstimatedHours, read.SpentHours));
    }

    [Fact]
    public async Task Missing_durations_are_null_and_nonsense_is_an_error()
    {
        RemoteWorkPackage read = await new FakeServer().On("GET", "/work_packages/7", Json.Wp(7)).Client().GetWorkPackageAsync(Project, 7);
        Assert.Equal((null, null, null), (read.EstimatedHours, read.SpentHours, read.AssigneeId));
        var broken = new FakeServer().On("GET", "/work_packages/7", Json.Wp(7, "\"spentTime\":\"soon\""));
        await Assert.ThrowsAsync<OpenProjectException>(() => broken.Client().GetWorkPackageAsync(Project, 7));
    }

    [Fact]
    public async Task Load_reads_all_pages_with_closed_work_packages_and_without_subprojects()
    {
        const string next = "/api/v3/workspaces/8/work_packages?offset=2";
        FakeServer server = WithCalendar(new FakeServer()
            .On("GET", "offset=2", Json.Page(2, null, Json.Wp(11, "\"date\":\"2027-01-15\"", type: 2, parent: "\"/api/v3/work_packages/10\"")))
            .On("GET", "/workspaces/8/work_packages", Json.Page(2, next, Json.Wp(10, guid: "\"ABC\"")))
            .On("GET", "/relations", Json.List(Json.Relation(5, 11, 10), Json.Relation(6, 10, 99, "relates", "null"))),
            """{"date":"2027-05-06","name":"Feiertag"}""");

        RemoteSnapshot snapshot = await server.Client().LoadAsync(Project, From, To);

        string query = server.Calls[0].PathAndQuery;
        Assert.Contains("filters=[]", query);
        Assert.Contains("includeSubprojects=false", query);
        Assert.Contains("sortBy=[[\"id\",\"asc\"]]", query);

        RemoteWorkPackage task = snapshot.WorkPackages[0], milestone = snapshot.WorkPackages[1];
        Assert.Equal((10, 3, "A", 1, (int?)null), (task.Id, task.LockVersion, task.Subject, task.TypeId, task.ParentId));
        Assert.Equal((new DateTime(2027, 1, 4), new DateTime(2027, 1, 5)), (task.StartDate!.Value, task.DueDate!.Value));
        Assert.Equal((true, "ABC", 40, "Neu"), (task.ScheduleManually, task.MspGuid, task.PercentageDone, task.StatusName));
        Assert.Equal((2, 10), (milestone.TypeId, milestone.ParentId));
        Assert.Equal(new DateTime(2027, 1, 15), milestone.StartDate);
        Assert.Equal(new DateTime(2027, 1, 15), milestone.DueDate);

        RemoteRelation follows = snapshot.Relations[0], relates = snapshot.Relations[1];
        Assert.Equal((5, 11, 10, "follows", 2, true), (follows.Id, follows.FromId, follows.ToId, follows.Type, follows.Lag, follows.IsOwn));
        Assert.Equal(("relates", 0), (relates.Type, relates.Lag));
        Assert.Contains("\"involved\":{\"operator\":\"=\",\"values\":[\"10\",\"11\"]}", server.Calls[2].PathAndQuery);

        Assert.True(snapshot.Calendar.NonWorkingWeekdays.SetEquals([DayOfWeek.Friday, DayOfWeek.Sunday]));
        Assert.Equal(new DateTime(2027, 5, 6), Assert.Single(snapshot.Calendar.Holidays));
        Assert.Contains("[\"2027-01-01\",\"2027-12-31\"]", server.Calls.Last().PathAndQuery);
    }

    [Fact]
    public async Task Load_reports_the_work_packages_page_by_page()
    {
        const string next = "/api/v3/workspaces/8/work_packages?offset=2";
        FakeServer server = WithCalendar(new FakeServer()
            .On("GET", "offset=2", Json.Page(3, null, Json.Wp(12)))
            .On("GET", "/workspaces/8/work_packages", Json.Page(3, next, Json.Wp(10), Json.Wp(11)))
            .On("GET", "/relations", Json.List()));
        var reports = new Reports();

        await server.Client().LoadAsync(Project, From, To, default, reports);

        Assert.Equal([(2, 3), (3, 3)], reports);
    }

    [Fact]
    public async Task An_empty_project_reports_zero_of_zero()
    {
        FakeServer server = WithCalendar(new FakeServer().On("GET", "/workspaces/8/work_packages", Json.List()));
        var reports = new Reports();
        await server.Client().LoadAsync(Project, From, To, default, reports);
        Assert.Equal([(0, 0)], reports);
    }

    /// <summary>Unlike Progress it reports at once, in order.</summary>
    private sealed class Reports : List<(int Done, int Total)>, IProgress<LoadProgress>
    {
        public void Report(LoadProgress value) => Add((value.Done, value.Total));
    }

    [Fact]
    public async Task Relations_are_loaded_in_chunks_and_counted_once()
    {
        string[] all = Enumerable.Range(1, 150).Select(i => Json.Wp(i)).ToArray();
        FakeServer server = WithCalendar(new FakeServer()
            .On("GET", "/workspaces/8/work_packages", Json.List(all))
            .On("GET", "/relations", Json.List(Json.Relation(5, 1, 150))));

        RemoteSnapshot snapshot = await server.Client().LoadAsync(Project, From, To);

        Assert.Equal(2, server.Calls.Count(c => c.PathAndQuery.Contains("/relations")));
        Assert.Single(snapshot.Relations);
        Assert.All(server.Calls, c => Assert.True(c.Url.PathAndQuery.Length < 4000));
    }

    [Fact]
    public async Task An_empty_project_needs_no_relation_query()
    {
        FakeServer server = WithCalendar(new FakeServer().On("GET", "/workspaces/8/work_packages", Json.List()));
        RemoteSnapshot snapshot = await server.Client().LoadAsync(Project, From, To);
        Assert.Empty(snapshot.WorkPackages);
    }

    [Fact]
    public async Task Incomplete_lists_are_an_error()
    {
        var server = new FakeServer().On("GET", "/workspaces/8/work_packages", Json.Page(3, null, Json.Wp(1)));
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => server.Client().LoadAsync(Project, From, To));
        Assert.Equal(OpenProjectErrorKind.UnexpectedResponse, error.Kind);
    }

    [Theory]
    [InlineData("https://evil.example/api/v3/x")]
    [InlineData("//evil.example/api/v3/x")]
    [InlineData("http://op.example/api/v3/x")]
    public async Task Links_to_other_servers_are_not_followed(string next)
    {
        var server = new FakeServer().On("GET", "/statuses", Json.Page(2, next, """{"id":1}"""));
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => server.Client().GetStatusesAsync());
        Assert.Equal(OpenProjectErrorKind.UnexpectedResponse, error.Kind);
        Assert.Single(server.Calls);
    }

    [Fact]
    public async Task Subjects_that_look_like_a_timestamp_stay_unchanged()
    {
        var server = new FakeServer().On("GET", "/work_packages/7", Json.Wp(7, subject: "2027-01-04T00:00:00Z"));
        Assert.Equal("2027-01-04T00:00:00Z", (await server.Client().GetWorkPackageAsync(Project, 7)).Subject);
    }

    [Fact]
    public async Task Search_by_guid_uses_the_stored_notation()
    {
        var guid = Guid.Parse("0a0b0c0d-0000-0000-0000-00000000000f");
        var server = new FakeServer().On("GET", "/workspaces/8/work_packages", Json.List(Json.Wp(7)));

        Assert.Equal(7, Assert.Single(await server.Client().FindByTaskGuidAsync(Project, guid)).Id);
        Assert.Contains("\"customField4\":{\"operator\":\"=\",\"values\":[\"0A0B0C0D-0000-0000-0000-00000000000F\"]}",
            server.Calls[0].PathAndQuery);
    }

    [Theory]
    [InlineData("https://op.example/", "/api/v3/statuses")]
    [InlineData(" https://op.example/api/v3/ ", "/api/v3/statuses")]
    [InlineData("https://op.example/openproject", "/openproject/api/v3/statuses")]
    [InlineData("http://localhost:8080", "/api/v3/statuses")]
    public async Task Instance_address_is_normalized(string url, string expected)
    {
        var server = new FakeServer().On("GET", "/statuses", Json.List());
        await server.Client(url).GetStatusesAsync();
        Assert.Equal(expected, server.Calls[0].PathAndQuery);
    }

    [Theory]
    [InlineData("http://op.example")]
    [InlineData("op.example")]
    [InlineData("https://user:pw@op.example")]
    [InlineData("https://op.example/?a=1")]
    [InlineData("")]
    public void Unsafe_or_invalid_addresses_are_rejected(string url) =>
        Assert.Throws<ArgumentException>(() => new OpenProjectClient(url, "t"));

    [Fact]
    public void Empty_token_is_rejected() =>
        Assert.Throws<ArgumentException>(() => new OpenProjectClient("https://op.example", " "));

    [Fact]
    public async Task Time_entries_are_read_without_running_ones_and_meetings()
    {
        static string Entry(int id, string hours, string entity, string ongoing = "false") => $$"""
            {"_type":"TimeEntry","id":{{id}},"hours":{{hours}},"spentOn":"2027-01-04","ongoing":{{ongoing}},
            "_links":{"entity":{"href":"/api/v3/{{entity}}"},"user":{"href":"/api/v3/users/20"} } }
            """;
        var server = new FakeServer().On("GET", "offset=2", Json.Page(4, null, Entry(4, "\"PT1H\"", "work_packages/8")))
            .On("GET", "/time_entries", Json.Page(4, "/api/v3/time_entries?offset=2", Entry(1, "\"PT20M\"", "work_packages/7"),
                Entry(2, "null", "work_packages/7", "true"), Entry(3, "\"PT1H\"", "meetings/7")));
        IReadOnlyList<TimeEntry> entries = await server.Client().GetTimeEntriesAsync(new ProjectRef(5, "customField4"));

        Assert.Equal(new[] { (7, 20, new DateTime(2027, 1, 4)), (8, 20, new DateTime(2027, 1, 4)) },
            entries.Select(e => (e.WorkPackageId, e.UserId, e.Day)));
        Assert.Equal(1.0 / 3, entries[0].Hours, 6);
        Assert.Contains("\"project_id\":{\"operator\":\"=\",\"values\":[\"5\"]}", server.Calls[0].PathAndQuery);
    }
}
