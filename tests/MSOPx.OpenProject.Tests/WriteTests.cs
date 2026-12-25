using MSOPx.Core;
using Newtonsoft.Json.Linq;

namespace MSOPx.OpenProject.Tests;

public class WriteTests
{
    private static readonly ProjectRef Project = new(8, "customField4");
    private static readonly Guid Task1 = Guid.Parse("0a0b0c0d-0000-0000-0000-00000000000f");
    private const string StoredGuid = "\"0A0B0C0D-0000-0000-0000-00000000000F\"";

    private static DesiredWorkPackage Desired(bool summary = false, bool milestone = false)
    {
        var plan = new PlanSnapshot();
        plan.Tasks.Add(new PlanTask
        {
            Guid = Task1, Name = "A", IsSummary = summary, IsMilestone = milestone,
            Start = new DateTime(2027, 1, 4, 8, 0, 0), Finish = new DateTime(2027, 1, 5, 17, 0, 0),
        });
        return SyncDiff.Compute(plan, new RemoteSnapshot(), new TypeMapping(1, 2, 3)).Desired[Task1];
    }

    private static void AssertJson(string expected, JObject? actual) =>
        Assert.True(JToken.DeepEquals(JObject.Parse(expected), actual), $"Actual: {actual}");

    [Fact]
    public async Task Create_sends_all_fields_of_a_task()
    {
        var server = new FakeServer().On("POST", "/api/v3/workspaces/8/work_packages?notify=false",
            Json.Wp(12, guid: StoredGuid, parent: "\"/api/v3/work_packages/10\""), 201);

        WriteResult result = await server.Client().CreateWorkPackageAsync(Project, Task1, Desired(), 10);

        Assert.Equal(12, result.WorkPackage.Id);
        Assert.Empty(result.Deviations);
        AssertJson($$$"""
            {"subject":"A","customField4":{{{StoredGuid}}},"scheduleManually":true,"ignoreNonWorkingDays":false,
             "startDate":"2027-01-04","dueDate":"2027-01-05",
             "_links":{"type":{"href":"/api/v3/types/1"},"parent":{"href":"/api/v3/work_packages/10"} } }
            """, server.Calls[0].Body);
    }

    [Fact]
    public async Task Milestones_send_a_single_date()
    {
        var server = new FakeServer().On("POST", "/work_packages",
            Json.Wp(12, "\"date\":\"2027-01-05\"", type: 2, guid: StoredGuid), 201);

        WriteResult result = await server.Client().CreateWorkPackageAsync(Project, Task1, Desired(milestone: true), null);

        Assert.Empty(result.Deviations);
        AssertJson($$$"""
            {"subject":"A","customField4":{{{StoredGuid}}},"scheduleManually":true,"ignoreNonWorkingDays":false,
             "date":"2027-01-05","_links":{"type":{"href":"/api/v3/types/2"},"parent":{"href":null} } }
            """, server.Calls[0].Body);
    }

    [Fact]
    public async Task Summaries_are_created_manually_scheduled_and_never_send_dates()
    {
        string answer = Json.Wp(12, "\"startDate\":null,\"dueDate\":null", type: 3, guid: StoredGuid);
        var server = new FakeServer().On("POST", "/work_packages", answer, 201).On("PATCH", "/work_packages/12", answer);
        OpenProjectClient client = server.Client();

        await client.CreateWorkPackageAsync(Project, Task1, Desired(summary: true), null);
        await client.UpdateWorkPackageAsync(Project, 12, 3, Task1, Desired(summary: true), null);

        const string common = $$"""
            "subject":"A","customField4":{{StoredGuid}},"_links":{"type":{"href":"/api/v3/types/3"},"parent":{"href":null} }
            """;
        AssertJson($$"""{"scheduleManually":true,{{common}}}""", server.Calls[0].Body);
        AssertJson($$"""{"lockVersion":3,{{common}}}""", server.Calls[1].Body);
    }

    [Fact]
    public async Task Update_sends_the_lock_version_without_notification()
    {
        var server = new FakeServer().On("PATCH", "/api/v3/work_packages/12?notify=false", Json.Wp(12, guid: StoredGuid));
        await server.Client().UpdateWorkPackageAsync(Project, 12, 7, Task1, Desired(), null);
        Assert.Equal(7, (int)server.Calls[0].Body!["lockVersion"]!);
    }

    private static DesiredWorkPackage Detailed(double work, int percent, string? state = null, RemoteWorkPackage? existing = null)
    {
        Guid resource = Guid.NewGuid();
        var task = new PlanTask { Guid = Task1, Name = "A", WorkMinutes = work, PercentComplete = percent, SyncStateText = state };
        if (work > 0)
        {
            task.Assignments.Add(new PlanAssignment(resource, work));
        }

        var remote = new RemoteSnapshot { Assignees = [new RemotePrincipal(21, "G", "groups")] };
        if (existing != null)
        {
            remote.WorkPackages.Add(existing);
        }

        var plan = new PlanSnapshot { Tasks = { task } };
        return SyncDiff.Compute(plan, remote, new TypeMapping(1, 2, 3), new SyncOptions { Assignees = { [resource] = 21 } }).Desired[Task1];
    }

    [Fact]
    public async Task Effort_first_progress_and_assignee_are_sent()
    {
        var server = new FakeServer().On("POST", "/work_packages", Json.Wp(12, guid: StoredGuid), 201);
        WriteResult result = await server.Client().CreateWorkPackageAsync(Project, Task1, Detailed(620, 30), null);

        JObject body = server.Calls[0].Body!;
        Assert.Equal(("PT37188S", 30), ((string?)body["estimatedTime"], (int?)body["percentageDone"]));
        Assert.Equal("/api/v3/groups/21", (string?)body.SelectToken("_links.assignee.href"));
        Assert.Contains("estimatedTime", result.Deviations);
        Assert.Contains("assignee", result.Deviations);
    }

    [Fact]
    public async Task Effort_and_assignee_are_cleared_with_null()
    {
        var existing = new RemoteWorkPackage { Id = 12, MspGuid = SyncState.FormatGuid(Task1), EstimatedHours = 8, AssigneeId = 21 };
        DesiredWorkPackage desired = Detailed(0, 0, new SyncState(Task1, 3, "x", 8, 21).ToString(), existing);
        var server = new FakeServer().On("PATCH", "/work_packages/12", Json.Wp(12, guid: StoredGuid));
        await server.Client().UpdateWorkPackageAsync(Project, 12, 3, Task1, desired, null);

        JObject body = server.Calls[0].Body!;
        Assert.Equal(JTokenType.Null, body["estimatedTime"]!.Type);
        Assert.False(body.ContainsKey("percentageDone"));
        Assert.Equal(JTokenType.Null, body.SelectToken("_links.assignee.href")!.Type);
    }

    [Fact]
    public async Task Dates_switched_off_are_not_part_of_the_request()
    {
        var plan = new PlanSnapshot { Tasks = { new PlanTask { Guid = Task1, Name = "A", Start = new DateTime(2027, 1, 4), Finish = new DateTime(2027, 1, 5) } } };
        var options = new SyncOptions { Settings = { Off = { PlanField.Dates } } };
        var remote = new RemoteSnapshot { WorkPackages = { new RemoteWorkPackage { Id = 12, TypeId = 1, MspGuid = SyncState.FormatGuid(Task1) } } };
        var server = new FakeServer().On("POST", "/work_packages", Json.Wp(12, guid: StoredGuid), 201)
            .On("PATCH", "/work_packages/12", Json.Wp(12, guid: StoredGuid, manual: false));
        DesiredWorkPackage created = SyncDiff.Compute(plan, new RemoteSnapshot(), new TypeMapping(1, 2, 3), options).Desired[Task1];
        DesiredWorkPackage updated = SyncDiff.Compute(plan, remote, new TypeMapping(1, 2, 3), options).Desired[Task1];

        await server.Client().CreateWorkPackageAsync(Project, Task1, created, null);
        WriteResult result = await server.Client().UpdateWorkPackageAsync(Project, 12, 3, Task1, updated, null);

        Assert.Empty(result.Deviations);
        Assert.True((bool)server.Calls[0].Body!["scheduleManually"]!);
        Assert.False(server.Calls[1].Body!.ContainsKey("scheduleManually"));
        Assert.All(server.Calls, c => Assert.False(c.Body!.ContainsKey("startDate") || c.Body.ContainsKey("dueDate") || c.Body.ContainsKey("date")));
    }

    [Fact]
    public async Task Silently_changed_values_are_reported()
    {
        var server = new FakeServer().On("POST", "/work_packages", Json.Wp(12,
            "\"startDate\":\"2027-01-07\",\"dueDate\":\"2027-01-08\"", type: 5, subject: "B", manual: false,
            parent: "\"/api/v3/work_packages/99\""), 201);

        WriteResult result = await server.Client().CreateWorkPackageAsync(Project, Task1, Desired(), 10);

        Assert.Equal(12, result.WorkPackage.Id);
        Assert.Equal(["subject", "type", "parent", "customField4", "scheduleManually", "startDate", "dueDate"],
            result.Deviations);
    }

    [Fact]
    public async Task Relations_are_created_with_marker_from_successor_to_predecessor()
    {
        var server = new FakeServer().On("POST", "/api/v3/work_packages/11/relations", Json.Relation(5, 11, 10), 201);

        RemoteRelation relation = await server.Client().CreateRelationAsync(11, 10, "follows", -2);

        Assert.Equal(5, relation.Id);
        AssertJson("""{"type":"follows","lag":-2,"description":"MSOPx","_links":{"to":{"href":"/api/v3/work_packages/10"}}}""",
            server.Calls[0].Body);
    }

    [Fact]
    public async Task Relation_update_sends_the_lag_for_follows_only()
    {
        var server = new FakeServer().On("PATCH", "/api/v3/relations/5", Json.Relation(5, 11, 10));
        OpenProjectClient client = server.Client();

        await client.UpdateRelationAsync(5, "follows", 0);
        await client.UpdateRelationAsync(5, "relates", 0);

        AssertJson("""{"type":"follows","lag":0}""", server.Calls[0].Body);
        AssertJson("""{"type":"relates"}""", server.Calls[1].Body);
    }

    [Fact]
    public async Task Links_contain_the_folder_of_the_instance()
    {
        var server = new FakeServer().On("POST", "/openproject/api/v3/work_packages/11/relations", Json.Relation(5, 11, 10), 201);
        await server.Client("https://op.example/openproject").CreateRelationAsync(11, 10, "follows", 0);
        Assert.Equal("/openproject/api/v3/work_packages/10", (string?)server.Calls[0].Body!.SelectToken("_links.to.href"));
    }
}
