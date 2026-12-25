namespace MSOPx.OpenProject.Tests;

/// <summary>Documents in the form measured against 17.1.0.</summary>
public class ViewTests
{
    private static string View(int query, string type, string name) =>
        $$"""{"_type":"{{type}}","id":{{query + 100}},"_links":{"query":{"href":"/api/v3/queries/{{query}}","title":"{{name}}"} } }""";

    private static string Query(string sort, int total, params int[] ids) =>
        $$"""
        {"_type":"Query","id":5,"_links":{"sortBy":[{"href":"/api/v3/queries/sort_bys/{{sort}}"}]},"_embedded":{"results":
        {"total":{{total}},"count":{{ids.Length}},"_embedded":{"elements":[{{string.Join(",", ids.Select(i => "{\"id\":" + i + "}"))}}]} } } }
        """;

    [Fact]
    public async Task Views_are_tables_and_gantt_charts_of_the_project()
    {
        var server = new FakeServer().On("GET", "/views", Json.List(View(1, "Views::WorkPackagesTable", "Plan"),
            View(2, "Views::TeamPlanner", "Team"), View(3, "Views::Gantt", "Gantt")));

        IReadOnlyList<ViewInfo> views = await server.Client().GetViewsAsync(8);

        Assert.Equal([(3, "Gantt", true), (1, "Plan", false)], views.Select(v => (v.QueryId, v.Name, v.IsGantt)));
        Assert.Contains("""{"project":{"operator":"=","values":["8"]}}""", server.Calls.Single().PathAndQuery);
    }

    [Fact]
    public async Task The_order_is_read_page_by_page()
    {
        var server = new FakeServer()
            .On("GET", "offset=1", Query("subject-asc", 3, 12, 10))
            .On("GET", "offset=2", Query("subject-asc", 3, 11));
        Assert.Equal([12, 10, 11], await server.Client().GetViewOrderAsync(5));
        Assert.Equal(2, server.Calls.Count);
    }

    [Fact]
    public async Task Sorted_by_hand_the_positions_count()
    {
        var server = new FakeServer()
            .On("GET", "/queries/5/order", """{"11":-5,"10":2000,"77":1}""")
            .On("GET", "offset=1&sortBy=[[\"id\",\"asc\"]]", Query("id-asc", 3, 10, 11))
            .On("GET", "offset=2&sortBy=[[\"id\",\"asc\"]]", Query("id-asc", 3, 12))
            .On("GET", "offset=1", Query("manualSorting-asc", 3, 11, 10));

        // 12 was added after the view had been sorted.
        Assert.Equal([11, 10, 12], await server.Client().GetViewOrderAsync(5));
    }

    [Fact]
    public async Task An_empty_view_is_no_error()
    {
        var server = new FakeServer().On("GET", "/queries/5", Query("id-asc", 0));
        Assert.Empty(await server.Client().GetViewOrderAsync(5));
    }

    [Theory]
    [InlineData(2, 10, 10)] // The same one twice.
    [InlineData(4, 10, 11)] // Always the same page.
    public async Task A_changing_view_is_an_error(int total, int first, int second)
    {
        var server = new FakeServer().On("GET", "/queries/5", Query("id-asc", total, first, second));
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => server.Client().GetViewOrderAsync(5));
        Assert.Equal(OpenProjectErrorKind.UnexpectedResponse, error.Kind);
    }
}
