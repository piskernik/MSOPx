using System.Net;
using System.Net.Http;
using System.Text;
using Newtonsoft.Json.Linq;

namespace MSOPx.OpenProject.Tests;

internal sealed record Call(string Method, Uri Url, string? Authorization, JObject? Body)
{
    public string PathAndQuery => Uri.UnescapeDataString(Url.PathAndQuery);
}

/// <summary>Answers with prepared documents. The first matching route wins.</summary>
internal sealed class FakeServer : HttpMessageHandler
{
    public const string Token = "secret-token-123";

    private readonly List<(string Method, string Part, int Status, Func<Call, string> Answer)> _routes = new();

    public List<Call> Calls { get; } = new();

    public OpenProjectClient Client(string url = "https://op.example") => new(url, Token, this);

    public FakeServer On(string method, string part, string answer, int status = 200) =>
        On(method, part, _ => answer, status);

    public FakeServer On(string method, string part, Func<Call, string> answer, int status = 200)
    {
        _routes.Add((method, part, status, answer));
        return this;
    }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellation)
    {
        string? body = request.Content == null ? null : await request.Content.ReadAsStringAsync();
        var call = new Call(request.Method.Method, request.RequestUri!, request.Headers.Authorization?.ToString(),
            body == null ? null : JObject.Parse(body));
        Calls.Add(call);
        foreach (var route in _routes)
        {
            if (route.Method == call.Method && call.PathAndQuery.Contains(route.Part))
            {
                return new HttpResponseMessage((HttpStatusCode)route.Status)
                {
                    Content = new StringContent(route.Answer(call), Encoding.UTF8, "application/hal+json"),
                };
            }
        }

        throw new InvalidOperationException("No route for " + call.Method + " " + call.PathAndQuery);
    }
}

/// <summary>Documents in the form measured against 17.1.0, reduced to the relevant fields.</summary>
internal static class Json
{
    public static string List(params string[] elements) => Page(elements.Length, null, elements);

    public static string Page(int total, string? next, params string[] elements) =>
        $$"""{"_type":"Collection","total":{{total}},"_embedded":{"elements":[{{string.Join(",", elements)}}]},"_links":{ {{(next == null ? "" : $$""" "nextByOffset":{"href":"{{next}}"} """)}} } }""";

    public static string Wp(int id, string dates = "\"startDate\":\"2027-01-04\",\"dueDate\":\"2027-01-05\"",
        int type = 1, string parent = "null", string guid = "null", string subject = "A", bool manual = true) =>
        $$"""
        {"_type":"WorkPackage","id":{{id}},"lockVersion":3,"subject":"{{subject}}",{{dates}},"scheduleManually":{{(manual ? "true" : "false")}},
        "ignoreNonWorkingDays":false,"percentageDone":40,"customField4":{{guid}},
        "_links":{"type":{"href":"/api/v3/types/{{type}}"},"status":{"href":"/api/v3/statuses/1","title":"Neu"},"parent":{"href":{{parent}} } } }
        """;

    public static string Relation(int id, int from, int to, string type = "follows", string lag = "2") =>
        $$"""
        {"_type":"Relation","id":{{id}},"type":"{{type}}","lag":{{lag}},"description":"MSOPx",
        "_links":{"from":{"href":"/api/v3/work_packages/{{from}}"},"to":{"href":"/api/v3/work_packages/{{to}}"} } }
        """;

    public static string Error(string id, string message, string? attribute = null) =>
        $$"""{"_type":"Error","errorIdentifier":"urn:openproject-org:api:v3:errors:{{id}}","message":"{{message}}","_embedded":{"details":{"attribute":"{{attribute}}"} } }""";
}
