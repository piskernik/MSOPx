using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Text;

namespace MSOPx.OpenProject.Tests;

public class ErrorTests
{
    private static Task<OpenProjectException> Fail(FakeServer server) =>
        Assert.ThrowsAsync<OpenProjectException>(() => server.Client().UpdateRelationAsync(5, "follows", 0));

    [Theory]
    [InlineData(401, OpenProjectErrorKind.Authentication)]
    [InlineData(403, OpenProjectErrorKind.Permission)]
    [InlineData(404, OpenProjectErrorKind.NotFound)]
    [InlineData(409, OpenProjectErrorKind.Conflict)]
    [InlineData(422, OpenProjectErrorKind.Validation)]
    [InlineData(400, OpenProjectErrorKind.Server)]
    [InlineData(500, OpenProjectErrorKind.Server)]
    public async Task Status_codes_become_kinds(int status, OpenProjectErrorKind kind)
    {
        OpenProjectException error = await Fail(new FakeServer()
            .On("PATCH", "/relations/5", Json.Error("X", "Grund", "subject"), status));

        Assert.Equal((kind, status, "Grund"), (error.Kind, error.StatusCode, error.Message));
        Assert.Equal("subject", Assert.Single(error.Details).Attribute);
        Assert.DoesNotContain(FakeServer.Token, error.ToString());
    }

    [Fact]
    public async Task Multiple_validation_errors_are_listed()
    {
        string answer = $$"""
            {"_type":"Error","message":"Mehrere","_embedded":{"errors":[{{Json.Error("P", "Vergeben", "to")}},{{Json.Error("P", "Zyklisch", "base")}}] } }
            """;
        OpenProjectException error = await Fail(new FakeServer().On("PATCH", "/relations/5", answer, 422));
        Assert.Equal([("to", "Vergeben"), ("base", "Zyklisch")], error.Details.Select(d => (d.Attribute!, d.Message)));
    }

    [Theory]
    [InlineData(502, "<html>Bad Gateway</html>", OpenProjectErrorKind.Server)]
    [InlineData(401, "", OpenProjectErrorKind.Authentication)]
    [InlineData(200, "<html>Login</html>", OpenProjectErrorKind.UnexpectedResponse)]
    [InlineData(200, "", OpenProjectErrorKind.UnexpectedResponse)]
    [InlineData(200, "[1]", OpenProjectErrorKind.UnexpectedResponse)]
    [InlineData(200, "{\"id\":5}", OpenProjectErrorKind.UnexpectedResponse)]
    public async Task Answers_that_do_not_come_from_the_api_are_handled(int status, string body, OpenProjectErrorKind kind) =>
        Assert.Equal(kind, (await Fail(new FakeServer().On("PATCH", "/relations/5", body, status))).Kind);

    [Fact]
    public async Task Requests_are_logged_without_address_token_or_content()
    {
        var lines = new List<string>();
        var server = new FakeServer()
            .On("GET", "/work_packages/7", Json.Wp(7, subject: "Secret task"))
            .On("GET", "/workspaces/8/work_packages", Json.Error("X", "Secret message", "subject"), 422);
        using var client = new OpenProjectClient("https://op.example/sub", FakeServer.Token, server, log: lines.Add);
        var project = new ProjectRef(8, "customField4");

        await client.GetWorkPackageAsync(project, 7);
        await Assert.ThrowsAsync<OpenProjectException>(() => client.FindByTaskGuidAsync(project, Guid.NewGuid()));

        Assert.Equal(2, lines.Count);
        Assert.Matches(@"^GET /work_packages/7 200 \d+ ms$", lines[0]);
        Assert.Matches(@"^GET /workspaces/8/work_packages 422 \d+ ms Validation \(subject\)$", lines[1]);
    }

    [Fact]
    public async Task Failed_connections_are_logged()
    {
        var lines = new List<string>();
        using var client = new OpenProjectClient("http://127.0.0.1:" + FreePort(), "t", log: lines.Add);
        await Assert.ThrowsAsync<OpenProjectException>(() => client.GetStatusesAsync());
        Assert.Matches(@"^GET /statuses - \d+ ms Network$", Assert.Single(lines));
    }

    [Fact]
    public async Task Unreachable_server_is_a_network_error()
    {
        using var client = new OpenProjectClient("http://127.0.0.1:" + FreePort(), "t");
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => client.GetStatusesAsync());
        Assert.Equal(OpenProjectErrorKind.Network, error.Kind);

        // The innermost cause tells an invalid certificate from a wrong host name.
        Assert.Equal(error.GetBaseException().Message, Assert.Single(error.Details).Message);
    }

    [Fact]
    public async Task Silent_server_is_a_timeout()
    {
        using var server = new LocalServer(null);
        using var client = new OpenProjectClient(server.Url, "t", timeout: TimeSpan.FromMilliseconds(300));
        var watch = System.Diagnostics.Stopwatch.StartNew();
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => client.GetStatusesAsync());
        Assert.Equal(OpenProjectErrorKind.Timeout, error.Kind);
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(10), $"Took {watch.Elapsed}");
    }

    [Fact]
    public async Task Cancellation_by_the_user_is_not_an_error_of_the_server()
    {
        using var server = new LocalServer(null);
        using var client = new OpenProjectClient(server.Url, "t");
        using var cancel = new CancellationTokenSource(200);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => client.GetStatusesAsync(cancel.Token));
    }

    [Fact]
    public async Task Redirects_are_reported_and_not_followed()
    {
        using var server = new LocalServer("HTTP/1.1 302 Found\r\nLocation: /login\r\nContent-Length: 0\r\nConnection: close\r\n\r\n");
        using var client = new OpenProjectClient(server.Url, "t");
        var error = await Assert.ThrowsAsync<OpenProjectException>(() => client.UpdateRelationAsync(5, "follows", 0));
        Assert.Equal((OpenProjectErrorKind.UnexpectedResponse, 302), (error.Kind, error.StatusCode));
        Assert.Equal(1, server.Connections);
    }

    private static int FreePort()
    {
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        int port = ((IPEndPoint)listener.LocalEndpoint).Port;
        listener.Stop();
        return port;
    }

    /// <summary>A real connection, because redirects and timeouts are handled below the fake.</summary>
    private sealed class LocalServer : IDisposable
    {
        private readonly TcpListener _listener = new(IPAddress.Loopback, 0);
        private readonly List<TcpClient> _clients = new();

        public LocalServer(string? answer)
        {
            _listener.Start();
            _ = Serve(answer);
        }

        public string Url => "http://127.0.0.1:" + ((IPEndPoint)_listener.LocalEndpoint).Port;
        public int Connections => _clients.Count;

        public void Dispose()
        {
            _listener.Stop();
            _clients.ForEach(c => c.Dispose());
        }

        private async Task Serve(string? answer)
        {
            try
            {
                while (true)
                {
                    TcpClient client = await _listener.AcceptTcpClientAsync();
                    _clients.Add(client);
                    if (answer != null)
                    {
                        var reader = new StreamReader(client.GetStream());
                        while (!string.IsNullOrEmpty(await reader.ReadLineAsync()))
                        {
                        }

                        byte[] bytes = Encoding.ASCII.GetBytes(answer);
                        await client.GetStream().WriteAsync(bytes, 0, bytes.Length);
                    }
                }
            }
            catch (Exception e) when (e is SocketException or ObjectDisposedException or InvalidOperationException or IOException)
            {
                // Listener stopped or client gone.
            }
        }
    }
}
