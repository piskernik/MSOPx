using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace MSOPx.OpenProject
{
    /// <summary>Sends requests, checks answers and turns every failure into an <see cref="OpenProjectException"/>.</summary>
    internal sealed class ApiConnection : IDisposable
    {
        private const string ApiPath = "/api/v3";

        private readonly HttpClient _http;
        private readonly Uri _origin;
        private readonly TimeSpan _timeout;
        private readonly Action<string>? _log;

        public ApiConnection(string instanceUrl, string token, HttpMessageHandler? handler, TimeSpan timeout,
            Action<string>? log)
        {
            if (string.IsNullOrWhiteSpace(token))
            {
                throw new ArgumentException("The API token is empty.", nameof(token));
            }

            Uri instance = ParseInstanceUrl(instanceUrl);
            _origin = new Uri(instance.GetLeftPart(UriPartial.Authority));
            Root = instance.AbsolutePath.TrimEnd('/') + ApiPath;
            _timeout = timeout;
            _log = log;

            // A redirect would turn a POST into a GET, so it is reported instead of followed.
            _http = new HttpClient(handler ?? new HttpClientHandler { AllowAutoRedirect = false })
            {
                Timeout = Timeout.InfiniteTimeSpan,
            };
            _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue(
                "Basic", Convert.ToBase64String(Encoding.UTF8.GetBytes("apikey:" + token.Trim())));
            _http.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/hal+json"));
            _http.DefaultRequestHeaders.UserAgent.Add(new ProductInfoHeaderValue("MSOPx", null));
        }

        /// <summary>Path of the API, including the folder if OpenProject does not run at the root of the host.</summary>
        public string Root { get; }

        public Task<JObject> GetAsync(string path, CancellationToken cancellation) =>
            SendAsync(HttpMethod.Get, Root + path, null, cancellation);

        public Task<JObject> PostAsync(string path, JObject body, CancellationToken cancellation) =>
            SendAsync(HttpMethod.Post, Root + path, body, cancellation);

        public Task<JObject> PatchAsync(string path, JObject body, CancellationToken cancellation) =>
            SendAsync(new HttpMethod("PATCH"), Root + path, body, cancellation);

        /// <summary>Loads all pages of a collection.</summary>
        public async Task<List<JObject>> GetAllAsync(string path, CancellationToken cancellation,
            IProgress<LoadProgress>? progress = null)
        {
            var elements = new List<JObject>();
            string? next = Root + path;
            while (next != null)
            {
                JObject page = await SendAsync(HttpMethod.Get, next, null, cancellation).ConfigureAwait(false);
                if (!(page.SelectToken("_embedded.elements") is JArray items))
                {
                    throw Unexpected("The answer is not a collection.");
                }

                elements.AddRange(items.OfType<JObject>());
                next = page.Href("nextByOffset");
                if (page.Int("total") is int all)
                {
                    progress?.Report(new LoadProgress(elements.Count, all));
                }

                // An entry missed here would look deleted and might be created a second time.
                if (next == null && page.Int("total") is int total && elements.Count != total)
                {
                    throw Unexpected("The collection changed while it was being loaded.");
                }

                if (next != null && items.Count == 0)
                {
                    throw Unexpected("An empty page is followed by another one.");
                }
            }

            return elements;
        }

        public void Dispose() => _http.Dispose();

        internal static OpenProjectException Unexpected(string message, int? status = null, Exception? inner = null) =>
            new OpenProjectException(OpenProjectErrorKind.UnexpectedResponse, message, status, inner: inner);

        internal static Uri ParseInstanceUrl(string text)
        {
            if (!Uri.TryCreate((text ?? "").Trim(), UriKind.Absolute, out Uri? url)
                || !(url.Scheme == Uri.UriSchemeHttps || (url.Scheme == Uri.UriSchemeHttp && url.IsLoopback))
                || url.UserInfo.Length > 0 || url.Query.Length > 0 || url.Fragment.Length > 0)
            {
                // The token is sent with every request, so plain http is limited to this computer.
                throw new ArgumentException("A plain https address is required.", "instanceUrl");
            }

            string path = url.GetLeftPart(UriPartial.Path).TrimEnd('/');
            return new Uri(path.EndsWith(ApiPath, StringComparison.OrdinalIgnoreCase)
                ? path.Substring(0, path.Length - ApiPath.Length)
                : path);
        }

        private async Task<JObject> SendAsync(HttpMethod method, string href, JObject? body, CancellationToken cancellation)
        {
            var target = new Uri(_origin, href);
            if (target.GetLeftPart(UriPartial.Authority) != _origin.GetLeftPart(UriPartial.Authority))
            {
                // Links come from the server. Never carry the token to another host.
                throw Unexpected("A link in the answer points to another server.");
            }

            Stopwatch watch = Stopwatch.StartNew();
            using (var request = new HttpRequestMessage(method, target))
            using (var limit = CancellationTokenSource.CreateLinkedTokenSource(cancellation))
            {
                if (body != null)
                {
                    request.Content = new StringContent(body.ToString(Formatting.None), Encoding.UTF8, "application/json");
                }

                limit.CancelAfter(_timeout);
                try
                {
                    using (HttpResponseMessage response = await _http.SendAsync(request, limit.Token).ConfigureAwait(false))
                    {
                        string text = response.Content == null
                            ? ""
                            : await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                        JObject answer = Read((int)response.StatusCode, text);
                        Log(method, target, (int)response.StatusCode, watch, null);
                        return answer;
                    }
                }
                catch (OpenProjectException e)
                {
                    Log(method, target, e.StatusCode, watch, e);
                    throw;
                }
                catch (Exception e) when (cancellation.IsCancellationRequested)
                {
                    throw new OperationCanceledException("Cancelled.", e, cancellation);
                }
                catch (Exception e) when (limit.IsCancellationRequested)
                {
                    throw Failed(new OpenProjectException(OpenProjectErrorKind.Timeout,
                        "OpenProject did not answer in time.", inner: e));
                }
                catch (Exception e) when (e is HttpRequestException || e is IOException || e is OperationCanceledException)
                {
                    throw Failed(new OpenProjectException(OpenProjectErrorKind.Network, "OpenProject cannot be reached.",
                        details: new[] { new ErrorDetail(null, e.GetBaseException().Message) }, inner: e));
                }
            }

            OpenProjectException Failed(OpenProjectException error)
            {
                Log(method, target, null, watch, error);
                return error;
            }
        }

        /// <summary>
        /// Neither host nor query nor any text from the server: they may be confidential.
        /// </summary>
        private void Log(HttpMethod method, Uri target, int? status, Stopwatch watch, OpenProjectException? error)
        {
            if (_log == null)
            {
                return;
            }

            string path = target.AbsolutePath;
            path = path.StartsWith(Root, StringComparison.Ordinal) ? path.Substring(Root.Length) : "?";
            string line = $"{method} {(path.Length == 0 ? "/" : path)} {status?.ToString() ?? "-"} {watch.ElapsedMilliseconds} ms";
            if (error != null)
            {
                line += " " + error.Kind;
                string attributes = string.Join(", ", error.Details.Select(d => d.Attribute).Where(a => a != null));
                line += attributes.Length == 0 ? "" : " (" + attributes + ")";
            }

            _log(line);
        }

        private static JObject Read(int status, string text)
        {
            JObject? json = null;
            JsonException? parseError = null;
            try
            {
                // Dates stay text. Otherwise Json.NET converts them, depending on the time zone.
                using (var reader = new JsonTextReader(new StringReader(text)) { DateParseHandling = DateParseHandling.None })
                {
                    json = JToken.ReadFrom(reader) as JObject;
                }
            }
            catch (JsonException e)
            {
                parseError = e;
            }

            if (status >= 200 && status < 300)
            {
                return json ?? throw Unexpected("The answer is not a JSON object.", status, parseError);
            }

            if (status >= 300 && status < 400)
            {
                throw Unexpected("The server redirects to another address.", status);
            }

            string message = json?.Text("message") ?? "HTTP " + status;
            throw new OpenProjectException(KindOf(status), message, status, json == null ? null : DetailsOf(json));
        }

        private static OpenProjectErrorKind KindOf(int status)
        {
            switch (status)
            {
                case 401: return OpenProjectErrorKind.Authentication;
                case 403: return OpenProjectErrorKind.Permission;
                case 404: return OpenProjectErrorKind.NotFound;
                case 409: return OpenProjectErrorKind.Conflict;
                case 422: return OpenProjectErrorKind.Validation;
                default: return OpenProjectErrorKind.Server;
            }
        }

        private static IReadOnlyList<ErrorDetail> DetailsOf(JObject error)
        {
            IEnumerable<JObject> errors = error.SelectToken("_embedded.errors") is JArray several
                ? several.OfType<JObject>()
                : new[] { error };
            return errors.Select(HalExtensions.ToErrorDetail).ToList();
        }
    }
}
