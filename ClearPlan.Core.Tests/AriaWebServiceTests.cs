using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using ClearPlan.Core.Integration;
using Newtonsoft.Json.Linq;

namespace ClearPlan.Core.Tests
{
    internal static class AriaWebServiceTests
    {
        private const string Url = "https://example.invalid:55051/Gateway/service.svc/interop/rest/Process";
        private static readonly DateTimeOffset Created = new DateTimeOffset(2026, 7, 1, 10, 0, 0, TimeSpan.Zero);
        private static readonly byte[] Pdf = Encoding.ASCII.GetBytes("%PDF-synthetic-only");

        public static void Configuration()
        {
            var config = AriaUploadConfiguration.Parse(Valid().ToString());
            TestAssert.True(config.Enabled && config.UsesWebService && config.GatewayWindowsAuthentication);
            TestAssert.False(AriaUploadConfiguration.Parse("{\"Enabled\":false}").UsesWebService, "Existing configurations keep the FHIR route.");
            foreach (var change in new Action<JObject>[] {
                j => j["Route"] = "Gateway", j => j["Route"] = null, j => j["GatewayUrl"] = "", j => j["GatewayUrl"] = "http://example.invalid/Gateway",
                j => j["GatewayUrl"] = "https://example.invalid/", j => j["GatewayUrl"] = Url + "?ApiKey=x", j => j["DocumentTypeDisplay"] = "",
                j => j["GatewayUserDomain"] = "A\\B", j => j["GatewayCertificateSha256"] = "*", j => j["ApiKey"] = "SYNTHETIC_KEY" })
            {
                var json = Valid(); change(json);
                TestAssert.Throws<FormatException>(() => AriaUploadConfiguration.Parse(json.ToString()));
            }
            var example = AriaUploadConfiguration.Parse(File.ReadAllText(Path.Combine("ClearPlan.Script", "Distribution", "AriaUpload.WebService.example.json")));
            TestAssert.True(!example.Enabled && example.UsesWebService && string.IsNullOrEmpty(example.GatewayUrl));
        }

        public static void Payload()
        {
            var document = Document();
            var payload = document.BuildPayload(false);
            TestAssert.Equal("__type", payload.Properties().First().Name, "The WCF serializer requires the type member first.");
            TestAssert.Equal("InsertDocumentRequest:http://services.varian.com/Patient/Documents", (string)payload["__type"]);
            TestAssert.Equal("SYNTHETIC", (string)payload["PatientId"]["ID1"]);
            TestAssert.Equal("/Date(" + Created.ToUnixTimeMilliseconds() + ")/", (string)payload["DateOfService"]);
            TestAssert.Equal((string)payload["DateOfService"], (string)payload["DateEntered"]);
            TestAssert.True(Pdf.SequenceEqual(Convert.FromBase64String((string)payload["BinaryContent"])));
            TestAssert.Equal(10, (int)payload["FileFormat"]);
            foreach (string role in new[] { "AuthoredByUser", "SupervisedByUser", "EnteredByUser" })
                TestAssert.Equal("DOMAIN\\physicist", (string)payload[role]["SingleUserId"]);
            TestAssert.Equal("PQM_Synthetic plan", (string)payload["TemplateName"]);
            TestAssert.Equal("Plan report", (string)payload["DocumentType"]["DocumentTypeDescription"]);
            long shift = (long)TimeZoneInfo.Local.GetUtcOffset(Created.UtcDateTime).TotalMilliseconds;
            TestAssert.Equal("/Date(" + (Created.ToUnixTimeMilliseconds() + shift) + ")/", (string)document.BuildPayload(true)["DateOfService"]);
            TestAssert.Equal("DOMAIN\\physicist", Document(user: "physicist", domain: "DOMAIN").UserId);
            TestAssert.Equal("OTHER\\physicist", Document(user: "OTHER\\physicist", domain: "DOMAIN").UserId);
            TestAssert.Equal("physicist", Document(user: "physicist", domain: null).UserId);
            foreach (Action invalid in new Action[] { () => Document(patient: " "), () => Document(user: null), () => Document(type: ""),
                () => Document(pdf: Encoding.ASCII.GetBytes("no pdf")), () => Document(date: Created.AddMinutes(1)) })
                TestAssert.Throws<ArgumentException>(invalid);
        }

        public static void SendsOnce()
        {
            var handler = new Handler((r, c) => Answer(HttpStatusCode.OK, "{\"__type\":\"Success:http://services.varian.com/Foundation/SF/Gateway\"}"));
            var result = Send(handler);
            TestAssert.Equal(AriaUploadState.Sent, result.State);
            TestAssert.True(result.ResourceReference == null && result.Message.Contains("not read back"), "Acceptance must not be presented as verification.");
            TestAssert.Equal(1, handler.Count);
            TestAssert.Equal(Url, handler.Uri.AbsoluteUri);
            TestAssert.Equal("SYNTHETIC_KEY", handler.ApiKey);
            TestAssert.Equal("application/json", handler.ContentType);
            TestAssert.Equal("SYNTHETIC", (string)JObject.Parse(handler.Body)["PatientId"]["ID1"]);
        }

        public static void Failures()
        {
            var cases = new[] {
                Tuple.Create(HttpStatusCode.OK, "{\"__type\":\"GatewayError:x\",\"Message\":\"PRIVATE\"}", AriaUploadState.Rejected),
                Tuple.Create(HttpStatusCode.InternalServerError, "GatewayError PRIVATE", AriaUploadState.Rejected),
                Tuple.Create(HttpStatusCode.Unauthorized, "PRIVATE", AriaUploadState.Rejected),
                Tuple.Create(HttpStatusCode.Forbidden, "PRIVATE", AriaUploadState.Rejected),
                Tuple.Create(HttpStatusCode.BadRequest, "PRIVATE", AriaUploadState.Rejected),
                Tuple.Create(HttpStatusCode.RequestTimeout, "PRIVATE", AriaUploadState.Uncertain),
                Tuple.Create(HttpStatusCode.InternalServerError, "PRIVATE", AriaUploadState.Uncertain),
                Tuple.Create(HttpStatusCode.Redirect, "", AriaUploadState.Uncertain),
                Tuple.Create(HttpStatusCode.OK, "", AriaUploadState.Uncertain),
                Tuple.Create(HttpStatusCode.OK, "<html>PRIVATE</html>", AriaUploadState.Uncertain),
                Tuple.Create(HttpStatusCode.OK, "{\"__type\":\"ApplicationError:x\",\"Message\":\"PRIVATE\"}", AriaUploadState.Uncertain),
                Tuple.Create(HttpStatusCode.OK, new string('a', 1024 * 1024 + 1), AriaUploadState.Uncertain) };
            foreach (var item in cases)
            {
                var handler = new Handler((r, c) => Answer(item.Item1, item.Item2));
                var result = Send(handler);
                TestAssert.Equal(item.Item3, result.State, (int)item.Item1 + " " + result.ProcessingStageCode);
                TestAssert.False(result.Message.Contains("PRIVATE"));
                TestAssert.Equal(1, handler.Count, "A failed upload must never be repeated automatically.");
            }
            var broken = new Handler((r, c) => { throw new HttpRequestException("PRIVATE"); });
            TestAssert.Equal(AriaUploadState.Uncertain, Send(broken).State, "A transport failure after sending is not a rejection.");
            var unused = new Handler((r, c) => Answer(HttpStatusCode.OK, "{}"));
            TestAssert.Equal(AriaUploadState.Rejected, Send(unused, c => { throw new InvalidOperationException("PRIVATE"); }).State);
            TestAssert.Equal(AriaUploadState.Rejected, Send(unused, c => Task.FromResult("")).State);
            using (var stop = new CancellationTokenSource())
            {
                stop.Cancel();
                TestAssert.Equal(AriaUploadState.Rejected, Send(unused, null, stop.Token).State);
            }
            TestAssert.Equal(0, unused.Count);
        }

        public static void Receipts()
        {
            string directory = Path.Combine(Path.GetTempPath(), "ClearPlanAriaTest-" + Guid.NewGuid().ToString("N"));
            try
            {
                using (var journal = new AriaUploadJournal(directory, Url, "SYNTHETIC", "synthetic-plan"))
                {
                    journal.Record("Pending", Document()); journal.Record("Accepted", Document());
                    TestAssert.Throws<ArgumentException>(() => journal.Record("Verified", Document()));
                    TestAssert.Throws<ArgumentException>(() => journal.Record("Pending", Document(patient: "OTHER")));
                }
                using (var journal = new AriaUploadJournal(directory, Url, "SYNTHETIC", "synthetic-plan"))
                {
                    TestAssert.Equal("Accepted", journal.PreviousState);
                    journal.Record("Pending", Document()); journal.Record("Uncertain", Document());
                }
                TestAssert.Throws<InvalidOperationException>(() => new AriaUploadJournal(directory, Url, "SYNTHETIC", "synthetic-plan"));
                TestAssert.False(Directory.GetFiles(directory).Any(f => File.ReadAllText(f).Contains("SYNTHETIC")), "Receipts contain no patient ID.");
            }
            finally { if (Directory.Exists(directory)) Directory.Delete(directory, true); }
        }

        public static void NativeSafeguards()
        {
            string source = File.ReadAllText(Path.Combine("ClearPlan.Script", "MainView.AriaWebService.cs"));
            int confirm = source.IndexOf("MessageBoxResult.No)!=MessageBoxResult.Yes", StringComparison.Ordinal);
            int pending = source.IndexOf("Record(\"Pending\"", StringComparison.Ordinal);
            int send = source.IndexOf("UploadAsync(", StringComparison.Ordinal);
            TestAssert.True(confirm > 0 && confirm < pending && pending < send, "Confirm, record the intent, then send.");
            TestAssert.True(source.Contains("nicht zurückgelesen") && source.Contains("AriaContextIsCurrent"));
            TestAssert.False(source.Contains("Environment.UserName") || source.Contains("WindowsIdentity.GetCurrent"));
        }

        private static JObject Valid()
        { return new JObject { ["Enabled"] = true, ["Route"] = "WebService", ["GatewayUrl"] = Url, ["DocumentTypeDisplay"] = "Plan report", ["CredentialEnvironmentVariable"] = "ARIA_GATEWAY_API_KEY" }; }

        private static AriaWebServiceDocument Document(string patient = "SYNTHETIC", string user = "DOMAIN\\physicist", string domain = null,
            string type = "Plan report", byte[] pdf = null, DateTimeOffset? date = null)
        { return new AriaWebServiceDocument(patient, "synthetic-plan", "Synthetic plan", user, domain, type, pdf ?? Pdf, "Synthetic review.pdf", Created, date ?? Created); }

        private static AriaUploadResult Send(Handler handler, Func<CancellationToken, Task<string>> key = null, CancellationToken cancellation = default(CancellationToken))
        {
            using (var http = new HttpClient(handler))
                return new AriaWebServiceClient(http, new Uri(Url), key ?? (c => Task.FromResult("SYNTHETIC_KEY"))).UploadAsync(Document(), cancellation).GetAwaiter().GetResult();
        }

        private static HttpResponseMessage Answer(HttpStatusCode status, string body)
        { return new HttpResponseMessage(status) { Content = new StringContent(body, Encoding.UTF8, "application/json") }; }

        private sealed class Handler : HttpMessageHandler
        {
            private readonly Func<HttpRequestMessage, CancellationToken, HttpResponseMessage> answer;
            public int Count; public Uri Uri; public string ApiKey, ContentType, Body;
            public Handler(Func<HttpRequestMessage, CancellationToken, HttpResponseMessage> answer) { this.answer = answer; }
            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellation)
            {
                Count++; Uri = request.RequestUri; ApiKey = request.Headers.GetValues("ApiKey").Single();
                ContentType = request.Content.Headers.ContentType.MediaType; Body = await request.Content.ReadAsStringAsync().ConfigureAwait(false);
                return answer(request, cancellation);
            }
        }
    }
}
