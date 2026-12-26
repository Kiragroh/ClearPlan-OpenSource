using System;
using System.IO;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace ClearPlan.Core.Integration
{
    /// <summary>
    /// One prepared PDF for the ARIA Web Services (ARIA Oncology Services Gateway) InsertDocument call.
    /// The caller creates the PDF from the same patient and rechecks the active context before sending.
    /// </summary>
    public sealed class AriaWebServiceDocument
    {
        private readonly byte[] pdfBytes;

        public AriaWebServiceDocument(string patientId, string activePlanKey, string activePlanName, string interactiveUserId,
            string userDomain, string documentType, byte[] pdfBytes, string title, DateTimeOffset createdUtc, DateTimeOffset documentDateUtc)
        {
            AriaReportUploadRequest.ValidateText(patientId, 256, "The report patient identity is invalid.", false);
            AriaReportUploadRequest.ValidateText(activePlanKey, 512, "The active plan binding is invalid.", false);
            AriaReportUploadRequest.ValidateText(activePlanName, 252, "The active plan name is missing or invalid for ARIA TemplateName.", false);
            AriaReportUploadRequest.ValidateText(interactiveUserId, 256, "The interactive ESAPI user identity is missing or invalid.", false);
            AriaReportUploadRequest.ValidateText(documentType, 256, "The document type is missing or invalid.", false);
            if (createdUtc == default(DateTimeOffset) || documentDateUtc == default(DateTimeOffset) || documentDateUtc > createdUtc)
                throw new ArgumentException("The ARIA document date must be valid and no later than report creation.");
            this.pdfBytes = AriaReportUploadRequest.CopyPdf(pdfBytes);
            PatientId = patientId;
            ActivePlanKey = activePlanKey;
            TemplateName = "PQM_" + activePlanName;
            // A domain is added only when the site configured one; an existing domain is never replaced.
            UserId = interactiveUserId.Contains("\\") || string.IsNullOrEmpty(userDomain) ? interactiveUserId : userDomain + "\\" + interactiveUserId;
            DocumentType = documentType;
            Title = AriaReportUploadRequest.NormalizeTitle(title);
            CreatedUtc = createdUtc.ToUniversalTime();
            DocumentDateUtc = documentDateUtc.ToUniversalTime();
            using (var sha = SHA256.Create())
                PdfSha256 = BitConverter.ToString(sha.ComputeHash(this.pdfBytes)).Replace("-", "").ToLowerInvariant();
        }

        public string PatientId { get; private set; }
        public string ActivePlanKey { get; private set; }
        public string TemplateName { get; private set; }
        public string UserId { get; private set; }
        public string DocumentType { get; private set; }
        /// <summary>Local file name. InsertDocument has no field for it.</summary>
        public string Title { get; private set; }
        public DateTimeOffset CreatedUtc { get; private set; }
        public DateTimeOffset DocumentDateUtc { get; private set; }
        public string PdfSha256 { get; private set; }

        /// <summary>Creates the InsertDocumentRequest. The type member must stay first for the WCF JSON serializer.</summary>
        public JObject BuildPayload(bool localTimeAsUtc)
        {
            DateTimeOffset date = DocumentDateUtc;
            // Some ARIA installations display the transmitted UTC value unchanged; the site can compensate explicitly.
            if (localTimeAsUtc) date = date + TimeZoneInfo.Local.GetUtcOffset(date.UtcDateTime);
            string stamp = "/Date(" + date.ToUnixTimeMilliseconds().ToString(System.Globalization.CultureInfo.InvariantCulture) + ")/";
            Func<JObject> user = () => new JObject { ["SingleUserId"] = UserId };
            return new JObject
            {
                ["__type"] = "InsertDocumentRequest:http://services.varian.com/Patient/Documents",
                ["PatientId"] = new JObject { ["ID1"] = PatientId },
                ["DateOfService"] = stamp,
                ["DateEntered"] = stamp,
                ["BinaryContent"] = Convert.ToBase64String(pdfBytes),
                ["FileFormat"] = 10, // PDF in the Varian FileFormat enumeration
                ["AuthoredByUser"] = user(),
                ["SupervisedByUser"] = user(),
                ["EnteredByUser"] = user(),
                ["TemplateName"] = TemplateName,
                ["DocumentType"] = new JObject { ["DocumentTypeDescription"] = DocumentType }
            };
        }
    }

    /// <summary>Uses a caller-owned HttpClient with redirects disabled; sends once and never retries.</summary>
    public sealed class AriaWebServiceClient
    {
        private const int MaximumResponseBytes = 1024 * 1024;
        private readonly HttpClient http;
        private readonly Uri endpoint;
        private readonly Func<CancellationToken, Task<string>> apiKeyProvider;
        private readonly int timeoutSeconds;
        private readonly bool localTimeAsUtc;

        public AriaWebServiceClient(HttpClient http, Uri endpoint, Func<CancellationToken, Task<string>> apiKeyProvider,
            int requestTimeoutSeconds = 45, bool localTimeAsUtc = false)
        {
            if (http == null || apiKeyProvider == null || endpoint == null || !endpoint.IsAbsoluteUri || endpoint.Scheme != Uri.UriSchemeHttps ||
                endpoint.UserInfo.Length != 0 || endpoint.Query.Length != 0 || endpoint.Fragment.Length != 0 || endpoint.AbsolutePath == "/" ||
                requestTimeoutSeconds < 5 || requestTimeoutSeconds > 120)
                throw new ArgumentException("The ARIA Web Services connection configuration is invalid.");
            this.http = http; this.endpoint = endpoint; this.apiKeyProvider = apiKeyProvider;
            timeoutSeconds = requestTimeoutSeconds; this.localTimeAsUtc = localTimeAsUtc;
        }

        public async Task<AriaUploadResult> UploadAsync(AriaWebServiceDocument document, CancellationToken cancellation)
        {
            bool submitted = false;
            int? status = null;
            using (var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation))
            {
                timeout.CancelAfter(TimeSpan.FromSeconds(timeoutSeconds));
                try
                {
                    timeout.Token.ThrowIfCancellationRequested();
                    if (document == null) return Result(AriaUploadState.Rejected, "The document was not submitted. No report was prepared.", null, "preparing");
                    string key = await AriaFhirClient.AwaitBounded(apiKeyProvider(timeout.Token), timeout.Token).ConfigureAwait(false);
                    using (var message = new HttpRequestMessage(HttpMethod.Post, endpoint))
                    {
                        message.Content = new StringContent(document.BuildPayload(localTimeAsUtc).ToString(Formatting.None), Encoding.UTF8, "application/json");
                        if (string.IsNullOrWhiteSpace(key) || !message.Headers.TryAddWithoutValidation("ApiKey", key))
                            throw new InvalidOperationException();
                        timeout.Token.ThrowIfCancellationRequested();
                        // From this point onward, a transport failure cannot establish whether ARIA stored the document.
                        submitted = true;
                        using (var response = await AriaFhirClient.AwaitBounded(http.SendAsync(message, HttpCompletionOption.ResponseHeadersRead, timeout.Token), timeout.Token).ConfigureAwait(false))
                        {
                            status = (int)response.StatusCode;
                            if (status == 401 || status == 403)
                                return Result(AriaUploadState.Rejected, "ARIA refused access. Check the API key and the ARIA rights of the Windows account. [HTTP " + status + "]", status, "authorization");
                            string body = await ReadBody(response.Content, timeout.Token).ConfigureAwait(false);
                            // Raw service text is never displayed or logged. A Gateway error means the request was not carried out.
                            if (body.IndexOf("GatewayError", StringComparison.Ordinal) >= 0)
                                return Result(AriaUploadState.Rejected, "ARIA rejected the document (GatewayError). Check patient ID, document type, user and API key. [HTTP " + status + "]", status, "gateway-error");
                            if (status >= 400 && status < 500 && status != 408)
                                return Result(AriaUploadState.Rejected, "ARIA rejected the document. No automatic retry was performed. [HTTP " + status + "]", status, "server-rejection");
                            if (status != 200)
                                return Result(AriaUploadState.Uncertain, "ARIA storage is unconfirmed. Check the patient's documents before sending again.", status, "response-status");
                            if (!IsServiceAnswer(body))
                                return Result(AriaUploadState.Uncertain, "ARIA returned an unexpected answer. Check the patient's documents before sending again.", status, "response-body");
                            return Result(AriaUploadState.Sent, "ARIA accepted the document. It was not read back; check it in the patient's documents.", status, "accepted");
                        }
                    }
                }
                catch (Exception)
                {
                    return submitted
                        ? Result(AriaUploadState.Uncertain, "ARIA storage is unconfirmed. Check the patient's documents before sending again.", status, "sending")
                        : Result(AriaUploadState.Rejected, "The document was not submitted. Check configuration and API key.", null, "preparing");
                }
            }
        }

        /// <summary>A JSON answer that names no error type. A login page or an empty answer is not an acceptance.</summary>
        private static bool IsServiceAnswer(string body)
        {
            if (string.IsNullOrWhiteSpace(body) || Regex.IsMatch(body, "\"__type\"\\s*:\\s*\"[A-Za-z]*(Error|Fault)\\b")) return false;
            try { return JToken.Parse(body).Type != JTokenType.Null; }
            catch (JsonException) { return false; }
        }

        private static async Task<string> ReadBody(HttpContent content, CancellationToken cancellation)
        {
            if (content == null) return "";
            using (var stream = await AriaFhirClient.AwaitBounded(content.ReadAsStreamAsync(), cancellation).ConfigureAwait(false))
            using (var memory = new MemoryStream())
            {
                var buffer = new byte[8192]; int count;
                while ((count = await AriaFhirClient.AwaitBounded(stream.ReadAsync(buffer, 0, buffer.Length, cancellation), cancellation).ConfigureAwait(false)) > 0)
                {
                    if (memory.Length + count > MaximumResponseBytes) throw new InvalidDataException();
                    memory.Write(buffer, 0, count);
                }
                return Encoding.UTF8.GetString(memory.ToArray()).TrimStart('\uFEFF');
            }
        }

        private static AriaUploadResult Result(AriaUploadState state, string message, int? status, string stage)
        { return new AriaUploadResult { State = state, Message = message, HttpStatusCode = status, ProcessingStageCode = stage }; }
    }
}
