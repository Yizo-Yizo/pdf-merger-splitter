using System.Net.Http.Headers;
using System.Text;
using Microsoft.Identity.Client;
using PDFMergerSplitter.Models;
using Newtonsoft.Json;
namespace PDFMergerSplitter.Helpers
{
    public class MicrosoftGraphHelper
    {
        private static string ClientTenantId => Environment.GetEnvironmentVariable("GRAPH_CLIENT_TENANT_ID") ?? throw new InvalidOperationException("Environment variable GRAPH_CLIENT_TENANT_ID is not set.");
        private static string ClientId => Environment.GetEnvironmentVariable("GRAPH_CLIENT_ID") ?? throw new InvalidOperationException("Environment variable GRAPH_CLIENT_ID is not set.");
        private static string ClientSecret => Environment.GetEnvironmentVariable("GRAPH_CLIENT_SECRET") ?? throw new InvalidOperationException("Environment variable GRAPH_CLIENT_SECRET is not set.");
        private static string SharePointClientSiteId => Environment.GetEnvironmentVariable("GRAPH_SHAREPOINT_SITE_ID") ?? throw new InvalidOperationException("Environment variable GRAPH_SHAREPOINT_SITE_ID is not set.");

        private readonly ILogger<MicrosoftGraphHelper> _logger;
        private readonly HttpClient _httpClient;

        public MicrosoftGraphHelper(HttpClient httpClient, ILogger<MicrosoftGraphHelper> logger)
        {
            _httpClient = httpClient;
            _logger = logger;
        }

        private async Task<string> GetGraphAccessTokenAsync()
        {
            //Console.WriteLine($"panthTenantId:\n{panthTenantId}\n\npanthId:\n{panthId}\n\npanthSecret:\n{panthSecret}");
            return await GetAccessTokenAsync(ClientTenantId, ClientId, ClientSecret);
        }

        public async Task<GraphSubscriptionResponse> CreateSubscriptionAsync(GraphSubscriptionRequest subscriptionRequest)
        {
            var accessToken = await GetGraphAccessTokenAsync();
            string jsonPayload = JsonConvert.SerializeObject(subscriptionRequest);
            using (var requestMessage = new HttpRequestMessage(HttpMethod.Post, "https://graph.microsoft.com/v1.0/subscriptions"))
            {
                requestMessage.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
                requestMessage.Content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");

                var response = await _httpClient.SendAsync(requestMessage);

                if (!response.IsSuccessStatusCode)
                {
                    var errorContent = await response.Content.ReadAsStringAsync();
                    throw new Exception($"Failed to create subscription. Status: {response.StatusCode}, Details: {errorContent}");
                }
                string responseString = await response.Content.ReadAsStringAsync();
                return JsonConvert.DeserializeObject<GraphSubscriptionResponse>(responseString) ?? new GraphSubscriptionResponse();
            }
        }

        public async Task<GraphSubscriptionResponse> RenewSubscriptionAsync(string subscriptionId, DateTime newExpirationDateTime)
        {
            var accessToken = await GetGraphAccessTokenAsync();
            // FIX: Format the date to a string first
            var patchDoc = new { expirationDateTime = newExpirationDateTime.ToString("o") };
            string jsonPayload = JsonConvert.SerializeObject(patchDoc);

            using (var requestMessage = new HttpRequestMessage(new HttpMethod("PATCH"), $"https://graph.microsoft.com/v1.0/subscriptions/{subscriptionId}"))
            {
                requestMessage.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
                requestMessage.Content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");

                var response = await _httpClient.SendAsync(requestMessage);
                if (!response.IsSuccessStatusCode)
                {
                    var errorContent = await response.Content.ReadAsStringAsync();
                    throw new Exception($"Failed to renew subscription {subscriptionId}. Status: {response.StatusCode}, Details: {errorContent}");
                }
                string responseString = await response.Content.ReadAsStringAsync();
                return JsonConvert.DeserializeObject<GraphSubscriptionResponse>(responseString) ?? new GraphSubscriptionResponse();
            }
        }

        public async Task<List<GraphSubscriptionResponse>> ListSubscriptionsAsync()
        {
            var accessToken = await GetGraphAccessTokenAsync();
            HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, "https://graph.microsoft.com/v1.0/subscriptions");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            _logger.LogInformation("Attempting to list subscriptions from Microsoft Graph.");

            HttpResponseMessage? response = null;
            try
            {
                response = await _httpClient.SendAsync(request); // Use SendAsync with HttpRequestMessage

                _logger.LogInformation("ListSubscriptions response status code: {StatusCode}", response.StatusCode);
                response.EnsureSuccessStatusCode(); // Throw if cannot list

                // Read content as string first. This is a common way to avoid stream issues.
                string jsonString = await response.Content.ReadAsStringAsync();
                _logger.LogDebug("Raw JSON response from ListSubscriptions: {JsonString}", jsonString);

                if (string.IsNullOrEmpty(jsonString))
                {
                    _logger.LogWarning("ListSubscriptionsAsync received an empty or null JSON string.");
                    return new List<GraphSubscriptionResponse>();
                }

                // Deserialize the string content using System.Text.Json
                var listResponse = JsonConvert.DeserializeObject<GraphListSubscriptionResponse>(jsonString);

                return listResponse?.Value ?? new List<GraphSubscriptionResponse>();
            }
            catch (HttpRequestException httpEx)
            {
                _logger.LogError(httpEx, "HttpRequestException in ListSubscriptionsAsync. URI: {RequestUri}, Status: {StatusCode}", request.RequestUri, response?.StatusCode);
                if (response?.Content != null)
                {
                    try
                    {
                        string errorBody = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                        _logger.LogError("Error body from Graph: {ErrorBody}", errorBody);
                    }
                    catch (ObjectDisposedException odEx)
                    {
                        _logger.LogError(odEx, "Failed to read error body because the stream was already disposed.");
                    }
                }
                throw; // Re-throw the original exception to allow higher levels to see it
            }
            catch (System.Text.Json.JsonException jsonEx)
            {
                _logger.LogError(jsonEx, "JsonException in ListSubscriptionsAsync. Failed to deserialize Graph response.");
                // Optionally log the string that failed to deserialize if it wasn't logged above or was too large for debug.
                throw;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Unexpected exception in ListSubscriptionsAsync.");
                throw;
            }
            finally
            {
                response?.Dispose(); // Ensure HttpResponseMessage is disposed
            }
        }

        public async Task<(List<DriveItem> ChangedItems, string? NextDeltaLink)> GetDriveRootChangesUsingDeltaAsync(
            string siteId,
            string driveId,
            string? storedDeltaLink = null)
        {
            var accessToken = await GetGraphAccessTokenAsync();
            // No need to set DefaultRequestHeaders.Authorization if setting it per HttpRequestMessage

            string requestUrl;
            if (!string.IsNullOrEmpty(storedDeltaLink))
            {
                requestUrl = storedDeltaLink;
                _logger.LogInformation("Getting drive root changes using stored deltaLink: {DeltaLink}", storedDeltaLink);
            }
            else
            {
                requestUrl = $"https://graph.microsoft.com/v1.0/drives/{driveId}/root/delta";
                _logger.LogInformation("Getting initial drive root changes for drive: {DriveId}", driveId);
            }

            var changedItems = new List<Models.DriveItem>();
            string? nextDeltaLinkToStore = (string?)null;
            bool keepPaging = true; // Control variable for the loop

            try
            {
                while (keepPaging) // Changed from do-while to while
                {
                    // Create a NEW HttpRequestMessage for each request in the loop
                    using (var requestMessage = new HttpRequestMessage(HttpMethod.Get, requestUrl))
                    {
                        requestMessage.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

                        _logger.LogInformation("Sending delta query to URL: {RequestUrl}", requestUrl);
                        var response = await _httpClient.SendAsync(requestMessage); // Send the new requestMessage
                        _logger.LogInformation("Drive Root Delta query response status: {StatusCode} for URL: {RequestUrl}", response.StatusCode, requestUrl);
                        response.EnsureSuccessStatusCode();

                        string jsonString = await response.Content.ReadAsStringAsync();
                        _logger.LogDebug("Raw JSON from Drive Root delta query: {JsonString}", jsonString);

                        // Assuming your FDGAPI.Models.DriveItem and GraphDeltaResponse use Newtonsoft.Json
                        var deltaResponse = JsonConvert.DeserializeObject<GraphDeltaResponse<DriveItem>>(jsonString);

                        if (deltaResponse == null)
                        {
                            _logger.LogError("Failed to deserialize delta response for URL: {RequestUrl}", requestUrl);
                            keepPaging = false; // Stop processing if deserialization fails
                            continue; // Skip to next iteration of while loop (though keepPaging=false will stop it)
                        }

                        if (deltaResponse.Value != null) // Now deltaResponse is guaranteed not null
                        {
                            changedItems.AddRange(deltaResponse.Value);
                        }

                        if (!string.IsNullOrEmpty(deltaResponse.OdataNextLink))
                        {
                            requestUrl = deltaResponse.OdataNextLink;
                            _logger.LogInformation("Following OdataNextLink for Drive Root delta: {NextLink}", requestUrl);
                            keepPaging = true;
                        }
                        else
                        {
                            if (!string.IsNullOrEmpty(deltaResponse.OdataDeltaLink))
                            {
                                nextDeltaLinkToStore = deltaResponse.OdataDeltaLink;
                                _logger.LogInformation(">>>>>> Received OdataDeltaLink to store: {DeltaLink}", nextDeltaLinkToStore);
                            }
                            else
                            {
                                _logger.LogWarning("Drive Root Delta response did not contain OdataNextLink or OdataDeltaLink for this page. Content: {JsonString}", jsonString);
                            }
                            keepPaging = false;
                        }
                    } // HttpRequestMessage is disposed here
                }

                return (changedItems, nextDeltaLinkToStore);
            }
            catch (Exception ex)
            {
                // Log the requestUrl that failed if an exception occurs *before* or *during* the SendAsync
                _logger.LogError(ex, "Exception in GetDriveRootChangesUsingDeltaAsync for URL: {RequestUrl}", requestUrl);
                throw;
            }
        }

        public async Task DeleteSubscriptionAsync(string subscriptionId)
        {
            var accessToken = await GetGraphAccessTokenAsync();
            _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            var response = await _httpClient.DeleteAsync($"https://graph.microsoft.com/v1.0/subscriptions/{subscriptionId}");
            if (!response.IsSuccessStatusCode && response.StatusCode != System.Net.HttpStatusCode.NotFound) // Ignore if not found
            {
                var errorContent = await response.Content.ReadAsStringAsync();
                // Log error but don't necessarily throw if just cleaning up
                Console.WriteLine($"Failed to delete subscription {subscriptionId}. Status: {response.StatusCode}, Details: {errorContent}");
            }
        }

        // -- Get File Content by Folder Path
        public async Task<Stream> GetFileStreamByRelativePathAsync(string siteId, string driveId, string relativeFilePath)
        {
            var accessToken = await GetGraphAccessTokenAsync(); // Uses "panth" credentials

            // Graph API expects paths to not have a leading slash if after "root:"
            // and special characters should be URL encoded for the path segment.
            // Example: "Folder A/My File.pdf" becomes "Folder%20A/My%20File.pdf"
            // Path.Combine can produce backslashes on Windows, ensure they are forward slashes.
            var graphPath = relativeFilePath.Replace("\\", "/").TrimStart('/');
            // Uri.EscapeDataString encodes slashes, which we don't want for path segments.
            // A more manual approach or a library function for path segment encoding is better.
            // For simple paths without problematic characters beyond spaces, direct use might work,
            // but proper segment-by-segment encoding is more robust.
            // For now, let's assume simple paths or rely on Graph being somewhat lenient with basic character sets.
            // A common way is to split by '/' and encode each part, then join.
            var pathSegments = graphPath.Split('/');
            var encodedPathSegments = pathSegments.Select(s => Uri.EscapeDataString(s));
            var encodedGraphPath = string.Join("/", encodedPathSegments);

            var requestUrl = $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/root:/{encodedGraphPath}:/content";

            using (var requestMessage = new HttpRequestMessage(HttpMethod.Get, requestUrl))
            {
                requestMessage.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
                _logger.LogInformation("Attempting to download file by path: {RequestUrl}", requestUrl);
                var response = await _httpClient.SendAsync(requestMessage);

                if (!response.IsSuccessStatusCode)
                {
                    var errorContent = await response.Content.ReadAsStringAsync();
                    _logger.LogError("Failed to download file by path '{RelativeFilePath}'. Status: {StatusCode}, Details: {ErrorContent}", relativeFilePath, response.StatusCode, errorContent);
                    throw new Exception($"Failed to download file by path '{relativeFilePath}'. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}, Details: {errorContent}");
                }
                return await response.Content.ReadAsStreamAsync() ?? Stream.Null;
            }
        }
        // --- Get File Content by Item ID ---
        public async Task<Stream> GetFileStreamByIdAsync(string siteId, string driveId, string itemId)
        {
            var accessToken = await GetAccessTokenAsync(ClientTenantId, ClientId, ClientSecret);
            _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            // Correct Graph API endpoint to get item content by ID
            var requestUrl = $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/items/{itemId}/content";

            var response = await _httpClient.GetAsync(requestUrl);

            if (!response.IsSuccessStatusCode)
            {
                var errorContent = await response.Content.ReadAsStringAsync();
                throw new Exception($"Failed to download file content. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}, Details: {errorContent}");
            }
            return await response.Content.ReadAsStreamAsync() ?? Stream.Null;
        }

        // --- Get File Metadata (like name) by Item ID ---
        public async Task<DriveItem> GetFileMetadataByIdAsync(string siteId, string driveId, string itemId) // Using your DriveItem model
        {
            var accessToken = await GetAccessTokenAsync(ClientTenantId, ClientId, ClientSecret);
            _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            // Correct Graph API endpoint to get item metadata
            var requestUrl = $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/items/{itemId}";

            var response = await _httpClient.GetAsync(requestUrl);

            if (!response.IsSuccessStatusCode)
            {
                var errorContent = await response.Content.ReadAsStringAsync();
                throw new Exception($"Failed to get file metadata. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}, Details: {errorContent}");
            }
            var jsonResponse = await response.Content.ReadAsStringAsync();
            return JsonConvert.DeserializeObject<DriveItem>(jsonResponse) ?? new DriveItem(); // Deserialize to your DriveItem model
        }


        // --- Upload Stream to a specific path ---
        // This method will handle creating an upload session and uploading the stream
        public async Task<DriveItem> UploadStreamToSharePointAsync(
            Stream fileStream,
            string destinationFolderPath, // e.g., "Monkeytoe/To"
            string destinationFileName,   // e.g., "page_1.pdf"
            string siteId,
            string driveId)
        {
            var accessToken = await GetAccessTokenAsync(ClientTenantId, ClientId, ClientSecret);
            _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            // Ensure stream is at the beginning
            if (fileStream.CanSeek)
            {
                fileStream.Seek(0, SeekOrigin.Begin);
            }

            // 1. Create Upload Session
            var fullRemotePath = $"{destinationFolderPath}/{destinationFileName}".Replace("//", "/"); // Basic path join
            var uploadSession = await CreateUploadSessionInternalAsync(fullRemotePath, siteId, driveId, accessToken);

            // 2. Upload File
            // For iTextSharp, the streams are often MemoryStreams which have a Length
            // If it's a non-seekable stream from another source, you might need to buffer it first
            // or use chunked uploading if the Graph helper supports it more granularly.
            // For simplicity here, assuming fileStream has a known length (e.g., MemoryStream).
            if (!fileStream.CanSeek)
            {
                // If the stream is not seekable (e.g., direct from HTTP response without buffering),
                // you might need to copy it to a MemoryStream first to get its length
                // or implement chunked uploading properly.
                // For PDF pages, they are usually small enough to load into a MemoryStream.
                var ms = new MemoryStream();
                await fileStream.CopyToAsync(ms);
                ms.Seek(0, SeekOrigin.Begin);
                fileStream.Dispose(); // Dispose original if no longer needed
                fileStream = ms;
            }


            var streamContent = new StreamContent(fileStream);
            streamContent.Headers.ContentLength = fileStream.Length;
            streamContent.Headers.ContentRange = new ContentRangeHeaderValue(0, fileStream.Length - 1, fileStream.Length);
            // Graph often infers content type, but can be explicit if needed:
            // streamContent.Headers.ContentType = new MediaTypeHeaderValue("application/pdf");


            var response = await _httpClient.PutAsync(uploadSession.UploadUrl, streamContent);

            if (!response.IsSuccessStatusCode)
            {
                var errorContent = await response.Content.ReadAsStringAsync();
                fileStream.Dispose(); // ensure stream is disposed on failure
                throw new Exception($"Failed to upload file chunk. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}, Details: {errorContent}");
            }
            // fileStream will be disposed by StreamContent, or you can dispose it here if you manage it explicitly.
            // However, if it was passed in, the caller might be responsible. For MemoryStreams created within, dispose here.

            return JsonConvert.DeserializeObject<DriveItem>(await response.Content.ReadAsStringAsync()) ?? new DriveItem();
        }

        // Internal helper for creating upload session, takes accessToken
        private async Task<UploadSession> CreateUploadSessionInternalAsync(string itemPath, string siteId, string driveId, string accessToken)
        {
            // If _httpClient already has default auth header, it's fine.
            // Otherwise, create a new HttpRequestMessage to set it per-request.
            // _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken); // Or set per request

            var requestBody = new Dictionary<string, object>
            {
                ["item"] = new Dictionary<string, string>
                {
                    ["@microsoft.graph.conflictBehavior"] = "rename" // or "replace" or "fail"
                }
            };

            // Path needs to be relative to the drive root
            var requestUrl = $"https://graph.microsoft.com/v1.0/sites/{siteId}/drives/{driveId}/root:/{itemPath}:/createUploadSession";
            var jsonContent = JsonConvert.SerializeObject(requestBody);

            var requestMessage = new HttpRequestMessage(HttpMethod.Post, requestUrl)
            {
                Content = new StringContent(jsonContent, Encoding.UTF8, "application/json")
            };
            requestMessage.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);


            var response = await _httpClient.SendAsync(requestMessage);

            if (!response.IsSuccessStatusCode)
            {
                var errorContent = await response.Content.ReadAsStringAsync();
                throw new Exception($"Failed to create upload session for '{itemPath}'. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}, Details: {errorContent}");
            }

            return JsonConvert.DeserializeObject<Models.UploadSession>(await response.Content.ReadAsStringAsync()) ?? new Models.UploadSession();
        }


        // Creating a docx in SharePoint using Microsoft Graph API
        public async Task<DriveItem> CreateDocumentAsync(string filePath, object data)
        {
            var accessToken = await GetAccessTokenAsync(ClientTenantId, ClientId, ClientSecret);
            _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

            // Convert data to string content
            var content = JsonConvert.SerializeObject(data);
            var stream = GenerateStreamFromString(content);
            var streamContent = new StreamContent(stream);

            // Set the Content-Type header
            streamContent.Headers.ContentType = new MediaTypeHeaderValue("application/json");

            // Get upload session
            var uploadSession = await CreateUploadSession(filePath, SharePointClientSiteId);

            // Upload file
            return await UploadFileDoc(uploadSession, streamContent) ?? new DriveItem();
        }

        private async Task<UploadSession> CreateUploadSession(string filePath, string siteId)
        {

            var requestBody = new Dictionary<string, object>
            {
                ["item"] = new Dictionary<string, string>
                {
                    ["@microsoft.graph.conflictBehavior"] = "rename"
                }
            };

            var requestUrl = $"https://graph.microsoft.com/v1.0/sites/{siteId}/drive/root:/{filePath}:/createUploadSession";
            var jsonContent = JsonConvert.SerializeObject(requestBody);


            var response = await _httpClient.PostAsync(
                requestUrl,
                new StringContent(jsonContent, Encoding.UTF8, "application/json")
            );

            if (!response.IsSuccessStatusCode)
            {
                var errorContent = await response.Content.ReadAsStringAsync();

                throw new Exception($"Failed to create upload session. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}");
            }

            return JsonConvert.DeserializeObject<UploadSession>(await response.Content.ReadAsStringAsync()) ?? new UploadSession();
        }

        private async Task<DriveItem> UploadFileDoc(UploadSession uploadSession, StreamContent content)
        {

            // Ensure the stream is at the beginning
            content.Headers.ContentLength = content.Headers.ContentLength ?? 0;

            // Set the Content-Range header
            var fileSize = content.Headers.ContentLength.Value;
            content.Headers.ContentRange = new ContentRangeHeaderValue(0, fileSize - 1, fileSize);

            // Set the Content-Type header
            content.Headers.ContentType = new MediaTypeHeaderValue("application/json");


            // Send the request
            var response = await _httpClient.PutAsync(uploadSession.UploadUrl, content);

            if (!response.IsSuccessStatusCode)
            {
                throw new Exception($"Failed to upload file. Status: {response.StatusCode}, Reason: {response.ReasonPhrase}");
            }

            return JsonConvert.DeserializeObject<DriveItem>(await response.Content.ReadAsStringAsync()) ?? new DriveItem();
        }

        private Stream GenerateStreamFromString(string s)
        {

            var stream = new MemoryStream();
            var writer = new StreamWriter(stream);
            writer.Write(s);
            writer.Flush();
            stream.Position = 0;

            return stream;
        }

        private static async Task<string> GetAccessTokenAsync(string tenantId, string id, string secret)
        {
            var authority = $"https://login.microsoftonline.com/{tenantId}/v2.0";
            var scopes = new[] { "https://graph.microsoft.com/.default" };

            var app = ConfidentialClientApplicationBuilder.Create(id)
                .WithClientSecret(secret)
                .WithAuthority(new Uri(authority))
                .Build();

            var result = await app.AcquireTokenForClient(scopes).ExecuteAsync();

            return result.AccessToken;
        }
    }
}
