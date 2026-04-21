using DocumentFormat.OpenXml.Drawing.Charts;
using IronPython.Runtime;
using IronPython.Runtime.Operations;
using Microsoft.AspNetCore.WebUtilities;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Polly;
using Polly.Wrap;
using PuppeteerSharp;
using SNBTransferTool.Models;
using System.Net;
using System.Net.Http.Headers;
using System.Security.Policy;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using static System.Runtime.InteropServices.JavaScript.JSType;

namespace SNBTransferTool.Utils
{

    internal class SignalsCommonHttpMethods
    {
        public static string PostContentToService(string url, Dictionary<string, string> headers, string documentJSON, string destToken)
        {

            Console.Write(HttpMethod.Post.ToString() + "\t| " + url + "\t");
            try
            {
                using (HttpClient client = new HttpClient())
                {
                    StringContent strContent = new StringContent(documentJSON);
                    strContent.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.api+json");
                    client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                    foreach (string headerName in headers.Keys)
                    {
                        strContent.Headers.Add(headerName, headers[headerName]);
                    }
                    client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                    HttpResponseMessage postDocument = client.PostAsync(url, strContent).Result;
                    Console.Write((int)postDocument.StatusCode + "\n");
                    if (postDocument.StatusCode == HttpStatusCode.OK || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Accepted)
                    {
                        return postDocument.Content.ReadAsStringAsync().Result;

                    }
                    else
                    {


                        throw new Exception(postDocument.Content.ReadAsStringAsync().Result);
                    }
                }
            }

            catch (TimeoutException timeEx)
            {

                throw timeEx;
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }
        public static string PostContentToServiceQuery(string url, Dictionary<string, string> headers, string documentJSON, string apiKey, string destToken)
        {
            using (HttpClient client = new HttpClient())
            {
                StringContent strContent = new StringContent(documentJSON);
                //StringContent strContent = new StringContent(documentJSON.Replace("'", "\""));

                if (apiKey != null)
                {
                    client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                }
                else if (destToken != null)
                {
                    client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                }
                foreach (string headerName in headers.Keys)
                {
                    switch (headerName)
                    {
                        case "content-type":
                            strContent.Headers.ContentType = new MediaTypeHeaderValue(headers[headerName]);
                            break;
                        case "accept":
                            client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers[headerName]));
                            break;
                        case "Cookie":
                            client.DefaultRequestHeaders.Add("Cookie", headers[headerName]);
                            break;
                        default:
                            strContent.Headers.Add(headerName, headers[headerName]);
                            break;
                    }
                }
                HttpResponseMessage postDocument = client.PostAsync(url, strContent).Result;
                Stream receiveStream = postDocument.Content.ReadAsStream();
                StreamReader readStream = new StreamReader(receiveStream, Encoding.UTF8);
                return readStream.ReadToEnd();
            }
        }

        public static string GetContentFromService(string url, Dictionary<string, string> headers, string authValue, string authMethod)
        {
            try
            {
                using (HttpClient client = new HttpClient())
                {

                    HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(url);
                    if (authMethod == "token")
                        webRequest.Headers.Add("Authorization", $"Bearer {authValue}");
                    else if (authMethod == "apikey")
                        webRequest.Headers.Add("x-api-key", authValue);
                    else if (authMethod == "cookie")
                        webRequest.Headers.Add("Cookie", authValue);

                    webRequest.ContentType = "application/vnd.api+json";

                    webRequest.Method = "GET";

                    foreach (string headerName in headers.Keys)
                    {
                        if (headerName.ToLower() != "content-type")
                        {
                            webRequest.Headers.Add(headerName, headers[headerName]);
                        }
                    }
                    Console.Write(HttpMethod.Get.ToString() + "\t| " + url + "\t");

                    HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse();
                    Console.Write((int)response.StatusCode + "\n");

                    string result = string.Empty;
                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {

                        using (var streamReader = new StreamReader(response.GetResponseStream()))
                        {
                            result = streamReader.ReadToEnd();
                        }

                        return result;
                    }
                    else
                    {

                        throw new Exception(result);
                    }
                }
            }
            catch (WebException ex) when (ex.Response is HttpWebResponse errorResponse)
            {
                if (errorResponse.StatusCode == HttpStatusCode.NotFound) // Special handling for 404
                {

                    return "NotFound";
                }

                else
                {
                    // Handle other HTTP errors
                    Console.WriteLine($"Error Code: {(int)errorResponse.StatusCode} - {errorResponse.StatusCode}");
                    throw ex;
                }
            }
            catch (TimeoutException timeEx)
            {
                throw timeEx;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        internal static Task<PolicyResult<HttpResponseMessage>> CloseEntity(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            string reason,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                StringContent payload = new(SignalsJSONParsing.BuildCloseEntityRequestBody(reason)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}/reviews/close", null), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static async Task<HttpResponseMessage> InReviewEntity(
                                                                         HttpClient client,
                                                                         AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                         string tenantBaseAddress,
                                                                         string bearerToken,
                                                                         string entityId,
                                                                         string reason,
                                                                         CancellationToken? cancellationToken = null)
        {
            client.DefaultRequestHeaders.Clear();
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken);

            var content = new StringContent(reason, Encoding.UTF8, "application/json");
            var requestUrl = BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/reviews/sign", null);

            var policyContext = new Context { { "OperationKey", "InReviewEntityCall" } };

            try
            {
                var response = await resilientPolicies.ExecuteAsync(
                    async (ctx, ct) => await client.PostAsync(requestUrl, content, ct),
                    policyContext,
                    cancellationToken ?? CancellationToken.None
                );

                var responseData = await response.Content.ReadAsStringAsync();
                Console.WriteLine($"Status Code: {response.StatusCode}, Response: {responseData}");

                return response;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                throw;  // Re-throwing the exception for upstream handling
            }
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetReviewEntity(HttpClient client,
                                                                                    AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                    string tenantBaseAddress,
                                                                                    string bearerToken,
                                                                                    string entityId,
                                                                                    CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" }
                };
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/reviews", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> CreateJournalEntity(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string apiKey,
                                                                            ISNBEntity entity,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetApikey(client, apiKey);
                var queryParams = new Dictionary<string, string?>
                {
                    {"data", "{\"type\": \"journal\",\"attributes\": { \"name\": \""+entity.Name+"\" } "}
                };
                StringContent payload = new(SignalsJSONParsing.BuildCreateJournalBody(entity.Name)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Entities, null), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> PutUploadFileExternalAsync(HttpClient client,
                                                                          AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                          string tenantBaseAddress,
                                                                          string bearerToken,
                                                                          string parentId,
                                                                          string fileName,
                                                                          string mediaType,
                                                                          string filePath,
                                                                          CancellationToken? cancellationToken = null)
        {
            fileName = fileName.Replace("/", " ");

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" }
                };

                byte[] bytes = File.ReadAllBytes(filePath);
                var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType =
                    new System.Net.Http.Headers.MediaTypeHeaderValue(mediaType);
                //using var payload = new ByteArrayContent(bytes);
                //payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                return client.PutAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{parentId}/attachment", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> CreateEntity(HttpClient client,
                                                                             AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                             string tenantBaseAddress,
                                                                             string bearerToken,
                                                                             ISNBEntity entity,
                                                                             ISNBEntity? entityTemplate = null,
                                                                             Dictionary<string, string>? entityFields = null,
                                                                             string pageid="",
                                                                             string index="",
                                                                             string? application = "eln",
                                                                             bool? copyLinks = true,
                                                                             bool? forceUpdate = true,
                                                                             CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>();

                if (!string.IsNullOrEmpty(application))
                    queryParams.Add("application", application);

                if (entityTemplate != null && !string.IsNullOrEmpty(entityTemplate.TargetTenantUniqueIdentifier))
                    queryParams.Add("sourceEid", entityTemplate.TargetTenantUniqueIdentifier);

                if(!string.IsNullOrEmpty(pageid))
                    queryParams.Add("pageId", pageid);
                if (!string.IsNullOrEmpty(index))
                    queryParams.Add("pageOffset", index);
                queryParams.Add("copyLinks", (copyLinks.ToString() ?? true.ToString()).ToLower());
                queryParams.Add("forceUpdate", (forceUpdate.ToString() ?? true.ToString()).ToLower());
                
                StringContent payload = new(SignalsJSONParsing.BuildCreateEntityRequestBody(entity, entityTemplate, entityFields)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsInternalEndPoints.Entities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> CreateEntityAPIKEY(HttpClient client,
                                                                          AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                          string tenantBaseAddress,
                                                                          string apikey,
                                                                          ISNBEntity entity,
                                                                          ISNBEntity? entityTemplate = null,
                                                                          Dictionary<string, string>? entityFields = null,
                                                                          string? application = "eln",
                                                                          bool? copyLinks = true,
                                                                          bool? forceUpdate = true,
                                                                          CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>();

                if (!string.IsNullOrEmpty(application))
                    queryParams.Add("application", application);

                if (entityTemplate != null && !string.IsNullOrEmpty(entityTemplate.TargetTenantUniqueIdentifier))
                    queryParams.Add("sourceEid", entityTemplate.TargetTenantUniqueIdentifier);

                queryParams.Add("copyLinks", (copyLinks.ToString() ?? true.ToString()).ToLower());
                queryParams.Add("forceUpdate", (forceUpdate.ToString() ?? true.ToString()).ToLower());
                StringContent payload = new(SignalsJSONParsing.BuildCreateEntityRequestBody(entity, entityTemplate, entityFields)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsInternalEndPoints.Entities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> CreateEntityMigrationUserAPIKEY(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string apikey,
                                                                            ISNBEntity entity,
                                                                            ISNBEntity? entityTemplate = null,
                                                                            Dictionary<string, string>? entityFields = null,
                                                                            string? application = "eln",
                                                                            bool? copyLinks = true,
                                                                            bool? forceUpdate = true,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>();

                if (!string.IsNullOrEmpty(application))
                    queryParams.Add("application", application);

                //if (entityTemplate != null && !string.IsNullOrEmpty(entityTemplate.TargetTenantUniqueIdentifier))
                //    queryParams.Add("sourceEid", entityTemplate.TargetTenantUniqueIdentifier);

                //queryParams.Add("copyLinks", (copyLinks.ToString() ?? true.ToString()).ToLower());
                queryParams.Add("force", "true");
                StringContent payload = new(SignalsJSONParsing.BuildCreateEntityRequestBody(entity, entityTemplate, entityFields)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Entities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> CreateGridMigrationUserAPIKEY(HttpClient client,
                                                                        AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                        string tenantBaseAddress,
                                                                        string apikey,
                                                                        ISNBEntity entity,
                                                                        string payload1,
                                                                        Dictionary<string, string>? entityFields = null,
                                                                        string? application = "eln",
                                                                        bool? copyLinks = true,
                                                                        bool? forceUpdate = true,
                                                                        CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>();

                if (!string.IsNullOrEmpty(application))
                    queryParams.Add("application", application);

                //if (entityTemplate != null && !string.IsNullOrEmpty(entityTemplate.TargetTenantUniqueIdentifier))
                //    queryParams.Add("sourceEid", entityTemplate.TargetTenantUniqueIdentifier);

                //queryParams.Add("copyLinks", (copyLinks.ToString() ?? true.ToString()).ToLower());
                queryParams.Add("force", "true");
                StringContent payload = new(payload1, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Entities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> CreateGridMigration(HttpClient client,
                                                                        AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                        string tenantBaseAddress,
                                                                        string token,
                                                                        ISNBEntity entity,
                                                                        string payload1,
                                                                        Dictionary<string, string>? entityFields = null,
                                                                        string? application = "eln",
                                                                        bool? copyLinks = true,
                                                                        bool? forceUpdate = true,
                                                                        CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                SetBearerToken(client, token);
                var queryParams = new Dictionary<string, string?>();

                if (!string.IsNullOrEmpty(application))
                    queryParams.Add("application", application);

                //if (entityTemplate != null && !string.IsNullOrEmpty(entityTemplate.TargetTenantUniqueIdentifier))
                //    queryParams.Add("sourceEid", entityTemplate.TargetTenantUniqueIdentifier);

                //queryParams.Add("copyLinks", (copyLinks.ToString() ?? true.ToString()).ToLower());
                queryParams.Add("force", "true");
                StringContent payload = new(payload1, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Entities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> CreateEntityByAPIKEY(HttpClient client,
                                                                    AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                    string tenantBaseAddress,
                                                                    string apikey,
                                                                    ISNBEntity entity,
                                                                    ISNBEntity? entityTemplate = null,
                                                                    Dictionary<string, string>? entityFields = null,
                                                                    string? application = "eln",
                                                                    bool? copyLinks = true,
                                                                    bool? forceUpdate = true,
                                                                    bool skipLinks = false,
                                                                    CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Add("x-api-key", apikey);

                var queryParams = new Dictionary<string, string?>();

                //if (!string.IsNullOrEmpty(application))
                //    queryParams.Add("application", application);

                //if (entityTemplate != null && !string.IsNullOrEmpty(entityTemplate.TargetTenantUniqueIdentifier))
                //    queryParams.Add("sourceEid", entityTemplate.TargetTenantUniqueIdentifier);

                //queryParams.Add("copyLinks", (copyLinks.ToString() ?? true.ToString()).ToLower());
                //queryParams.Add("forceUpdate", (forceUpdate.ToString() ?? true.ToString()).ToLower());
                queryParams.Add("force", "true");
                string _payload = SignalsJSONParsing.BuildCreateEmptyEntityRequestBody(entity, entityTemplate, entityFields)!.ToJsonString();
                _payload = Regex.Replace(_payload, @",\s*""Project""\s*:\s*""[^""]*""", "");
                _payload = Regex.Replace(_payload, @",\s*""External  Organization""\s*:\s*""[^""]*""", "");


                string pattern = @"experiment:[^\""]+";

                Match match = Regex.Match(_payload, pattern);

                if (match.Success)
                {
                    string experimentId = match.Value;

                }



                StringContent payload = new(_payload, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Entities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> CreateEntityByAPIKEY(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string targettenantBaseAddress,
                                                                            string apikey,
                                                                            string token,
                                                                            string sourceTenantBaseAddress,
                                                                            string sourceTenantBearerToken,
                                                                            ISNBEntity entity,
                                                                            ISNBEntity? entityTemplate = null,
                                                                            Dictionary<string, string>? entityFields = null,
                                                                            string? application = "eln",
                                                                            bool? copyLinks = true,
                                                                            bool? forceUpdate = true,
                                                                            bool skipLinks = false,
                                                                            bool isTemplate = false,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync(async (ct) =>
            {


                var queryParams = new Dictionary<string, string?>();

               
                queryParams.Add("force", "true");

            
                string _payload = SignalsJSONParsing.BuildCreateEmptyEntityRequestBody(entity, entityTemplate, entityFields)!.ToJsonString();
                
                 
                
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                 
                if (isTemplate)
                {
                    _payload = _payload.Replace(entity.Name, entity.Name + "_Temp");
                }
                
                //File.AppendAllLines(@"C:\temp\SignalsMigration\" + entity.Name + ".txt", new string[] { _payload });
                StringContent payload = new(_payload, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(targettenantBaseAddress, SignalsExternalEndPoints.Entities, queryParams), payload, ct).Result;
            }, cancellationToken ?? CancellationToken.None);

        }
        internal static Task<PolicyResult<HttpResponseMessage>> DeleteEntity(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>
                {
                    { "force", "true" }
                };
                return client.DeleteAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> DeleteEntityApiKey(HttpClient client,
                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                           string tenantBaseAddress,
                                                                           string apikey,
                                                                           string entityId,
                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>
                {
                    { "force", "true" }
                };
                return client.DeleteAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityAttributes(HttpClient client,
                                                                                    AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                    string tenantBaseAddress,
                                                                                    string bearerToken,
                                                                                    string entityId,
                                                                                    CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" }
                };
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetPageContents(HttpClient client,
                                                                          AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                          string tenantBaseAddress,
                                                                          string bearerToken,
                                                                          string? entityId, string? pageid,
                                                                          CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {

                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/layout/pages/{pageid}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityContents(HttpClient client,
                                                                                  AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                  string tenantBaseAddress,
                                                                                  string bearerToken,
                                                                                  string? entityId,
                                                                                  CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"order", "layout" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/children", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityContentsAPIKey(HttpClient client,
                                                                                  AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                  string tenantBaseAddress,
                                                                                  string apikey,
                                                                                  string? entityId,
                                                                                  CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"order", "layout" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/children", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityReferences(HttpClient client,
                                                                                    AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                    string tenantBaseAddress,
                                                                                    string bearerToken,
                                                                                    string? entityId,
                                                                                    CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>
                {
                    { "key", "default" },
                    { "depth", "1"}
                };
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/references", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        /*linked task container*/
        internal static Task<PolicyResult<HttpResponseMessage>> GetLinkedTaskContainerData(HttpClient client,
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string tenantBaseAddress, string bearerToken, string task_container_id, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/tasks/todo/";
            string url = $"{tenantBaseAddress}{endpoint}{task_container_id}/rows";

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                return client.GetAsync(url, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        public static Task<PolicyResult<HttpResponseMessage>> get_taskId_by_legacy_name(HttpClient client, string destinationUrl, string apiKey, string taskname,

           CancellationToken? cancellationToken, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies)
        {
            string endpoint = "/api/rest/v1.0/entities/search";

            var parameters = new Dictionary<string, string>
            {
                { "page[offset]", "0" },
                { "page[limit]", "100" },
                { "source", "SN" }
            };


            string payload = "{\"query\" : { \"$and\": [ {\"$match\": {\"field\": \"type\",\"value\": \"task\",\"mode\": \"keyword\" }},{\"$match\":{\"field\": \"task.Legacy Name\",\"in\": \"tags\",\"as\": \"text\",\"value\":\"" + taskname + "\",\"mode\":\"keyword\"}}," +
                "{\"$and\": [{\"$match\": { \"field\":\"isTemplate\",\"value\": false }}]}]},\"meta\": {\"reason\": \"Advanced Search\"}}";
            payload = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"task\",\"mode\":\"keyword\"}},{\"$or\":[{\"$simple\":{\"query\":\"C-Task-83\",\"operator\":\"and\"}},{\"$simple\":{\"in\":\"tags\",\"query\":\"" + taskname + "\",\"operator\":\"and\"}}]},{\"$and\":[{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$or\":[{\"$match\":{\"field\":\"isMaterial\",\"value\":false}},{\"$not\":[{\"$exists\":{\"field\":\"isMaterial\"}}]}]},{\"$not\":[{\"$match\":{\"field\":\"_parent_type\",\"value\":\"chemicalCollection\"}},{\"$in\":{\"field\":\"type\",\"values\":[\"chemicalCollection\",\"order\",\"internalOrder\",\"monomerLibrary\",\"monomer\",\"assetType\",\"plateMap\",\"bioDnaFeature\",\"bioDnaFeatureLib\",\"bioProteinFeature\",\"bioProteinFeatureLib\"]}}]}]}]},\"options\":{\"offset\":0,\"limit\":20,\"stop-after-items\":1000000,\"sort\":{\"createdAt\":\"desc\"}},\"meta\":{\"reason\":\"Advanced Search\"}}";
            string url = $"{destinationUrl}{endpoint}";

            try
            {
                SetBearerToken(client, apiKey);
                StringContent payload1 = new(payload, Encoding.UTF8, SignalsContentTypes.JSON);
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    return client.PostAsync(BuildUrl(destinationUrl, endpoint, parameters), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);
            }

            catch (HttpRequestException e)
            {
                return null;
            }
        }

        public static Task<PolicyResult<HttpResponseMessage>> create_task_to_do(
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string destinationUrl, string apiKey, string exp_id, string digest, string expName,string pageid,string index, HttpClient client, CancellationToken? cancellationToken = null)
        {
            var headers = new Dictionary<string, string>
            {
                { "x-api-key", apiKey },
                { "Content-Type", "application/vnd.api+json" }
            };
            

            string endpoint = "/api/v1.0/entities";
            string url = $"{destinationUrl}{endpoint}";

            string payload = "{\"type\":\"linkedTaskContainer\",\"name\":\"Tasks to do{*}\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"ancestors\":[{\"eid\":\"" + exp_id + "\",\"name\":\"" + expName + "\",\"type\":\"experiment\",\"digest\":\"" + digest + "\"}]}";
            try
            {
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    var queryParams = new Dictionary<string, string?>()
                    {{"pageId" , pageid },{"pageOffset" , index },
                            {"force", "true" }
                    };
                    StringContent payload1 = new StringContent(payload, System.Text.Encoding.UTF8, "application/vnd.api+json");
                    return client.PostAsync(BuildUrl(url, "", queryParams), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);
            }
            catch (HttpRequestException e)
            {

            }
            return null;
        }

        public static Task<PolicyResult<HttpResponseMessage>> assing_to_linkedTaskContainer(
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string destinationUrl, string apiKey, string linkedTaskContainer_id, string taskid, HttpClient client, CancellationToken? cancellationToken = null)
        {
            var headers = new Dictionary<string, string>
                {
                    { "x-api-key", apiKey },
                    { "Content-Type", "application/vnd.api+json" }
                };
            var parameters = new Dictionary<string, string>
                {
                    { "force", "true" }
                };
            string endpoint = "/api/rest/v1.0/tasks/todo/";
            string url = $"{destinationUrl}{endpoint}{linkedTaskContainer_id}/rows";
            string payload = "{\"data\": [{\"type\": \"tasksTodoListRow\",\"attributes\": {\"eid\":\"" + taskid + "\",\"action\": \"assign\" } } ]}";
            try
            {
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    var queryParams = new Dictionary<string, string?>()
                    {
                            {"force", "true" }
                    };
                    StringContent payload1 = new StringContent(payload, System.Text.Encoding.UTF8, "application/vnd.api+json");
                    return client.PatchAsync(BuildUrl(url, "", queryParams), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);
            }
            catch (HttpRequestException e)
            {
                 
            }
            return null;
        }

        public static async Task<PolicyResult<HttpResponseMessage>> assign_analyst_comment(string destinationUrl, string apiKey, string taskId,
            string taskContainer, string digest, HttpClient client,
            JsonObject user, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/v1.0/entities/contents/";

            string url = $"{destinationUrl}{endpoint}{taskContainer}/{digest}/contents/Tasks";

            using (var client1 = new HttpClient())
            {
                client1.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
                client1.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                var parameters = new { digest = digest };

                var parameters2 = new Dictionary<string, string?>()
                        {
                            {"digest", digest }
                        };
                string payld1 = "{\"rows\":[{\"7\": { \"auto\": " + user["value"] + ",\"value\": " + user["value"] + " }, \"eid\":" + "\"" + taskId + "\"" + ",\"_action\": \"set_analyst\" } ]}";

                var content = new StringContent(payld1, Encoding.UTF8, "application/vnd.api+json");
                var response = await client1.PatchAsync(BuildUrl(url, "", parameters2), content);
            }
            return null;
        }

        public static Task<PolicyResult<HttpResponseMessage>> complete_task(
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string destinationUrl, string apiKey, string status, string taskId, string taskContainerId, HttpClient client, CancellationToken? cancellationToken = null)
        {

            string endpoint = "/api/rest/v1.0/tasks/todo/";
            string url = $"{destinationUrl}{endpoint}{taskContainerId}/rows";
            var payload = new
            {
                data = new[]
                {
                        new
                        {
                            type = "tasksTodoListRow",
                            attributes = new
                            {
                                eid = taskId,
                                action = "complete"
                            }
                        }
                    }
            };

            try
            {
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    var queryParams = new Dictionary<string, string?>()
                    {
                            {"force", "true" }
                    };
                    StringContent payload1 = new StringContent(JsonConvert.SerializeObject(payload), System.Text.Encoding.UTF8, "application/vnd.api+json");
                    return client.PatchAsync(BuildUrl(url, "", queryParams), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);
            }
            catch (HttpRequestException e)
            {
            }
            return null;
        }
        public static Task<PolicyResult<HttpResponseMessage>> release_task(
                   AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                   string destinationUrl, string apiKey, string status, string taskId, string taskContainerId, HttpClient client, CancellationToken? cancellationToken = null)
        {

            string endpoint = "/api/rest/v1.0/tasks/todo/";
            string url = $"{destinationUrl}{endpoint}{taskContainerId}/rows";
            var payload = new
            {
                data = new[]
                {
                        new
                        {
                            type = "tasksTodoListRow",
                            attributes = new
                            {
                                eid = taskId,
                                action = status
                            }
                        }
                    }
            };

            try
            {
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    var queryParams = new Dictionary<string, string?>()
                    {
                            {"force", "true" }
                    };
                    StringContent payload1 = new StringContent(JsonConvert.SerializeObject(payload), System.Text.Encoding.UTF8, "application/vnd.api+json");
                    return client.PatchAsync(BuildUrl(url, "", queryParams), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);
            }
            catch (HttpRequestException e)
            {
            }
            return null;
        }

        /*task Container*/
        internal static Task<PolicyResult<HttpResponseMessage>> GetTaskContainerData(HttpClient client,
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string tenantBaseAddress, string bearerToken, string task_container_id, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/tasks/tasksTable/";
            if (task_container_id.Contains("linkedTaskContainer:"))
            {
                endpoint = "/api/rest/v1.0/tasks/todo/";
            }
            string url = $"{tenantBaseAddress}{endpoint}{task_container_id}/rows";

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                return client.GetAsync(url, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetTaskData(HttpClient client,
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string tenantBaseAddress, string bearerToken, string taskId, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/entities/";
            string url = $"{tenantBaseAddress}{endpoint}{taskId}";

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                return client.GetAsync(url, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> CreateTask(HttpClient client,
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            string tenantBaseAddress, string bearerToken, string targetBaseAddress, string targetBearerToken,
            IDictionary<string, object> data, string containerId = null, CancellationToken? cancellationToken = null, string templateIdDev = null,string pageid="",string index="-1")
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                try
                {
                    var attributes = data.ContainsKey("attributes") ? ((JObject)(data["attributes"])).ToObject<Dictionary<string, object>>() : new Dictionary<string, object>();
                    var relationships = data.ContainsKey("relationships") ? ((JObject)(data["relationships"])).ToObject<Dictionary<string, object>>() : new Dictionary<string, object>();
                    string containerType = null;
                    var relationships1 = data.ContainsKey("fields") ? (Dictionary<string, object>)data["fields"] : new Dictionary<string, object>();

                    if (containerId != null)
                    {
                        if (containerId.StartsWith("experiment"))
                        {
                            containerType = "experiment";
                        }
                        else if (containerId.StartsWith("taskContainer"))
                        {
                            containerType = "taskContainer";
                        }
                    }
                    var template = relationships.ContainsKey("template") ? ((JObject)relationships["template"]).ToObject<Dictionary<string, object>>() : null;
                    var templateId = template != null ? ((JObject)template["data"]).ToObject<Dictionary<string, object>>()["id"] : null;
                    string p = "{   \"data\": {     \"type\": \"task\",     \"attributes\": {},     \"relationships\": {       \"ancestors\": {         \"data\": [           {             \"type\": \"" + containerType + "\",             \"id\": \"" + containerId + "\"           }         ]       },       \"template\": {         \"data\": {           \"type\": \"task\",           \"id\": \"" + templateIdDev + "\"         }       }     }   } }";
                    var payload = new
                    {
                        data = new
                        {
                            type = "task",
                            attributes = new
                            {
                                //eid = attributes.ContainsKey("eid") ? attributes["eid"] : null,
                                //editedAt = attributes.ContainsKey("editedAt") ? attributes["editedAt"] : null,
                                //description = attributes.ContainsKey("description") ? attributes["description"] : null,
                                //createdAt = attributes.ContainsKey("createdAt") ? attributes["createdAt"] : null,
                                //digest = attributes.ContainsKey("digest") ? attributes["digest"] : null,
                            },

                            relationships = new
                            {
                                ancestors = new
                                {
                                    data = new[]
                                        {
                                            new
                                            {
                                                type = containerType,
                                                id = containerId
                                            }
                                        }
                                },
                                template = new
                                {
                                    data = new
                                    {
                                        type = "task",
                                        id = templateIdDev
                                    }
                                }
                            }
                        }
                    };

                    var queryParams = new Dictionary<string, string?>
                    {
                        { "force", "true" }
                    };
                    if(pageid!="")
                    {
                        queryParams.Add("pageId", pageid);
                        queryParams.Add("pageOffset", index);
                    }
                    var endpoint = "/api/rest/v1.0/entities";
                    var url = $"{targetBaseAddress}{endpoint}";
                    Console.WriteLine($"Creating task from: {url}");
                    return client.PostAsync(BuildUrl(targetBaseAddress, endpoint, queryParams), new StringContent(p, System.Text.Encoding.UTF8, "application/vnd.api+json"));
                }
                catch (HttpRequestException e)
                {
                    Console.WriteLine(e.Message);
                    Console.Error.WriteLine($"Error occurred during GET request: {e}");
                }
                return null;
            }, cancellationToken ?? CancellationToken.None);
        }

        public static Task<PolicyResult<HttpResponseMessage>> AssignStatus(
             AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
             string destinationUrl, string apiKey, string status, string taskId, string taskContainerId, HttpClient client, CancellationToken? cancellationToken = null)
        {
            var headers = new Dictionary<string, string>
            {
                { "Content-Type", "application/vnd.api+json" }
            };
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
            var parameters = new Dictionary<string, string>
            {
                { "force", "true" }
            };

            string endpoint = "/api/rest/v1.0/tasks/tasksTable/";

            try
            {
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    var queryParams = new Dictionary<string, string?>()
                    {
                            {"force", "true" }
                    };
                    string p = "{  \"data\": [   {    \"type\": \"tasksTableRow\",   \"attributes\": {     \"eid\": \"" + taskId + "\",        \"action\": \"" + status + "\"      }   }  ]}";
                    var payload = new
                    {
                        data = new[]
     {
                new
                {
                    type = "tasksTableRow",
                    attributes = new
                    {
                        eid = taskId,
                        action = status
                    }
                }
                        }
                    };

                    StringContent payload1 = new StringContent(p, System.Text.Encoding.UTF8, "application/vnd.api+json");
                    //StringContent payload = new(payload, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                    return client.PatchAsync(BuildUrl($"{destinationUrl}{endpoint}{taskContainerId}/rows", "", queryParams), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);

            }
            catch (HttpRequestException e)
            {

            }
            return null;
        }
        public static Task<PolicyResult<HttpResponseMessage>> PatchPropRowTable(AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, string baseUrl, string apiKey,
                    string taskId, string key, string value, HttpClient client, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/tasks/";

            string url = $"{baseUrl}{endpoint}{taskId}/properties/" + key + "?force=true&value=display";
            string reqComment = string.Empty, taskidkey = "", legcreator = string.Empty, legacyname = string.Empty, RequiredBy = string.Empty;

            string srclegacyNamKey = "", srcreqcommentKey = "", srcRequiredByKey = string.Empty;



            string str = "{\"data\": {\"attributes\":{\"data\": [\"attributes\": {\"content\": {\"value\":\"" + value + "\"}}]}}}";
            str = "{   \"data\": {     \"attributes\": {       \"content\": {         \"value\":\"" + value + "\"       }     }   } }";

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, apiKey);
                var queryParams = new Dictionary<string, string?>()
                        {
                            {"force", "true" }
                        };

                StringContent payload1 = new StringContent(str, System.Text.Encoding.UTF8, "application/vnd.api+json");

                return client.PatchAsync(url, payload1, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        public static Task<PolicyResult<HttpResponseMessage>> PatchReadOnlyPropRowTable(AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, string baseUrl, string apiKey,
                   string linkedTaskId, string taskId, string digest, string key, string value, HttpClient client, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/v1.0/entities/contents/";

            string url = $"{baseUrl}{endpoint}{linkedTaskId}/0:0/{digest}/contents/Tasks%20to%20do?digest=" + digest;
            string reqComment = string.Empty, taskidkey = "", legcreator = string.Empty, legacyname = string.Empty, RequiredBy = string.Empty;

            string srclegacyNamKey = "", srcreqcommentKey = "", srcRequiredByKey = string.Empty;



            string str = "{\"data\": {\"attributes\":{\"data\": [\"attributes\": {\"content\": {\"value\":\"" + value + "\"}}]}}}";
            str = "{   \"data\": {     \"attributes\": {       \"content\": {         \"value\":\"" + value + "\"       }     }   } }";
            str = "{\"rows\":[{\"" + key + "\":{\"user\":\"" + value + "\"},\"eid\":\"" + taskId + "\",\"_id\":\"f19df7d6-a171-450c-a5b4-9621b5d0ec95\",\"_action\":\"update\"}]}";
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, apiKey);
                var queryParams = new Dictionary<string, string?>()
                        {
                            {"force", "true" }
                        };

                StringContent payload1 = new StringContent(str, System.Text.Encoding.UTF8, "application/vnd.api+json");

                return client.PatchAsync(url, payload1, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        public static Task<PolicyResult<HttpResponseMessage>> PatchRowTable(AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, string baseUrl, string apiKey,
         string taskId, JsonNode taskdetails1node, JsonNode tasksrcnode, JsonNode targettasknode, HttpClient client, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/tasks/";

            string url = $"{baseUrl}{endpoint}{taskId}/properties?force=true";
            string reqComment = string.Empty, taskidkey = "", legcreator = string.Empty, legacyname = string.Empty, RequiredBy = string.Empty;

            string srclegacyNamKey = "", srcreqcommentKey = "", srcRequiredByKey = string.Empty;

            foreach (JsonObject obj in targettasknode["data"].AsArray())
            {
                if (obj["attributes"]["name"].ToString().ToLower() == "task id")
                {
                    taskidkey = obj["attributes"]["id"].ToString();
                }
                if (obj["attributes"]["name"].ToString().ToLower() == "requestor comment")
                {
                    srcreqcommentKey = obj["attributes"]["id"].ToString();
                }
                if (obj["attributes"]["name"].ToString().ToLower() == "required by")
                {
                    srcRequiredByKey = obj["attributes"]["id"].ToString();
                }
            }

            foreach (JsonObject obj in taskdetails1node.AsArray())
            {
                if (obj["key"].ToString() == srcreqcommentKey)
                {
                    reqComment = obj["value"].ToString();
                }
                // if (obj["key"].ToString() == "12") //creator
                //{
                //     legcreator = obj["value"]["firstName"].ToString() + " " + obj["value"]["lastName"];
                // }
                if (obj["key"].ToString() == taskidkey)  //taskid
                {
                    legacyname = obj["display"].ToString();
                }
                if (obj["key"].ToString() == srcRequiredByKey) //RequiredBy
                {
                    RequiredBy = obj["value"].ToString();
                }
            }
            string legacyNamKey = "", reqcommentKey = "", RequiredByKey = string.Empty;
            foreach (JsonObject obj in targettasknode["data"].AsArray())
            {
                if (obj["attributes"]["name"].ToString() == "Legacy Name")
                {
                    legacyNamKey = obj["attributes"]["id"].ToString();
                }
                if (obj["attributes"]["name"].ToString() == "Requestor Comment")
                {
                    reqcommentKey = obj["attributes"]["id"].ToString();
                }
                if (obj["attributes"]["name"].ToString() == "Required By")
                {
                    RequiredByKey = obj["attributes"]["id"].ToString();
                }
            }

            string str = "{\"data\": {\"attributes\":{\"data\": [{ \"id\": \"" + reqcommentKey + "\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\"" + reqComment + "\"}}}," + //Requestor Comment
                                                                                                                                                                                                   //"{ \"id\": \"107\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\"" + legcreator + "\"}}}," +//legacy creator
                "{ \"id\": \"" + RequiredByKey + "\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\"" + RequiredBy + "\"}}}," +
                "{ \"id\": \"" + legacyNamKey + "\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\"" + legacyname + "\"}}}" + //legacyname              
                "]}}}";

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, apiKey);
                var queryParams = new Dictionary<string, string?>()
                        {
                            {"force", "true" }
                        };

                StringContent payload1 = new StringContent(str, System.Text.Encoding.UTF8, "application/vnd.api+json");

                return client.PatchAsync(url, payload1, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetTaskEntityProperties(HttpClient client,
                                                                                   AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                   string tenantBaseAddress,
                                                                                   string bearerToken,
                                                                                   string? entityId,
                                                                                   CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"/api/rest/v1.0/tasks/{entityId}/properties", null), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> fetch_usergroup_properties(HttpClient client,
                                                                                  AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                  string tenantBaseAddress,
                                                                                  string bearerToken,
                                                                                  string? entityId,
                                                                                  CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"/api/rest/v1.0/groups", null), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        public static async Task<string> GetObjectDigest(string destinationUrl, string apiKey, string taskContainerId)
        {
            string endpoint = "/api/rest/v1.0/entities/";
            string url = $"{destinationUrl}{endpoint}{taskContainerId}";

            using (HttpClient client = new HttpClient())
            {
                // client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);

                try
                {
                    //Logger.Info($"Getting the experiment digest from: {url}");
                    HttpResponseMessage response = await client.GetAsync(url);
                    response.EnsureSuccessStatusCode();
                    string json = await response.Content.ReadAsStringAsync();
                    JObject data = JObject.Parse(json);
                    return data["data"]["attributes"]["digest"].ToString();
                }
                catch (HttpRequestException e)
                {
                    //Logger.Error($"Error occurred during GET request: {e.Message}");
                    throw;
                }
            }
        }
        public static async Task<PolicyResult<HttpResponseMessage>> AssignAnalystNew(string destinationUrl, string apiKey, string taskId,
                   string taskContainer, string digest, HttpClient client,
                   string userKey, string propKey, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/v1.0/entities/contents/";
            endpoint = "/api/rest/v1.0/tasks/tasksTable/";
            if (taskContainer.Contains("linkedTaskContainer"))
            {
                endpoint = "/api/rest/v1.0/tasks/todo/";
            }
            string url = $"{destinationUrl}{endpoint}{taskContainer}/{digest}/contents/Tasks";
            url = $"{destinationUrl}{endpoint}{taskContainer}/rows";
            using (var client1 = new HttpClient())
            {
                client1.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
                client1.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                var parameters = new { digest = digest };

                var parameters2 = new Dictionary<string, string?>()
                        {{"force","true"}
                    //        {"digest", digest }
                        };
                // string payld1 = "{\"rows\":[{\"7\": { \"auto\": " + userMail + ",\"value\": " + userMail + " }, \"eid\":" + "\"" + taskId + "\"" + ",\"_action\": \"set_analyst\" } ]}";
                string payld1 = "{ \"data\": [ {\"type\": \"tasksTableRow\",\"attributes\": {\"eid\": \"" + taskId + "\",\"action\": \"assign\",\"cells\": [{\"key\": \"" + propKey + "\",\"value\": { \"userId\": \"" + userKey + "\"}}]} } ] }";

                if (taskContainer.Contains("linkedTaskContainer"))
                {
                    payld1 = "{ \"data\": [{\"type\": \"tasksTodoListRow\",\"attributes\": {\"eid\": \"" + taskId + "\",\"Assigned Group\": \"" + userKey + "\"} } ] }";
                    // payld1 = payld1.Replace("tasksTableRow", "tasksTodoListRow");
                }
                var content = new StringContent(payld1, Encoding.UTF8, "application/vnd.api+json");
                var response = await client1.PatchAsync(BuildUrl(url, "", parameters2), content);
            }
            return null;
        }
        public static async Task<PolicyResult<HttpResponseMessage>> AssignAnalyst(string destinationUrl, string apiKey, string taskId,
          string taskContainer, string digest, HttpClient client,
          string userMail, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/v1.0/entities/contents/";

            string url = $"{destinationUrl}{endpoint}{taskContainer}/{digest}/contents/Tasks";

            using (var client1 = new HttpClient())
            {
                client1.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
                client1.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                var parameters = new { digest = digest };

                var parameters2 = new Dictionary<string, string?>()
                        {
                            {"digest", digest }
                        };
                string payld1 = "{\"rows\":[{\"7\": { \"auto\": " + userMail + ",\"value\": " + userMail + " }, \"eid\":" + "\"" + taskId + "\"" + ",\"_action\": \"set_analyst\" } ]}";

                var content = new StringContent(payld1, Encoding.UTF8, "application/vnd.api+json");
                var response = await client1.PatchAsync(BuildUrl(url, "", parameters2), content);
            }
            return null;
        }
        public static Task<PolicyResult<HttpResponseMessage>> AssignToDoStatus(
           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
           string destinationUrl, string apiKey, string status, string taskId, string taskContainerId, string digest, HttpClient client, CancellationToken? cancellationToken = null)
        {
            var headers = new Dictionary<string, string>
            {
                { "Content-Type", "application/vnd.api+json" }
            };
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
            var parameters = new Dictionary<string, string>
            {
                { "force", "true" }
            };

            string endpoint = "/api/rest/v1.0/tasks/todo/";

            try
            {
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);
                    var queryParams = new Dictionary<string, string?>()
                    {//{"digest", digest }//,
                            {"force", "true" }
                    };
                    var payload = new
                    {
                        data = new[]
     {
                new
                {
                    type = "tasksTodoListRow",
                    attributes = new
                    {
                        eid = taskId,
                        action = status
                    }
                }
                        }
                    };
                    string p = "{  \"data\": [   {    \"type\": \"tasksTodoListRow\",   \"attributes\": {     \"eid\": \"" + taskId + "\",        \"action\": \"" + status + "\"      }   }  ]}";
                    StringContent payload1 = new StringContent(p, System.Text.Encoding.UTF8, "application/vnd.api+json");
                    //StringContent payload = new(payload, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                    return client.PatchAsync(BuildUrl($"{destinationUrl}{endpoint}{taskContainerId}/rows", "", queryParams), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);

            }
            catch (HttpRequestException e)
            {

            }
            return null;
        }
        public static async Task<PolicyResult<HttpResponseMessage>> AssignAnalyst(string destinationUrl, string apiKey, string taskId,
    string taskContainer, string digest, HttpClient client,
    JsonObject user, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/v1.0/entities/contents/";

            string url = $"{destinationUrl}{endpoint}{taskContainer}/{digest}/contents/Tasks";

            using (var client1 = new HttpClient())
            {
                client1.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
                client1.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                var parameters = new { digest = digest };

                var parameters2 = new Dictionary<string, string?>()
                        {
                            {"digest", digest }
                        };
                string payld1 = "{\"rows\":[{\"7\": { \"auto\": " + user["value"] + ",\"value\": " + user["value"] + " }, \"eid\":" + "\"" + taskId + "\"" + ",\"_action\": \"set_analyst\" } ]}";

                var content = new StringContent(payld1, Encoding.UTF8, "application/vnd.api+json");
                var response = await client1.PatchAsync(BuildUrl(url, "", parameters2), content);
            }
            return null;
        }

        public static async Task<PolicyResult<HttpResponseMessage>> AssignAssignedGroup(string destinationUrl, string apiKey, string taskId,
            string taskContainer, string digest, HttpClient client,
            JsonObject user, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/tasks/tasksTable/";
            string url = $"{destinationUrl}{endpoint}{taskContainer}/rows";

            using (var client1 = new HttpClient())
            {
                client1.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
                client1.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                var parameters = new { digest = digest };

                var parameters2 = new Dictionary<string, string?>()
                        {
                        {"force","true" }
                            //{"digest", digest }
                        };
                string payld1 = payld1 = "{ \"data\": [ {\"type\": \"tasksTableRow\",\"attributes\": {\"eid\": \"" + taskId + "\",\"action\": \"assign\",\"cells\": [{\"key\": \"14\",\"value\": { \"eid\": \"" + user["eid"] + "\"}}]} } ] }";

                var content = new StringContent(payld1, Encoding.UTF8, "application/vnd.api+json");
                await client1.PatchAsync(BuildUrl(url, "", parameters2), content);

            }
            return null;
        }

        internal static Task<string> GetTemplate(HttpClient client, string sourceUrl, string bearerToken, string destinationUrl, string apiKey, string templateId,
            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
            CancellationToken? cancellationToken = null
            )
        {
            string endpoint = "/api/rest/v1.0/entities/";
            string url = $"{sourceUrl}{endpoint}{templateId}";

            SetBearerToken(client, bearerToken);
            Task<HttpResponseMessage> msg = client.GetAsync(url);
            var data = JsonNode.Parse(msg.Result.Content.ReadAsStream());

            string templateName = data["data"]["attributes"]["name"].ToString();
            if (templateName == "ETCC Analysis 1" || templateName == "ETCC Analysis 2")
            {
                templateName = "ETCC Analysis";
            }
            return System.Threading.Tasks.Task.Run(() => { return templateName; });

        }

        public static Task<PolicyResult<HttpResponseMessage>> GetTemplateByName(HttpClient client, string destinationUrl, string apiKey, string templateName,

           CancellationToken? cancellationToken, AsyncPolicyWrap<HttpResponseMessage> resilientPolicies)
        {
            string endpoint = "/api/rest/v1.0/entities/search";

            var parameters = new Dictionary<string, string>
            {
                { "page[offset]", "0" },
                { "page[limit]", "2" },
                { "source", "SN" }
            };


            string payload = "{\"query\" : { \"$and\": [ {\"$match\": {\"field\": \"name\",\"value\": \"" + templateName + "\",\"mode\": \"keyword\" }},{\"$match\":{\"field\": \"type\",\"value\":\"task\",\"mode\":\"keyword\"}}," +
                "{\"$match\": {\"field\": \"isTemplate\",\"value\": true }}]},\"options\": {\"sort\": {\"modifiedAt\": \"desc\"}}}";

            string url = $"{destinationUrl}{endpoint}";

            try
            {
                SetBearerToken(client, apiKey);
                StringContent payload1 = new(payload, Encoding.UTF8, SignalsContentTypes.JSON);
                return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
                {
                    SetBearerToken(client, apiKey);

                    return client.PostAsync(BuildUrl(destinationUrl, endpoint, parameters), payload1, ct);
                }, cancellationToken ?? CancellationToken.None);
            }

            catch (HttpRequestException e)
            {
                return null;
            }
        }

        // end

        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityRelatedResource(HttpClient client,
                                                                                         AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                         string tenantBaseAddress,
                                                                                         string bearerToken,
                                                                                         string? contentsLink,
                                                                                         CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                return client.GetAsync(BuildUrl(tenantBaseAddress, contentsLink, null), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityHistoryPDF(HttpClient client,
                                                                                    AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                    string tenantBaseAddress,
                                                                                    string bearerToken,
                                                                                    string? entityId,
                                                                                    CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    { "history", "true" },
                    { "links", "true"   },
                    { "comments", "true" },
                    { "attachments", "true"},
                    { "paper", "Tabloid" },
                    { "orientation", "Portrait" },
                    { "locale", "en-US" },
                    { "header", "true" },
                    { "footer", "true" }
                };
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}/pdf", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityHistoryPDFWithAPIKey(HttpClient client,
                                                                                    AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                    string tenantBaseAddress,
                                                                                    string apikey,
                                                                                    string? entityId,
                                                                                    CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>()
                {
                    { "history", "true" },
                    { "links", "true"   },
                    { "comments", "true" },
                    { "attachments", "true"},
                    { "paper", "Tabloid" },
                    { "orientation", "Portrait" },
                    { "locale", "en-US" },
                    { "header", "true" },
                    { "footer", "true" }
                };
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}/pdf", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetUserInformation(HttpClient client,
                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                           string tenantBaseAddress,
                                                                           string bearerToken,
                                                                           string email,
                                                                           bool enabled,
                                                                           CancellationToken? cancellationToken = null)
        {

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                if (email == "mathilde.bonnemaison@emdserono.com")
                {
                    email = "mathilde.fenwick@emdserono.com";
                }
                //client.DefaultRequestHeaders.Add("x-api-key", bearerToken);
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"q", email },
                    {"enabled", enabled.ToString().ToLower() },
                    {"page[offset]","0" },
                    {"page[limit]", "20" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Users, queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetUserInformationApiKey(HttpClient client,
                                                                       AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                       string tenantBaseAddress,
                                                                       string key,
                                                                       string email,
                                                                       bool enabled,
                                                                       CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Add("x-api-key", "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg==");
                //SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"q", email },
                    {"enabled", enabled.ToString().ToLower() },
                    {"page[offset]","0" },
                    {"page[limit]", "20" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.Users, queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetUserInformationById(HttpClient client,
                                                                   AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                   string tenantBaseAddress,
                                                                   string bearerToken,
                                                                   string userId,
                                                                   CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);

                return client.GetAsync($"{tenantBaseAddress}/{SignalsExternalEndPoints.Users}/{userId}", ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> PatchTaskState(HttpClient client,
                                                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                                           string tenantBaseAddress,
                                                                                                           string bearerToken,
                                                                                                           string taskContainer,
                                                                                                           string payloadStr,
                                                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" }
                };
                StringContent payload = new(payloadStr, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"/api/rest/v1.0/tasks/tasksTable/{taskContainer}/rows?force=true", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> PatchProperty(HttpClient client,
                                                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                                           string tenantBaseAddress,
                                                                                                           string bearerToken,
                                                                                                           string eid,
                                                                                                           string payloadStr,
                                                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" }
                };
                StringContent payload = new(payloadStr, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"/api/rest/v1.0/entities/{eid}/properties", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        public static Task<PolicyResult<HttpResponseMessage>> PatchTaskProperty(HttpClient client,
                                                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                                           string tenantBaseAddress,
                                                                                                           string bearerToken,
                                                                                                           string taskid,
                                                                                                           string propid,
                                                                                                           string payloadStr,
                                                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" },{"value","display"}
                };
                StringContent payload = new(payloadStr, Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"/api/rest/v1.0/tasks/{taskid}/properties/{propid}", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        public static async Task<string> DeleteEntityNew(string tenant, string idTrg, string token)
        {
            string url = tenant + "/api/rest/v1.0/entities/" + idTrg + "?force=true";
            try
            {


                using (HttpClient client = new HttpClient())
                {
                    client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    var postDocument = await client.DeleteAsync(url);

                    if (postDocument.StatusCode == HttpStatusCode.OK || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Accepted)
                    {
                        return postDocument.Content.ReadAsStringAsync().Result;

                    }
                    else
                    {

                        return postDocument.Content.ReadAsStringAsync().Result;
                        //throw new Exception(postDocument.Content.ReadAsStringAsync().Result);
                    }
                }
            }

            catch (TimeoutException timeEx)
            {

                throw timeEx;
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }

        public static async Task<string> ReopenEntity(string tenant, string token, string idTrg)
        {
            string url = tenant + $"{SNBTransferTool.Utils.SignalsExternalEndPoints.Entities}/{idTrg}/reviews/reopen";
            try
            {


                using (HttpClient client = new HttpClient())
                {
                    StringContent payload = new(BuildCloseEntityRequestBody("delete")!.ToJsonString(), Encoding.UTF8, SNBTransferTool.Utils.SignalsContentTypes.JSONAPI);
                    client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    var postDocument = await client.PostAsync(url, payload);

                    if (postDocument.StatusCode == HttpStatusCode.OK || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Accepted)
                    {
                        return postDocument.Content.ReadAsStringAsync().Result;

                    }
                    else
                    {

                        return postDocument.Content.ReadAsStringAsync().Result;
                        //throw new Exception(postDocument.Content.ReadAsStringAsync().Result);
                    }
                }
            }

            catch (TimeoutException timeEx)
            {

                throw timeEx;
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }
        public static JsonObject BuildCloseEntityRequestBody(string? reason)
        {
            JsonObject requestBody = [];
            JsonObject dataObject = [];
            JsonObject attributesObject = new()
            {
                { "reason", reason! }
            };
            dataObject.Add("attributes", attributesObject);
            requestBody.Add("data", dataObject);
            return requestBody;
        }
        public static Task<PolicyResult<HttpResponseMessage>> ReopenEntity(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            string reason,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken);

                StringContent payload = new(BuildCloseEntityRequestBody(reason)!.ToJsonString(), Encoding.UTF8, SNBTransferTool.Utils.SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SNBTransferTool.Utils.SignalsExternalEndPoints.Entities}/{entityId}/reviews/reopen", null), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> PatchImageFieldTagsUsingInternalApi(HttpClient client,
                                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                            string tenantBaseAddress,
                                                                                            string bearerToken,
                                                                                            SNBContent imageField,
                                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"forceUpdate", "true" }
                };
                StringContent payload = new(SignalsJSONParsing.PatchImageFieldEntityRequestBodyInternalApi(imageField)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSON);
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{imageField.TargetTenantUniqueIdentifier}", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> SearchEntityMaterials(HttpClient client,
                                                                                     AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                     string tenantBaseAddress,
                                                                                     string bearerToken,
                                                                                     string? entityOwnerId,
                                                                                     string? entityParentId,
                                                                                     string? entityType,
                                                                                     string? entityName,
                                                                                     bool? isTemplate = false,
                                                                                     string? sortKeyword = "name",
                                                                                     int? pageOffSet = 0,
                                                                                     int? pagelimit = 100,
                                                                                     CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    //{"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    //{"page[limit]", pagelimit.GetValueOrDefault(100).ToString() },
                    //{"sort", string.IsNullOrWhiteSpace(sortKeyword) ? "name" : sortKeyword },
                    {"source", "ivt" },
                    //{"stopAfterItems", "100000" }
                };
                string query = "{\"query\":{\"$and\":[{\"$or\":[{\"$simple\":{\"query\":\"" + entityName + "\",\"operator\":\"and\"}},{\"$simple\":{\"in\":\"tags\",\"query\":\"" + entityName + "\",\"operator\":\"and\"}}]},{\"$and\":[{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$not\":[{\"$match\":{\"field\":\"type\",\"value\":\"assetType\"}}]},{\"$not\":[{\"$match\":{\"field\":\"system._isDisposed\",\"in\":\"tags\",\"as\":\"boolean\",\"value\":true,\"mode\":\"keyword\"}}]}]}]},\"options\":{\"offset\":0,\"limit\":20,\"stop-after-items\":1000000},\"meta\":{\"reason\":\"Advanced Search\"}}";
                //string query = "{ \"query\":{ \"$and\":[{ \"$match\":{ \"field\":\"assetTypeEid\",\"value\":\"assetType:67bc476cd0254e43b4aa60f1\",\"mode\":\"keyword\"} },{ \"$and\":[{ \"$match\":{ \"field\":\"isMaterial\",\"value\":true} },{ \"$not\":[{ \"$match\":{ \"field\":\"type\",\"value\":\"assetType\"} }]}]}]},\"options\":{ \"offset\":0,\"limit\":20,\"stop-after-items\":1000000},\"meta\":{ \"reason\":\"Advanced Search\"}}";
                StringContent payload = new(query);// SignalsJSONParsing.BuildSearchRequestBody(entityOwnerId,
                                                   //              entityParentId,
                                                   //              entityType,
                                                   //              entityName,
                                                   //              isTemplate)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSON);

                return client.PostAsync(BuildUrl(tenantBaseAddress, "api/v1.0/search/combined", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> SearchEntityMaterialsByBarcode(HttpClient client,
                                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                           string tenantBaseAddress,
                                                                                           string bearerToken,
                                                                                           string? entityOwnerId,
                                                                                           string? entityParentId,
                                                                                           string? entityType,
                                                                                           string? barcode,
                                                                                           bool? isTemplate = false,
                                                                                           string? sortKeyword = "name",
                                                                                           int? pageOffSet = 0,
                                                                                           int? pagelimit = 100,
                                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    //{"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    //{"page[limit]", pagelimit.GetValueOrDefault(100).ToString() },
                    //{"sort", string.IsNullOrWhiteSpace(sortKeyword) ? "name" : sortKeyword },
                    {"source", "ivt" },
                    //{"stopAfterItems", "100000" }
                };
                string query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"fields.Barcode\",\"in\":\"tags\",\"as\":\"text\",\"value\":\"" + barcode + "\",\"mode\":\"keyword\"}},{\"$and\":[{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$not\":[{\"$match\":{\"field\":\"type\",\"value\":\"assetType\"}}]},{\"$not\":[{\"$match\":{\"field\":\"system._isDisposed\",\"in\":\"tags\",\"as\":\"boolean\",\"value\":true,\"mode\":\"keyword\"}}]}]}]},\"options\":{\"offset\":0,\"limit\":20,\"stop-after-items\":1000000},\"meta\":{\"reason\":\"Advanced Search\"}}";
                //string query = "{ \"query\":{ \"$and\":[{ \"$match\":{ \"field\":\"assetTypeEid\",\"value\":\"assetType:67bc476cd0254e43b4aa60f1\",\"mode\":\"keyword\"} },{ \"$and\":[{ \"$match\":{ \"field\":\"isMaterial\",\"value\":true} },{ \"$not\":[{ \"$match\":{ \"field\":\"type\",\"value\":\"assetType\"} }]}]}]},\"options\":{ \"offset\":0,\"limit\":20,\"stop-after-items\":1000000},\"meta\":{ \"reason\":\"Advanced Search\"}}";
                StringContent payload = new(query);// SignalsJSONParsing.BuildSearchRequestBody(entityOwnerId,
                                                   //              entityParentId,
                                                   //              entityType,
                                                   //              entityName,
                                                   //              isTemplate)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSON);

                return client.PostAsync(BuildUrl(tenantBaseAddress, "api/v1.0/search/combined", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        public static Task<PolicyResult<HttpResponseMessage>> PatchRowTable(AsyncPolicyWrap<HttpResponseMessage> resilientPolicies, string baseUrl, string apiKey,
         string taskId, JsonNode taskdetails1node, HttpClient client, CancellationToken? cancellationToken = null)
        {
            string endpoint = "/api/rest/v1.0/tasks/";

            string url = $"{baseUrl}{endpoint}{taskId}/properties?force=true";
            string reqComment = string.Empty, legcreator = string.Empty, legacyname = string.Empty;

            foreach (JsonObject obj in taskdetails1node.AsArray())
            {
                if (obj["key"].ToString() == "4")
                {
                    reqComment = obj["value"].ToString();
                }
                if (obj["key"].ToString() == "12") //creator
                {
                    legcreator = obj["value"]["firstName"].ToString() + " " + obj["value"]["lastName"];
                }
                if (obj["key"].ToString() == "1") //taskid
                {
                    legacyname = obj["display"].ToString();
                }
            }

            string str = "{\"data\": {\"attributes\":{\"data\": [{ \"id\": \"4\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\" " + reqComment + "\"}}}," +//Requestor Comment
                "{ \"id\": \"107\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\"" + legcreator + "\"}}}," +//legacy creator
                "{ \"id\": \"104\",\"type\": \"property\",\"attributes\": {\"content\": {\"value\":\" " + legacyname + "\"}}}" + //legacyname              
                "]}}}";


            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, apiKey);
                var queryParams = new Dictionary<string, string?>()
                        {
                            {"force", "true" }
                        };

                StringContent payload1 = new StringContent(str, System.Text.Encoding.UTF8, "application/vnd.api+json");

                return client.PatchAsync(url, payload1, ct);
            }, cancellationToken ?? CancellationToken.None);
        }


        internal static Task<PolicyResult<HttpResponseMessage>> SearchEntity(HttpClient client,
                                                                             AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                             string tenantBaseAddress,
                                                                             string bearerToken,
                                                                             string? entityOwnerId,
                                                                             string? entityParentId,
                                                                             string? entityType,
                                                                             string? entityName,
                                                                             bool? isTemplate = false,
                                                                             string? sortKeyword = "name",
                                                                             int? pageOffSet = 0,
                                                                             int? pagelimit = 100,
                                                                             CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    {"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    {"page[limit]", pagelimit.GetValueOrDefault(100).ToString() },
                    {"sort", string.IsNullOrWhiteSpace(sortKeyword) ? "name" : sortKeyword },
                    {"source", "SN" },
                    {"stopAfterItems", "100000" }
                };

                StringContent payload = new(SignalsJSONParsing.BuildSearchRequestBody(entityOwnerId,
                                                                                      entityParentId,
                                                                                      entityType,
                                                                                      entityName,
                                                                                      isTemplate)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSON);

                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.SearchEntities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> SearchEntityApikey(HttpClient client,
                                                                             AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                             string tenantBaseAddress,
                                                                             string apikey,
                                                                             string? entityOwnerId,
                                                                             string? entityParentId,
                                                                             string? entityType,
                                                                             string? entityName,
                                                                             bool? isTemplate = false,
                                                                             string? sortKeyword = "name",
                                                                             int? pageOffSet = 0,
                                                                             int? pagelimit = 100,
                                                                             CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                //SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    {"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    {"page[limit]", pagelimit.GetValueOrDefault(100).ToString() },
                    {"sort", string.IsNullOrWhiteSpace(sortKeyword) ? "name" : sortKeyword },
                    {"source", "SN" },
                    {"stopAfterItems", "100000" }
                };

                StringContent payload = new(SignalsJSONParsing.BuildSearchRequestBody(entityOwnerId,
                                                                                      entityParentId,
                                                                                      entityType,
                                                                                      entityName,
                                                                                      isTemplate)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSON);

                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.SearchEntities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> SearchJournalByName(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string? entityOwnerId,
                                                                            string? entityParentId,
                                                                            string? entityType,
                                                                            string? entityName,
                                                                            bool? isTemplate = false,
                                                                            string? sortKeyword = "name",
                                                                            int? pageOffSet = 0,
                                                                            int? pagelimit = 100,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    {"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    {"page[limit]", pagelimit.GetValueOrDefault(100).ToString() },
                    {"sort", string.IsNullOrWhiteSpace(sortKeyword) ? "name" : sortKeyword },
                    {"source", "SN" },
                    {"stopAfterItems", "100000" }
                };
                string body = "{\r\n  \"query\": {\r\n    \"$and\": [\r\n      {\r\n        \"$match\": {\r\n          \"field\": \"name\",\r\n          \"value\": \"" + entityName + "\",\r\n          \"mode\": \"keyword\"\r\n        }\r\n      },\r\n      {\r\n        \"$match\": {\r\n          \"field\": \"isTemplate\",\r\n          \"value\": false\r\n        }\r\n      }\r\n    ]\r\n  },\r\n  \"options\": {\r\n    \"sort\": {\r\n      \"modifiedAt\": \"desc\"\r\n    }\r\n  }\r\n}";
                StringContent payload = new(body, Encoding.UTF8, SignalsContentTypes.JSON);
                return client.PostAsync(BuildUrl(tenantBaseAddress, SignalsExternalEndPoints.SearchEntities, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetComments(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            int? pageOffSet = 0,
                                                                            int? pagelimit = 20,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    { "depth", "0"},
                    {"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    {"page[limit]", pagelimit.GetValueOrDefault(100).ToString() }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/comments", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> AddComment(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            string comment,
                                                                            CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                StringContent payload = new(SignalsJSONParsing.BuildAddCommentRequestBody(comment, entityId)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                string myContent = payload.ReadAsStringAsync().Result;
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"api/v1.0/comments", null), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static async Task<PolicyResult<HttpResponseMessage>> GetEntityHistory(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string? entityId = null,
                                                                            int? pageOffSet = 0,
                                                                            int? pagelimit = 100,
                                                                            int? depth = 0,
                                                                            CancellationToken? cancellationToken = null)
        {
            return await resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    {"page[offset]", pageOffSet.GetValueOrDefault(0).ToString() },
                    {"page[limit]", pagelimit.GetValueOrDefault(100).ToString() },
                    {"depth", depth.GetValueOrDefault(0).ToString() }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}/history", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static async Task<PolicyResult<HttpResponseMessage>> GetEntityHistoryInternal(HttpClient client,
                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                           string tenantBaseAddress,
                                                                           string bearerToken,
                                                                           string entityId = null,
                                                                           int? pageOffSet = 0,
                                                                           int? pagelimit = 100,
                                                                           int? depth = 0,
                                                                           CancellationToken? cancellationToken = null)
        {
            return await resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                // Multiple Parameters
                var queryParams = new Dictionary<string, string?>()
                {
                    {"entity",  entityId},
                    {"offset", pageOffSet.GetValueOrDefault(0).ToString() },
                    {"limit", pagelimit.GetValueOrDefault(100).ToString() },
                    {"depth", depth.GetValueOrDefault(0).ToString() }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.History}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> UpdateExperimentLayout(HttpClient client,
                                                                                       AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                       string tenantBaseAddress,
                                                                                       string bearerToken,
                                                                                       SNBExperiment experiment,
                                                                                       CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"forceUpdate", "true" }
                };
                StringContent payload = new(SignalsJSONParsing.BuildUpdateLayoutRequestBody(experiment)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSON);
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{experiment.TargetTenantUniqueIdentifier}", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UpdatePageLayout(HttpClient client,
                                                                                      AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                      string tenantBaseAddress,
                                                                                      string bearerToken,
                                                                                      string experiment,
                                                                                      string pageid,
                                                                                      string json,
                                                                                      CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {

                    {"force", "true" }
                };
                StringContent payload = new(json, Encoding.UTF8, SignalsContentTypes.JSON);
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{experiment}/layout/pages/{pageid}", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UpdateFieldPreviewImage(HttpClient client,
                                                                                        AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                        string tenantBaseAddress,
                                                                                        string bearerToken,
                                                                                        string entityId,
                                                                                        string digest,
                                                                                        string mediaType,
                                                                                        string filePath,
                                                                                        CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"digest", digest }
                };
                byte[] bytes = File.ReadAllBytes(filePath);
                using var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/custom_preview", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> UploadFile(HttpClient client,
                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                           string tenantBaseAddress,
                                                                           string bearerToken,
                                                                           string fileName,
                                                                           string mediaType,
                                                                           string filePath,
                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"forceUpdate", "true" }
                };
                byte[] bytes = File.ReadAllBytes(filePath);

                //using (ByteArrayContent payload = new ByteArrayContent(bytes))
                //{
                //    payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                //    return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Attachments}/{Slugify(fileName)}", queryParams), payload, ct);
                //}
                var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType =
                    new System.Net.Http.Headers.MediaTypeHeaderValue(mediaType);
                //return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Attachments}/{Slugify(fileName)}", queryParams), payload, ct);

                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Attachments}/{(fileName)}", queryParams), payload, ct);
                //using var payload = new ByteArrayContent(bytes);                 
                //payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                //return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Attachments}/{Slugify(fileName)}", queryParams), payload, ct);
                //return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Attachments}/{Slugify(fileName)}", queryParams), new ByteArrayContent(bytes), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UploadFileChildren(HttpClient client,
                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                           string tenantBaseAddress,
                                                                           string bearerToken,
                                                                           string expeid,
                                                                           string fileName,
                                                                           string mediaType,
                                                                           string filePath,
                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                SetBearerToken(client, bearerToken);
                //client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" }
                };
                byte[] bytes = File.ReadAllBytes(filePath);
                using var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                //Dictionary<string, string> dctHeaders = new Dictionary<string, string>()
                // {
                //     { "content-type", GetMimeType(type, ref name) },
                //     { "accept", "application/vnd.api+json" }
                // };
                //MessageResponse response = PostStream(destURL + "/api/rest/v1.0/entities/" + expId + "/children/" + name + "?force=true", dctHeaders, byteArray, apiKey);
                //return client.PutAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{Slugify(fileName)}/attachment", queryParams), payload, ct);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{expeid}/children/" + fileName, queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UploadFileApiKey(HttpClient client,
                                                                           AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                           string tenantBaseAddress,
                                                                           string apikey,
                                                                           string fileName,
                                                                           string mediaType,
                                                                           string filePath,
                                                                           CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", apikey);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" }
                };
                byte[] bytes = File.ReadAllBytes(filePath);
                using var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                //Dictionary<string, string> dctHeaders = new Dictionary<string, string>()
                // {
                //     { "content-type", GetMimeType(type, ref name) },
                //     { "accept", "application/vnd.api+json" }
                // };
                //MessageResponse response = PostStream(destURL + "/api/rest/v1.0/entities/" + expId + "/children/" + name + "?force=true", dctHeaders, byteArray, apiKey);
                //return client.PutAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{Slugify(fileName)}/attachment", queryParams), payload, ct);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{fileName}/children/" + System.IO.Path.GetFileNameWithoutExtension(filePath), queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UploadSampleFile(HttpClient client,
                                                                         AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                         string tenantBaseAddress,
                                                                         string bearerToken,
                                                                         string fileName,
                                                                         string mediaType,
                                                                         string filePath,
                                                                         CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"forceUpdate", "true" }
                };
                byte[] bytes = File.ReadAllBytes(filePath);
                using var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Attachments}/{Slugify(fileName)}", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UploadFileExternalAsync(HttpClient client,
                                                                          AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                          string tenantBaseAddress,
                                                                          string bearerToken,
                                                                          string parentId,
                                                                          string fileName,
                                                                          string mediaType,
                                                                          string filePath,
                                                                          CancellationToken? cancellationToken = null)
        {
            fileName = fileName.Replace("/", " ");

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"force", "true" }
                };
                //using var stream = File.OpenRead(filePath);
                //using var content = new MultipartFormDataContent();
                //using var fileContent = new StreamContent(stream);
                byte[] bytes = File.ReadAllBytes(filePath);
                var payload = new ByteArrayContent(bytes);
                payload.Headers.ContentType = MediaTypeHeaderValue.Parse(mediaType);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{parentId}/children/{fileName}", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> UploadFileExternalDigestAsync(HttpClient client,
                                                                         AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                         string tenantBaseAddress,
                                                                         string bearerToken,
                                                                         string parentId,
                                                                         string fileName,
                                                                         string mediaType,
                                                                         string filePath, string digest,
                                                                         CancellationToken? cancellationToken = null)
        {
            fileName = fileName.Replace("/", " ");
            PolicyResult<HttpResponseMessage> httpResponseMessage = null;
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"digest", digest},
                    {"force", "true" }
                };

                using (HttpClient client = new HttpClient())
                using (var content = new MultipartFormDataContent())
                using (var fileStream = File.OpenRead(filePath))
                using (var streamContent = new StreamContent(fileStream))
                {
                    streamContent.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/octet-stream");
                    content.Add(streamContent, fileName, fileName);
                    string postUrl = BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{parentId}/children/{fileName}", queryParams);

                    return client.PostAsync(postUrl, content);
                }

            }, cancellationToken ?? CancellationToken.None);

        }



        public static async Task<PolicyResult<HttpResponseMessage>> UploadFileWithPolicy(string url, string filePath, string bearerToken)
        {
            if (!File.Exists(filePath))
            {
                throw new FileNotFoundException("File not found", filePath);
            }

            var retryPolicy = Policy
                .Handle<HttpRequestException>()
                .Or<TaskCanceledException>() // Handles timeouts
                .RetryAsync(3, (exception, retryCount) =>
                {
                    Console.WriteLine($"Retry {retryCount} due to: {exception.Message}");
                });

            var timeoutPolicy = Policy.TimeoutAsync<HttpResponseMessage>(10); // 10-second timeout

            var circuitBreakerPolicy = Policy
                .Handle<HttpRequestException>()
                .CircuitBreakerAsync(2, TimeSpan.FromSeconds(30)); // Open circuit after 2 failures for 30 seconds

            var bulkheadPolicy = Policy.BulkheadAsync<HttpResponseMessage>(5, int.MaxValue); // Limits concurrent requests

            var policyWrap = Policy.WrapAsync(retryPolicy, (IAsyncPolicy)timeoutPolicy, circuitBreakerPolicy, (IAsyncPolicy)bulkheadPolicy);

            return await policyWrap.ExecuteAndCaptureAsync(async () =>
            {
                using (HttpClient client = new HttpClient())
                using (FileStream fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
                using (StreamContent streamContent = new StreamContent(fileStream))
                {
                    // Set headers
                    client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken);
                    client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                    streamContent.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");

                    // Send POST request
                    return await client.PostAsync(url, streamContent);
                }
            });
        }

        public static async Task<string> UploadFile(string url, string filePath, string bearerToken, string type)
        {
            try
            {

                if (!File.Exists(filePath))
                {

                    return "Error: File not found.";
                }
                if (type == "")
                {
                    type = "application/octet-stream";
                }
                using (HttpClient client = new HttpClient())
                using (FileStream fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
                using (StreamContent streamContent = new StreamContent(fileStream))
                {
                    // Set headers
                    client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken);
                    if (type != "application/octet-stream")
                    { client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("*/*")); }
                    else
                    {
                        client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                    }
                    streamContent.Headers.ContentType = new MediaTypeHeaderValue(type);

                    // Send POST request
                    HttpResponseMessage response = await client.PostAsync(url, streamContent);
                    string result = await response.Content.ReadAsStringAsync();
                    JObject paresedres = JObject.Parse(result);
                    if (result.Contains("DigestNotMatch"))
                    {
                        return result;

                    }
                    return paresedres["data"]["id"].ToString();

                }
            }
            catch (HttpRequestException e)
            {
                return $"HTTP Request Error: {e.Message}";
            }
            catch (IOException e)
            {
                return $"File I/O Error: {e.Message}";
            }
            catch (Exception e)
            {
                return $"Unexpected Error: {e.Message}";
            }
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetEntity(HttpClient client,
                                                                                  AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                  string tenantBaseAddress,
                                                                                  string bearerToken,
                                                                                  string? entityId,
                                                                                  CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"order", "layout" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityApiKey(HttpClient client,
                                                                              AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                              string tenantBaseAddress,
                                                                              string bearerToken,
                                                                              string? entityId,
                                                                              CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg==");

                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"order", "layout" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityApiKey2(HttpClient client,
                                                                              AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                              string tenantBaseAddress,
                                                                              string bearerToken,
                                                                              string? entityId,
                                                                              CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                client.DefaultRequestHeaders.Clear();
                client.DefaultRequestHeaders.Add("x-api-key", "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg==");

                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"order", "layout" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        internal static Task<PolicyResult<HttpResponseMessage>> GetEntityProperties(HttpClient client,
                                                                                  AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                  string tenantBaseAddress,
                                                                                  string bearerToken,
                                                                                  string? entityId,
                                                                                  CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/fields?application=eln", null), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> UpdateEntityProperties(HttpClient client,
                                                                                  AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                  string tenantBaseAddress,
                                                                                  string apikey,
                                                                                  string? entityId,
                                                                                  JsonObject requestBody,
                                                                                  CancellationToken? cancellationToken = null)
        {


            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetApikey(client, apikey);
                var queryParams = new Dictionary<string, string?>();
                queryParams.Add("force", "true");
                StringContent payload = new(requestBody!.ToJsonString(), Encoding.UTF8, "application/vnd.api+json");
                return client.PatchAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}/properties", queryParams), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetTemplateFields(HttpClient client,
                                                                                         AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                                         string tenantBaseAddress,
                                                                                         string bearerToken,
                                                                                         string? entityId,
                                                                                         CancellationToken? cancellationToken = null)
        {
            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" },
                    {"order", "layout" }
                };

                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Templates}/{entityId}/fields", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        #region Helper Methods

        private static string BuildUrl(string? baseAddress, string? relativeUrl, Dictionary<string, string?>? queryStringDictionary)
        {
            StringBuilder completeUrl = new();
            completeUrl.Append(baseAddress);

            if (!string.IsNullOrWhiteSpace(baseAddress) && !baseAddress.EndsWith('/'))
                completeUrl.Append('/');

            if (!string.IsNullOrWhiteSpace(relativeUrl))
                completeUrl.Append(relativeUrl.Trim('/'));

            if (queryStringDictionary != null && queryStringDictionary.Count > 0)
                return QueryHelpers.AddQueryString(completeUrl.ToString(), queryStringDictionary);
            else
                return completeUrl.ToString();
        }

        private static string RemoveAccent(string txt)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            byte[] bytes = Encoding.GetEncoding("Cyrillic").GetBytes(txt);
            return Encoding.ASCII.GetString(bytes);
        }

        private static void SetBearerToken(HttpClient client, string? token)
        {
            client.DefaultRequestHeaders.Clear();
            if (client.DefaultRequestHeaders.Authorization != null)
                client.DefaultRequestHeaders.Authorization = null;

            if (!string.IsNullOrEmpty(token))
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
        }
        private static void SetApikey(HttpClient client, string? apikey)
        {
            client.DefaultRequestHeaders.Clear();
            client.DefaultRequestHeaders.Add("X-API-KEY", apikey);

            if (client.DefaultRequestHeaders.Authorization != null)
                client.DefaultRequestHeaders.Authorization = null;

            if (!string.IsNullOrEmpty(apikey))
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("X-API-KEY", apikey);
        }

        public static string Slugify(string phrase)
        {
            string str = RemoveAccent(phrase).ToLower();
            str = System.Text.RegularExpressions.Regex.Replace(str, @"[^a-z0-9\s-]", ""); // Remove all non valid chars          
            str = System.Text.RegularExpressions.Regex.Replace(str, @"\s+", " ").Trim(); // convert multiple spaces into one space  
            str = System.Text.RegularExpressions.Regex.Replace(str, @"\s", "-"); // //Replace spaces by dashes
            return str;
        }

        internal static Task<PolicyResult<HttpResponseMessage>> GetEntitySharedInfo(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            CancellationToken? cancellationToken = null)
        {

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                var queryParams = new Dictionary<string, string?>()
                {
                    {"application", "eln" }
                };
                return client.GetAsync(BuildUrl(tenantBaseAddress, $"{SignalsInternalEndPoints.Entities}/{entityId}/shares", queryParams), ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        internal static Task<PolicyResult<HttpResponseMessage>> SharingEntity(HttpClient client,
                                                                            AsyncPolicyWrap<HttpResponseMessage> resilientPolicies,
                                                                            string tenantBaseAddress,
                                                                            string bearerToken,
                                                                            string entityId,
                                                                            string userId,
                                                                            CancellationToken? cancellationToken = null)
        {

            return resilientPolicies.ExecuteAndCaptureAsync((ct) =>
            {
                SetBearerToken(client, bearerToken);
                StringContent payload = new(SignalsJSONParsing.BuildSharingEntityRequestBody(userId)!.ToJsonString(), Encoding.UTF8, SignalsContentTypes.JSONAPI);
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SignalsExternalEndPoints.Entities}/{entityId}/shares", null), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }

        #endregion
    }
}