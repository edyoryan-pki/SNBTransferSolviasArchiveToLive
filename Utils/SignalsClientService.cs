using ClosedXML.Excel;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Diagrams;
using DocumentFormat.OpenXml.EMMA;
using DocumentFormat.OpenXml.Vml.Office;
using HtmlAgilityPack;
using IronPython.Compiler;
using IronPython.Runtime.Operations;
using Mono.Unix.Native;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Polly;
using Polly.Timeout;
using Polly.Wrap;
using PuppeteerSharp;
using Serilog;
using ServiceCalls;
using SNBTransferTool.Models;
using System;
using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Runtime.InteropServices.JavaScript;
using System.Security.Cryptography;
using System.Security.Policy;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Threading;

using static Community.CsharpSqlite.Sqlite3;

namespace SNBTransferTool.Utils
{
    public class MessageResponse
    {
        public string Data
        {
            get;
            set;
        }

        public string Status
        {
            get;
            set;
        }

        public MessageResponse(string status, string data)
        {
            Status = status;
            Data = data;
        }
    }
    internal class SignalsClientService : ISignalsClient, IDisposable
    {
        #region Constants

        private const int maxRetryAttempts = 1;
        private const int timeoutInSeconds = 120;

        #endregion

        #region Enums

        public enum LayoutOperations
        {
            AddElement,
            SaveElement,
            ClearLayout
        }


        #endregion

        #region Fields
        private bool disposedValue = false;
        private HttpClient? signalsHttpClient;
        private static volatile SignalsClientService? instance;
        private static readonly object threadLock = new object();
        private readonly AsyncPolicyWrap<HttpResponseMessage> signalsResilientPolicies;
        public Dictionary<string, string> dictLegacyMaterialsTables = new Dictionary<string, string>();
        #endregion

        #region Properties

        /// <summary>
        /// Gets the source tenant base address.
        /// </summary>
        public string? SourceTenantBaseAddress { get; private set; }

        /// <summary>
        /// Gets the source tenant bearer token.
        /// </summary>
        public string? SourceTenantBearerToken { get; private set; }

        /// <summary>
        /// Gets the target tenant base address.
        /// </summary>
        public string? TargetTenantBaseAddress { get; private set; }

        /// <summary>
        /// Gets the target tenant bearer token.
        /// </summary>
        public string? TargetTenantBearerToken { get; private set; }

        /// <summary>
        /// Gets or sets the cancellation token.
        /// </summary>
        private CancellationToken SignalsCancellationToken { get; set; }

        /// <summary>
        /// Gets or sets the instance unique identifier.
        /// </summary>
        private Guid InstanceId { get; set; }

        #endregion

        #region Data Initialization

        /// <summary>
        /// This class constructor.
        /// </summary>
        private SignalsClientService()
        {
            signalsHttpClient = new HttpClient();

            // Retry Policy
            var retryPolicy = Policy
                .HandleResult<HttpResponseMessage>(message => !message.IsSuccessStatusCode)
                .WaitAndRetryAsync(
                    // number of retries
                    retryCount: maxRetryAttempts,
                    // exponential backoff
                    sleepDurationProvider: retryAttempt => TimeSpan.FromSeconds(Math.Pow(2, retryAttempt)),
                    // on retry
                    onRetry: async (result, timeSpan, retryCount, context) =>
                    {
                        if (!result.Result.RequestMessage!.RequestUri.ToString().Contains("comments"))
                        {

                        }
                        string errr = await result.Result.Content.ReadAsStringAsync();
                        File.AppendAllLines(@"C:\temp\SignalsMigration\APIErrorLogs.txt", new string[] { result.Result.RequestMessage!.RequestUri + " - Error Description - " + errr });
                        if ((result.Result.RequestMessage.Method.ToString() == "DELETE" && result.Result.RequestMessage.ToString().Contains("reviews/close") == false) || result.Result.RequestMessage!.RequestUri.ToString().EndsWith("/comments") || errr.Contains("Failed to close"))
                        {

                        }
                        else
                        {
                            File.AppendAllLines(@"C:\temp\SignalsMigration\CreateExperimentsErrorLogs.txt", new string[] { result.Result.RequestMessage!.RequestUri + " - Error Description - " + errr });
                        }
                        Log.Debug($"Request {result.Result.RequestMessage!.RequestUri} failed with {result.Result.StatusCode}. Waiting {timeSpan} before next retry. Retry attempt {retryCount}");

                    });

            // TimeOut Policy
            var timeOutPolicy = Policy
                .TimeoutAsync(
                    timeoutInSeconds,
                    TimeoutStrategy.Optimistic,
                    (context, timeSpan, task) =>
                    {
                        Log.Debug($"Executing request but the execution timed out after {timeSpan.TotalSeconds} seconds.");
                        return task;
                    });

            // TimeoutPolicy as a timeout-per-try
            signalsResilientPolicies = retryPolicy.WrapAsync(timeOutPolicy);
        }

        /// <summary>
        /// This class destructor.
        /// </summary>
        ~SignalsClientService()
        {
            Dispose(false);
        }

        #endregion

        #region Public Methods

        public static SignalsClientService GetInstance(Guid instanceId,
                                                       string? sourceTenantBaseAddress,
                                                       string? sourceTenantBearerToken,
                                                       string? targetTenantBaseAddress,
                                                       string? targetTenantBearerToken,
                                                       CancellationToken? cancellationTokenSource)
        {
            if (instance == null)
            {
                lock (threadLock)
                {
                    instance ??= new SignalsClientService();
                }
            }

            instance.InstanceId = instanceId;
            instance.SourceTenantBaseAddress = sourceTenantBaseAddress;
            instance.SourceTenantBearerToken = sourceTenantBearerToken;
            instance.TargetTenantBaseAddress = targetTenantBaseAddress;
            instance.TargetTenantBearerToken = targetTenantBearerToken;
            instance.SignalsCancellationToken = cancellationTokenSource ?? CancellationToken.None;
            return instance;
        }

        #endregion

        #region Abstracts and Overrides

        #region ISignalsClient

        public async Task DeleteEntityAsync(ISNBEntity? entity)
        {
            if (entity != null && !string.IsNullOrWhiteSpace(entity.TargetTenantUniqueIdentifier))
            {
                var deleteEntity = await SignalsCommonHttpMethods.DeleteEntity(client: signalsHttpClient!,
                                                                               resilientPolicies: signalsResilientPolicies,
                                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                                                               bearerToken: TargetTenantBearerToken!,
                                                                               entityId: entity.TargetTenantUniqueIdentifier!,
                                                                               cancellationToken: SignalsCancellationToken);

                if (deleteEntity.Outcome == OutcomeType.Successful)
                {
                    entity.TargetTenantAttributes = null;
                    if (entity.ParentEntity != null && entity.ParentEntity is not SNBUser)
                        await RefreshEntityAttributesFromTargetTenant(entity.ParentEntity);
                }
                else
                {
                    Log.Warning($"Could not delete {entity.Name} ({entity.TargetTenantUniqueIdentifier}) from target tenant.");
                    await DELETEExperimentsWithTasksAsync(entity.TargetTenantUniqueIdentifier);
                }
            }
        }
        public async Task DeleteEntityApiKeyAsync(ISNBEntity? entity)
        {
            if (entity != null && !string.IsNullOrWhiteSpace(entity.TargetTenantUniqueIdentifier))
            {
                var deleteEntity = await SignalsCommonHttpMethods.DeleteEntityApiKey(client: signalsHttpClient!,
                                                                               resilientPolicies: signalsResilientPolicies,
                                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                                                               apikey: "OV57VUOUUJQN8AXKmSwUMhXtW0AK7X6BOXUh5itxm6MOhyBl7BwQljjgKKuWzvwzMTH+tA=="!,
                                                                               entityId: entity.TargetTenantUniqueIdentifier!,
                                                                               cancellationToken: SignalsCancellationToken);

                if (deleteEntity.Outcome == OutcomeType.Successful)
                {
                    entity.TargetTenantAttributes = null;
                    if (entity.ParentEntity != null && entity.ParentEntity is not SNBUser)
                        await RefreshEntityAttributesFromTargetTenant(entity.ParentEntity);
                }
                else
                {
                    Log.Warning($"Could not delete {entity.Name} ({entity.TargetTenantUniqueIdentifier}) from target tenant.");
                    await DELETEExperimentsWithTasksAsync(entity.TargetTenantUniqueIdentifier);
                }
            }
        }

        public async Task GetAllExperimentsByUserAsync(SNBUser? owner, bool isTemplate)
        {
            if (owner == null)
                return;

            int pageOffset = 0;
            int pageLimit = 100;
            int pageNumber = 1;
            int searchResultsCount = 0;

            while (true)
            {
                var getSourceTenantExperiments = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                             resilientPolicies: signalsResilientPolicies,
                                                                                             tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                             bearerToken: SourceTenantBearerToken!,
                                                                                             entityOwnerId: owner.SourceTenantUniqueIdentifier!,
                                                                                             entityParentId: null,
                                                                                             entityType: "experiment",
                                                                                             entityName: null,
                                                                                             sortKeyword: "name",
                                                                                             pageOffSet: pageOffset,
                                                                                             pagelimit: pageLimit,
                                                                                             cancellationToken: SignalsCancellationToken);
                if (getSourceTenantExperiments.Outcome == OutcomeType.Successful)
                {
                    string searchResults = await getSourceTenantExperiments.Result.Content.ReadAsStringAsync();

                    JsonObject? searchResultMetadata = SignalsJSONParsing.ExtractSearchMetadata(searchResults);
                    JsonArray? searchResultsData = SignalsJSONParsing.ExtractDataArray(searchResults);

                    if (searchResultsData != null && searchResultsData.Count > 0)
                    {
                        for (int currentItemIndex = 0; currentItemIndex < searchResultsData.Count; currentItemIndex++)
                        {
                            JsonObject currentItem = searchResultsData[currentItemIndex]!.AsObject();
                            if (currentItem != null && currentItem.ContainsKey("attributes") && currentItem.ContainsKey("relationships"))
                            {
                                JsonObject currentItemAttributes = currentItem["attributes"]!.AsObject();
                                await GetEntityByNameAsync(owner, "experiment", currentItemAttributes["name"]!.ToString(), isTemplate);
                            }
                        }
                    }
                    else
                    {
                        Log.Warning($"{owner.Name} has no experiments.");
                        break;
                    }

                    if (searchResultMetadata != null)
                    {
                        int totalResults = (int)searchResultMetadata["total"]!;
                        searchResultsCount += (int)searchResultMetadata["count"]!;

                        if (searchResultsCount == totalResults)
                            break;

                        pageOffset = pageLimit * pageNumber;
                        pageNumber++;
                    }
                    else
                        break; // Avoid Infinite Loop

                }
                else
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while search experiments in source tenant", getSourceTenantExperiments));
            }
        }

        public async Task GetAllJournalsByUserAsync(SNBUser? owner)
        {
            if (owner == null)
                return;

            int pageOffset = 0;
            int pageLimit = 100;
            int pageNumber = 1;
            int searchResultsCount = 0;

            while (true)
            {
                var getSourceTenantJournals = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                             resilientPolicies: signalsResilientPolicies,
                                                                                             tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                             bearerToken: SourceTenantBearerToken!,
                                                                                             entityOwnerId: owner.SourceTenantUniqueIdentifier!,
                                                                                             entityParentId: null,
                                                                                             entityType: "journal",
                                                                                             entityName: null,
                                                                                             sortKeyword: "name",
                                                                                             pageOffSet: pageOffset,
                                                                                             pagelimit: pageLimit,
                                                                                             cancellationToken: SignalsCancellationToken);
                if (getSourceTenantJournals.Outcome == OutcomeType.Successful)
                {
                    string searchResults = await getSourceTenantJournals.Result.Content.ReadAsStringAsync();

                    JsonObject? searchResultMetadata = SignalsJSONParsing.ExtractSearchMetadata(searchResults);
                    JsonArray? searchResultsData = SignalsJSONParsing.ExtractDataArray(searchResults);

                    if (searchResultsData != null && searchResultsData.Count > 0)
                    {
                        for (int currentItemIndex = 0; currentItemIndex < searchResultsData.Count; currentItemIndex++)
                        {
                            JsonObject currentItem = searchResultsData[currentItemIndex]!.AsObject();
                            if (currentItem != null && currentItem.ContainsKey("attributes") && currentItem.ContainsKey("relationships"))
                            {
                                JsonObject currentItemAttributes = currentItem["attributes"]!.AsObject();
                                await GetEntityByNameAsync(owner, "journal", currentItemAttributes["name"]!.ToString(), false);
                            }
                        }
                    }
                    else
                    {
                        Log.Warning($"{owner.Name} has no journals.");
                        break;
                    }

                    if (searchResultMetadata != null)
                    {
                        int totalResults = (int)searchResultMetadata["total"]!;
                        searchResultsCount += (int)searchResultMetadata["count"]!;

                        if (searchResultsCount == totalResults)
                            break;

                        pageOffset = pageLimit * pageNumber;
                        pageNumber++;
                    }
                    else
                        break; // Avoid Infinite Loop

                }
                else
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while search journal in source tenant", getSourceTenantJournals));
            }
        }

        /// <summary>
        /// Migrate comments associated with the experiment/journal
        /// </summary>
        /// <param name="entity"></param>
        /// <returns></returns>
        public async Task GetAllCommentsByExperimentAsync(ISNBEntity? entity)
        {
            if (entity == null)
                return;

            int pageOffset = 0;
            int pageLimit = 20;
            int pageNumber = 1;
            int commentsCount = 0;

            while (true)
            {
                //Get the comments of the experiment 
                var commentData = await SignalsCommonHttpMethods.GetComments(client: signalsHttpClient!,
                                                                                                    resilientPolicies: signalsResilientPolicies,
                                                                                                    tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                    bearerToken: SourceTenantBearerToken!,
                                                                                                    entityId: entity.SourceTenantUniqueIdentifier,
                                                                                                    pageOffSet: pageOffset,
                                                                                                    pagelimit: pageLimit,
                                                                                                    cancellationToken: SignalsCancellationToken);
                if (commentData.Outcome == OutcomeType.Successful)
                {
                    string comments = await commentData.Result.Content.ReadAsStringAsync();
                    if (string.IsNullOrEmpty(comments) || comments == "[]") return;
                    JsonNode commentNode = JsonNode.Parse(comments);
                    if (commentNode is JsonArray jarr)
                    {
                        foreach (var obj in jarr)
                        {
                            string cm = obj["comment"].ToString();
                            var commentEntity = await SignalsCommonHttpMethods.AddComment(client: signalsHttpClient!,
                                                                                            resilientPolicies: signalsResilientPolicies,
                                                                                            tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                            bearerToken: TargetTenantBearerToken!,
                                                                                            entityId: entity.TargetTenantUniqueIdentifier,
                                                                                            comment: cm,
                                                                                            cancellationToken: SignalsCancellationToken);
                            if (commentEntity.Outcome == OutcomeType.Successful)
                                Log.Information($"Added comment {commentEntity}");
                            else
                                Log.Error($"An error occurred while adding comment {commentEntity}");
                        }
                    }

                    if (!string.IsNullOrEmpty(comments) && comments != "[]")
                    {
                        try
                        {
                            if (commentNode["total"] == null)
                            {
                                break;
                            }
                        }
                        catch (Exception ex)
                        {
                            //Exit when no total node
                            break;
                        }
                        int totalResults = (int)commentNode["total"]!;
                        commentsCount += (int)commentNode["count"]!;

                        if (commentsCount == totalResults)
                            break;

                        pageOffset = pageLimit * pageNumber;
                        pageNumber++;
                    }
                    else
                        break; // Avoid Infinite Loop
                }
            }
        }

        public List<JsonObject>? GetNotebookHistoryAsync(string? sourceJournalID)
        {
            if (sourceJournalID == null)
            {
                return null;
            }
            List<JsonObject> journalHistory = GetNotebookHistoryAsync(sourceJournalID);
            return journalHistory;
        }

        public async Task<string> GetEntityByNameAsync(string entityName, string parentnametoLog)
        {
            string strRes = await SearchEntityByName(entityName, parentnametoLog);
            return strRes;
        }

        public async Task GetEntityByNameAsync(SNBUser? owner, string entityType, string entityName, bool isTemplate)
        {
            if (owner != null)
            {
                ISNBEntity? entity;

                if (string.Compare(entityType, "Journal", true) == 0)
                {
                    entity = await SearchJournalByName(owner, entityName);
                }
                else if (string.Compare(entityType, "Experiment", true) == 0)
                {
                    entity = await SearchExperimentByName(owner, entityName, isTemplate);
                }
                else
                {
                    entity = null;
                }

                if (entity == null)
                    Log.Warning($"Cannot find {entityType} '{entityName}' created by '{owner.Name}'");
            }
        }
        public async Task<ISNBEntity> GetEntityByNameAsync2(SNBUser? owner, string entityType, string entityName, bool isTemplate)
        {
            ISNBEntity? entity = null;
            if (owner != null)
            {


                if (string.Compare(entityType, "Journal", true) == 0)
                {
                    entity = await SearchJournalByName(owner, entityName);
                }
                else if (string.Compare(entityType, "Experiment", true) == 0)
                {
                    entity = await SearchExperimentByName(owner, entityName, isTemplate);
                }
                else
                {
                    entity = null;
                }

                if (entity == null)
                    Log.Warning($"Cannot find {entityType} '{entityName}' created by '{owner.Name}'");
            }
            return entity;
        }

        public async Task<string> GetEntityByIdAsync(string templateId)
        {
            if (!string.IsNullOrWhiteSpace(templateId))
            {

                var getTemplateDataFromSourceTenant = await SignalsCommonHttpMethods.GetEntity(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                        bearerToken: SourceTenantBearerToken!,
                                                                                                        entityId: templateId,
                                                                                                        cancellationToken: SignalsCancellationToken);

                if (getTemplateDataFromSourceTenant.Outcome == OutcomeType.Successful)
                {
                    var templateDate = JsonNode.Parse(await getTemplateDataFromSourceTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                    if (templateDate != null && templateDate is JsonObject jsonObject)
                    {
                        if (jsonObject.TryGetPropertyValue("name", out var eidNode))
                        {
                            return eidNode.ToString();
                        }
                    }
                }
                else
                {
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateId}' contents", getTemplateDataFromSourceTenant));
                }
            }
            else
                throw new InvalidOperationException("Template name is blank");
            return string.Empty;
        }
        public async Task<string> GetEntityByIdApikEyAsync(string templateId)
        {
            if (!string.IsNullOrWhiteSpace(templateId))
            {

                var getTemplateDataFromSourceTenant = await SignalsCommonHttpMethods.GetEntity(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                        bearerToken: SourceTenantBearerToken!,
                                                                                                        entityId: templateId,
                                                                                                        cancellationToken: SignalsCancellationToken);
                if (getTemplateDataFromSourceTenant.Outcome == OutcomeType.Failure)
                {
                    getTemplateDataFromSourceTenant = await SignalsCommonHttpMethods.GetEntityApiKey2(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                        bearerToken: "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg=="!,
                                                                                                        entityId: templateId,
                                                                                                        cancellationToken: SignalsCancellationToken);
                    if (getTemplateDataFromSourceTenant.Outcome == OutcomeType.Successful)
                    {
                        var templateDate = JsonNode.Parse(await getTemplateDataFromSourceTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                        if (templateDate != null && templateDate is JsonObject jsonObject)
                        {

                            return jsonObject["data"]["attributes"]["name"].ToString();

                        }
                    }
                    else
                    {
                        throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateId}' contents", getTemplateDataFromSourceTenant));
                    }
                }
                if (getTemplateDataFromSourceTenant.Outcome == OutcomeType.Successful)
                {
                    var templateDate = JsonNode.Parse(await getTemplateDataFromSourceTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                    if (templateDate != null && templateDate is JsonObject jsonObject)
                    {
                        if (jsonObject.TryGetPropertyValue("name", out var eidNode))
                        {
                            return eidNode.ToString();
                        }
                    }
                }
                else
                {
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateId}' contents", getTemplateDataFromSourceTenant));
                }
            }
            else
                throw new InvalidOperationException("Template name is blank");
            return string.Empty;
        }
        public async Task<SNBTemplate> GetTemplateMetadataByNameAsync(string? templateName, string? templateType)
        {
            if (!string.IsNullOrWhiteSpace(templateName))
            {
                var getTemplateMetadataFromTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                               resilientPolicies: signalsResilientPolicies,
                                                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                               bearerToken: TargetTenantBearerToken!,
                                                                                               entityOwnerId: null,
                                                                                               entityParentId: null,
                                                                                               entityType: templateType,
                                                                                               entityName: templateName,
                                                                                               isTemplate: true,
                                                                                               cancellationToken: SignalsCancellationToken);

                if (getTemplateMetadataFromTargetTenant.Outcome == OutcomeType.Successful)
                {
                    JsonObject? templateAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getTemplateMetadataFromTargetTenant.Result.Content.ReadAsStringAsync());

                    if (templateAttributesInTargetTenant != null)
                    {
                        var getTemplateDataFromTargetTenant = await SignalsCommonHttpMethods.GetEntityAttributes(client: signalsHttpClient!,
                                                                                                                resilientPolicies: signalsResilientPolicies,
                                                                                                                tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                bearerToken: TargetTenantBearerToken!,
                                                                                                                entityId: templateAttributesInTargetTenant!["eid"]!.ToString(),
                                                                                                                cancellationToken: SignalsCancellationToken);

                        if (getTemplateDataFromTargetTenant.Outcome == OutcomeType.Successful)
                        {
                            return SNBTemplate.CreateTemplate(null, JsonNode.Parse(await getTemplateDataFromTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject());
                        }
                        else
                        {
                            throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateName}' contents", getTemplateDataFromTargetTenant));
                        }
                    }
                    else
                        throw new InvalidOperationException($"An error occurred while retrieving '{templateName}' contents: Not Found");
                }
                else
                {
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateName}' contents", getTemplateMetadataFromTargetTenant));
                }
            }
            else
                throw new InvalidOperationException("Template name is blank");
        }
        public async Task<SNBTemplate> GetLibraryMetadataByNameAsync(string? templateName, string? templateType)
        {


            if (!string.IsNullOrWhiteSpace(templateName))
            {
                var getTemplateMetadataFromTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                               resilientPolicies: signalsResilientPolicies,
                                                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                               bearerToken: TargetTenantBearerToken!,
                                                                                               entityOwnerId: null,
                                                                                               entityParentId: null,
                                                                                               entityType: templateType,
                                                                                               entityName: templateName,
                                                                                               isTemplate: true,
                                                                                               cancellationToken: SignalsCancellationToken);

                if (getTemplateMetadataFromTargetTenant.Outcome == OutcomeType.Successful)
                {
                    JsonObject? templateAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getTemplateMetadataFromTargetTenant.Result.Content.ReadAsStringAsync());

                    if (templateAttributesInTargetTenant != null)
                    {
                        var getTemplateDataFromTargetTenant = await SignalsCommonHttpMethods.GetEntityAttributes(client: signalsHttpClient!,
                                                                                                                resilientPolicies: signalsResilientPolicies,
                                                                                                                tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                bearerToken: TargetTenantBearerToken!,
                                                                                                                entityId: templateAttributesInTargetTenant!["eid"]!.ToString(),
                                                                                                                cancellationToken: SignalsCancellationToken);

                        if (getTemplateDataFromTargetTenant.Outcome == OutcomeType.Successful)
                        {
                            return SNBTemplate.CreateTemplate(null, JsonNode.Parse(await getTemplateDataFromTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject());
                        }
                        else
                        {
                            throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateName}' contents", getTemplateDataFromTargetTenant));
                        }
                    }
                    else
                        throw new InvalidOperationException($"An error occurred while retrieving '{templateName}' contents: Not Found");
                }
                else
                {
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateName}' contents", getTemplateMetadataFromTargetTenant));
                }
            }
            else
                throw new InvalidOperationException("Template name is blank");
        }
        public async Task<string> GetTemplateFieldsByIdAsync(string? templateId)
        {


            if (!string.IsNullOrWhiteSpace(templateId))
            {
                var getTemplateMetadataFromTargetTenant = await SignalsCommonHttpMethods.GetTemplateFields(client: signalsHttpClient!,
                                                                                               resilientPolicies: signalsResilientPolicies,
                                                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                               bearerToken: TargetTenantBearerToken!,
                                                                                               entityId: templateId,
                                                                                               cancellationToken: SignalsCancellationToken);

                if (getTemplateMetadataFromTargetTenant.Outcome == OutcomeType.Successful)
                {
                    string? templateFields = await getTemplateMetadataFromTargetTenant.Result.Content.ReadAsStringAsync();

                    if (templateFields != null)
                    {

                        return templateFields;
                    }
                    else
                        throw new InvalidOperationException($"An error occurred while retrieving '{templateId}' fields: Not Found");
                }
                else
                {
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{templateId}' fields", getTemplateMetadataFromTargetTenant));
                }
            }
            else
                throw new InvalidOperationException("Template id is blank");
        }
        public async Task<SNBUser> GetUserAsync(string? email)
        {
            if (!string.IsNullOrWhiteSpace(email))
            {
                var getUserDataInSourceTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                  resilientPolicies: signalsResilientPolicies,
                                                                                                  tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                  bearerToken: SourceTenantBearerToken!,
                                                                                                  email: email,
                                                                                                  enabled: true,
                                                                                                  cancellationToken: SignalsCancellationToken);

                var getUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                  resilientPolicies: signalsResilientPolicies,
                                                                                                  tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                  bearerToken: TargetTenantBearerToken!,
                                                                                                  email: email,
                                                                                                  enabled: true,
                                                                                                  cancellationToken: SignalsCancellationToken);
                if (getUserDataInTargetTenant.FinalException != null)
                {
                    //if (getUserDataInTargetTenant.FinalException.Message.Contains("The SSL connection could not be established, see inner exception"))
                    //{
                    while (getUserDataInTargetTenant.Outcome == OutcomeType.Failure)
                    {
                        Thread.Sleep(8000);
                        getUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                                      tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                      bearerToken: TargetTenantBearerToken!,
                                                                                                      email: email,
                                                                                                      enabled: true,
                                                                                                      cancellationToken: SignalsCancellationToken);
                    }
                    //}
                }
                if (getUserDataInSourceTenant.Outcome == OutcomeType.Successful && getUserDataInTargetTenant.Outcome == OutcomeType.Successful)
                {
                    // Create a JsonNode DOM from a JSON string.
                    JsonObject? userAttributesInSourceTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInSourceTenant.Result.Content.ReadAsStringAsync());
                    JsonObject? userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInTargetTenant.Result.Content.ReadAsStringAsync());


                    if (userAttributesInTargetTenant == null)
                    {
                        //user either not exists on target or is inactive
                        getUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                                      tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                      bearerToken: TargetTenantBearerToken!,
                                                                                                      email: email,
                                                                                                      enabled: false,
                                                                                                      cancellationToken: SignalsCancellationToken);
                        userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInTargetTenant.Result.Content.ReadAsStringAsync());

                        if (userAttributesInTargetTenant != null)
                        {
                            Log.Information(email + " :id: " + userAttributesInTargetTenant["userId"].ToString() + " Inactive and Got activated");
                            File.AppendAllLines(@"C:\Temp\SignalsMigration\InactiveUsersActivatedOnTarget.txt", new List<string> { email + " :id: " + userAttributesInTargetTenant["userId"].ToString() + " Inactive and Got activated" });
                            string reactRes = await ServiceCalls.ServiceCalls.ReactivateUser(TargetTenantBaseAddress, TargetTenantBearerToken, userAttributesInTargetTenant["userId"].ToString());
                            if (reactRes.Contains("The SSL connection could not be established, see inner exception"))
                            {
                                Thread.Sleep(3000);
                                reactRes = await ServiceCalls.ServiceCalls.ReactivateUser(TargetTenantBaseAddress, TargetTenantBearerToken, userAttributesInTargetTenant["userId"].ToString());
                            }
                        }

                    }


                    if (userAttributesInSourceTenant == null)
                    {
                        getUserDataInSourceTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                          resilientPolicies: signalsResilientPolicies,
                                                                                                          tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                          bearerToken: SourceTenantBearerToken!,
                                                                                                          email: email,
                                                                                                          enabled: false,
                                                                                                          cancellationToken: SignalsCancellationToken);
                        if (getUserDataInSourceTenant.Outcome == OutcomeType.Successful)
                        {
                            // Create a JsonNode DOM from a JSON string.
                            userAttributesInSourceTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInSourceTenant.Result.Content.ReadAsStringAsync());
                            if (userAttributesInSourceTenant == null)
                            {
                                throw new InvalidOperationException($"Error while retrieving user information: Cannot find user with email {email}");
                            }
                        }
                    }

                    return SNBUser.CreateUser(userAttributesInSourceTenant, userAttributesInTargetTenant);
                }
                else
                {
                    SignalsCancellationToken.ThrowIfCancellationRequested();

                    StringBuilder errorMessage = new();
                    errorMessage.Append("Error while retrieving user information. ");

                    if (getUserDataInSourceTenant.Outcome == OutcomeType.Failure)
                    {
                        if (getUserDataInSourceTenant.FinalException != null)
                            errorMessage.Append("Source Tenant returned '" + getUserDataInSourceTenant.FinalException.Message + "'.");
                        if (getUserDataInSourceTenant.FinalHandledResult != null)
                            errorMessage.Append("Source Tenant returned '" + getUserDataInSourceTenant.FinalHandledResult.ReasonPhrase + "'.");
                    }

                    if (getUserDataInTargetTenant.Outcome == OutcomeType.Failure)
                    {
                        if (getUserDataInTargetTenant.FinalException != null)
                            errorMessage.Append("Target Tenant returned '" + getUserDataInTargetTenant.FinalException.Message + "'.");
                        if (getUserDataInTargetTenant.FinalHandledResult != null)
                            errorMessage.Append("Target Tenant returned '" + getUserDataInTargetTenant.FinalHandledResult.ReasonPhrase + "'.");
                    }

                    throw new InvalidOperationException(errorMessage.ToString());
                }
            }
            else
                throw new InvalidOperationException("Error while retrieving user information: Email is required.");
        }

        public async Task<JsonObject> GetUserById(string? userId, string tenantBaseAddress, string bearerToken)
        {
            if (!string.IsNullOrWhiteSpace(userId))
            {
                var getUserDataInSourceTenant = await SignalsCommonHttpMethods.GetUserInformationById(client: signalsHttpClient!,
                                                                                                  resilientPolicies: signalsResilientPolicies,
                                                                                                  tenantBaseAddress: tenantBaseAddress!,
                                                                                                  bearerToken: bearerToken!,
                                                                                                  userId: userId,
                                                                                                  cancellationToken: SignalsCancellationToken);

                if (getUserDataInSourceTenant.Outcome == OutcomeType.Successful)
                {
                    // Create a JsonNode DOM from a JSON string.
                    JsonObject? userInfo = JsonNode.Parse(await getUserDataInSourceTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                    if (userInfo != null)
                    {
                        JsonObject? userAttributes = userInfo["data"]["attributes"]!.AsObject();
                        return userAttributes;
                    }

                    return null;
                }

                else
                {
                    SignalsCancellationToken.ThrowIfCancellationRequested();

                    StringBuilder errorMessage = new();
                    errorMessage.Append("Error while retrieving user information. ");

                    if (getUserDataInSourceTenant.Outcome == OutcomeType.Failure)
                    {
                        if (getUserDataInSourceTenant.FinalException != null)
                            errorMessage.Append("Source Tenant returned '" + getUserDataInSourceTenant.FinalException.Message + "'.");
                        if (getUserDataInSourceTenant.FinalHandledResult != null)
                            errorMessage.Append("Source Tenant returned '" + getUserDataInSourceTenant.FinalHandledResult.ReasonPhrase + "'.");
                    }

                    throw new InvalidOperationException(errorMessage.ToString());
                }
            }
            else
                throw new InvalidOperationException("Error while retrieving user information: Id is required.");
        }
        public async Task SetTaskState(string taskid, string destination_taskContainer_id, string state, string digest)
        {
            //in the search query get all tasks and cancel them and delete them
            try
            {
                var r = await SignalsCommonHttpMethods.AssignStatus(resilientPolicies: signalsResilientPolicies,
                           TargetTenantBaseAddress, TargetTenantBearerToken, state, taskid, destination_taskContainer_id,
                           signalsHttpClient, cancellationToken: SignalsCancellationToken);
                if (r.Outcome == OutcomeType.Failure)
                {
                    string asd = await r.FinalHandledResult.Content.ReadAsStringAsync();
                }

                //var r = await SignalsCommonHttpMethods.AssignStatus(resilientPolicies: signalsResilientPolicies,
                //     TargetTenantBaseAddress, TargetTenantBearerToken, state, taskid, destination_taskContainer_id,
                //     signalsHttpClient, cancellationToken: SignalsCancellationToken);
            }
            catch (Exception ex)
            {

            }
        }

        public async Task SetTaskToDoState(string taskid, string destination_taskContainer_id, string state, string digest)
        {
            //in the search query get all tasks and cancel them and delete them
            try
            {
                var r = await SignalsCommonHttpMethods.AssignToDoStatus(resilientPolicies: signalsResilientPolicies,
                     TargetTenantBaseAddress, TargetTenantBearerToken, state, taskid, destination_taskContainer_id, digest,
                     signalsHttpClient, cancellationToken: SignalsCancellationToken);
                if (r.Outcome == OutcomeType.Failure)
                {
                    string asd = await r.FinalHandledResult.Content.ReadAsStringAsync();
                }

            }
            catch (Exception ex)
            {

            }
        }
        public async Task DELETEExperimentsWithTasksAsync(string eid)
        {
            Dictionary<string, string> dctHeaders = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
            string expJson = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + eid + "/children", dctHeaders, TargetTenantBearerToken, "token");
            JObject jsonNode = JObject.Parse(expJson);
            JObject tasksNode = new JObject();
            var repeat1 = jsonNode["data"].Children().ToList();
            int c = repeat1.Count;
            for (int i = 0; i < c; i++)
            {
                foreach (var j in jsonNode["data"].Children())
                {
                    if (j["id"].ToString().StartsWith("linkedTaskContainer:"))
                    {
                        string containerid = j["id"].ToString();
                        string tasksJson = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/tasks/todo/" + containerid + "/rows", dctHeaders, TargetTenantBearerToken, "token");
                        tasksNode = JObject.Parse(tasksJson);
                        string digest = j["attributes"]["digest"].ToString();
                        string r = await SignalsCommonHttpMethods.ReopenEntity(TargetTenantBaseAddress, TargetTenantBearerToken, eid);
                        foreach (var rrr in tasksNode["data"])
                        {
                            string task = rrr["id"].ToString();

                            string state = rrr["attributes"]["status"].ToString();
                            if (state.ToLower() == "in progress")
                            {
                                SetTaskToDoState(task, containerid, "unassign", digest);
                            }
                            else if (state == "completed")
                            {
                                SetTaskToDoState(task, containerid, "reopen", digest);
                                SetTaskToDoState(task, containerid, "unassign", digest);
                            }

                        }

                        string res = await DeleteEntity(TargetTenantBaseAddress, eid, TargetTenantBearerToken);
                        //break;
                    }
                    else if (j["id"].ToString().StartsWith("taskContainer:"))
                    {
                        string containerid = j["id"].ToString();
                        string tasksJson = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/tasks/tasksTable/" + containerid + "/rows", dctHeaders, TargetTenantBearerToken, "token");
                        tasksNode = JObject.Parse(tasksJson);
                        string digest = j["attributes"]["digest"].ToString();
                        string r = await SignalsCommonHttpMethods.ReopenEntity(TargetTenantBaseAddress, TargetTenantBearerToken, eid);
                        foreach (var rrr in tasksNode["data"])
                        {
                            string task = rrr["id"].ToString();

                            string state = rrr["attributes"]["status"].ToString();
                            try
                            {
                                string eidLinkedTask = "";
                                foreach (var cc in rrr["attributes"]["cells"])
                                {
                                    if (cc["key"].ToString() == "8")
                                    {
                                        eidLinkedTask = cc["value"].ToString();
                                    }
                                }
                                //var cell = rrr["attributes"]["cells"].Where(x => x["key"].ToString() == "5").ToList();
                                if (eidLinkedTask != "")//cell.Count > 0)
                                {
                                    //if (cell[0]["value"].ToString() != "")
                                    //{
                                    //string eidLinkedTask = rrr["attributes"]["cells"][5]["value"].ToString();
                                    expJson = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + eidLinkedTask + "/children", dctHeaders, TargetTenantBearerToken, "token");
                                    jsonNode = JObject.Parse(expJson);
                                    tasksNode = new JObject();
                                    repeat1 = jsonNode["data"].Children().ToList();
                                    c = repeat1.Count;
                                    for (int ii = 0; ii < c; ii++)
                                    {
                                        foreach (var jj in jsonNode["data"].Children())
                                        {
                                            if (jj["id"].ToString().StartsWith("linkedTaskContainer:"))
                                            {
                                                containerid = jj["id"].ToString();
                                                tasksJson = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/tasks/todo/" + containerid + "/rows", dctHeaders, TargetTenantBearerToken, "token");
                                                tasksNode = JObject.Parse(tasksJson);
                                                digest = jj["attributes"]["digest"].ToString();
                                                r = await SignalsCommonHttpMethods.ReopenEntity(TargetTenantBaseAddress, TargetTenantBearerToken, eidLinkedTask);
                                                foreach (var rrrr in tasksNode["data"])
                                                {
                                                    task = rrrr["id"].ToString();

                                                    state = rrrr["attributes"]["status"].ToString();
                                                    if (state.ToLower() == "in progress")
                                                    {
                                                        SetTaskToDoState(task, containerid, "unassign", digest);
                                                    }
                                                    else if (state == "completed")
                                                    {
                                                        SetTaskToDoState(task, containerid, "reopen", digest);
                                                        SetTaskToDoState(task, containerid, "unassign", digest);
                                                    }

                                                }

                                                string res = await DeleteEntity(TargetTenantBaseAddress, eidLinkedTask, TargetTenantBearerToken);
                                                if (res != "")
                                                {

                                                }
                                            }
                                        }
                                    }
                                    //}
                                }
                                string rw = await SignalsCommonHttpMethods.ReopenEntity(TargetTenantBaseAddress, TargetTenantBearerToken, eid);
                                SetTaskState(task, containerid, "cancel", digest);
                                string dels = await DeleteEntity(TargetTenantBaseAddress, task, TargetTenantBearerToken);
                                if (dels == "")
                                {

                                }
                                string del = await DeleteEntity(TargetTenantBaseAddress, eid, TargetTenantBearerToken);
                                if (del == "")
                                {

                                }
                            }
                            catch (Exception ex)
                            {

                            }
                        }
                    }
                }
            }

            string del1 = await DeleteEntity(TargetTenantBaseAddress, eid, TargetTenantBearerToken);


        }
        private static async Task<string> DeleteEntity(string tenant, string idTrg, string token)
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
                return null;
                throw ex;
            }
        }
        public async Task CopyEntityAsync(ISNBEntity? entity, ISNBEntity? template, Dictionary<string, string>? customFieldsValues, bool skipCreateExisting, bool addMissingObjects, bool overwrtieExperiments, bool createEmptyExps, bool skipLinks, Dictionary<string, string> userzkeyz, bool addHistory, bool isTemplate)
        {
            try
            {
                if (entity != null)
                {
                    if (addHistory)
                    {
                        try
                        {
                            await ReopenEntity(entity);
                        }
                        catch (Exception ex)
                        {

                        }
                        await CreateLegacyPageAndFiles(entity, addMissingObjects, overwrtieExperiments);
                        //string layout = "{\"data\": {\"type\": \"layoutPage\",\"attributes\": {\"name\": \"Data Migration\", \"index\": -1 }}}";
                        //string pagesJsonStr = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantUniqueIdentifier);
                        //JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
                        //var found = jsonPages["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == "Data Migration").ToList();
                        //if (found.Count > 0)
                        //{
                        //    await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Csv, $"{entity.Name}_History", @"C:\temp\Pesto2026\HistorySandbox\" + entity.Name + "_History.csv", TargetTenantBaseAddress, TargetTenantBearerToken);
                        //}
                        //else
                        //{
                        //    string pageName = "Data Migration";//srcpage["attributes"]["name"].ToString();                 
                        //    int index = -1;// jsonPages["data"].AsArray().Count;// Convert.ToInt32(srcpage["attributes"]["index"].ToString());
                        //    string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantUniqueIdentifier, pageName, index);
                        //    await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Csv, $"{entity.Name}_History", @"C:\temp\Pesto2026\HistorySandbox\" + entity.Name + "_History.csv", TargetTenantBaseAddress, TargetTenantBearerToken);

                        //     //string result = await UpdateEntityLocationAsync(TargetTenantBaseAddress, TargetTenantBearerToken, "uploadedResource:98cfc6e8-7d0b-4768-a0c1-5a24843725fb", "233decf9-d82c-450d-ba62-511f4d2ac4ef", Convert.ToInt32(1), "");


                        //}
                        await setSameState(entity);
                        return;
                    }
                    if (addMissingObjects)
                    {
                        try
                        {
                            await ReopenEntity(entity);
                        }
                        catch (Exception ex)
                        {

                        }
                    }
                    dictLegacyMaterialsTables.Clear();
                    //if (!skipCreateExisting)
                    // Step 1: Prepare entity attributes 
                    //{
                    if (!addMissingObjects)
                    {
                        PrepareEntityAttributesForTargetTenant(entity);
                    }
                    //}
                    //if (!skipCreateExisting)
                    // Step 2: Create empty entity
                    //{
                    await CreateEntity(entity, userzkeyz, template, customFieldsValues, null, null, null, skipCreateExisting, addMissingObjects, overwrtieExperiments, skipLinks, isTemplate);
                    //}

                    if (skipCreateExisting || addMissingObjects)
                    {// Step 3: Share experiment with user
                        try
                        {
                            if (!addMissingObjects)
                            {
                                await ShareExperimentOrJournalWithUser(entity);
                            }
                        }
                        catch
                        {

                        }
                        // Step 4: Copy Entity Contents from Source to Target
                        if (entity.TargetTenantUniqueIdentifier == null)
                        {
                            return;
                        }
                        await CopyContents(entity, skipCreateExisting, addMissingObjects, overwrtieExperiments, skipLinks);
                        //File.AppendAllLines(@"C:\temp\Pesto\FillExperimentsLogs.txt", new string[] { "Successfully Filled existing "+ entity.Name + " - "+ entity.SourceTenantAttributes["createdBy"]["userName"].ToString() });
                        //create new page for legacy materialsTables

                        //******************************************************************************************\\
                        //STOPPED HISTORY LEGACY DATA FOR THIS PHASE ONLY
                        if (!addMissingObjects)
                        {
                            if (!isTemplate)
                            {
                                await CreateLegacyPageAndFiles(entity, addMissingObjects, overwrtieExperiments);
                            }
                            //******************************************************************************************\\



                            dictLegacyMaterialsTables.Clear();
                            // Step 5: Copy Images Tags
                            try
                            {
                                await CopyImageTags(entity);
                            }
                            catch
                            {

                            }
                            // Step 6: Set Image Preview
                            await CopyImagePreviews(entity);
                            //return;
                            // Step 7: Generate and Attach Source Experiment History
                            //await GenerateSourceExperimentHistory(entity);
                            //Preserve the same state of the experiment as it is on prod
                            //Step 7: Review Entity
                            //await InReviewEntity(entity);
                            // Step 8: Close Entity
                            //await CloseEntity(entity);
                            //Step 9: copy notebook history
                            //await GetNotebookHistory(entity);


                        }
                        //STOPPED FOR TESTING ONLY

                        await setSameState(entity);
                        File.AppendAllLines(@"C:\temp\SignalsMigration\ExperimentsToValidate.txt", new string[] { entity.Name });
                        File.AppendAllLines(@"C:\temp\SignalsMigration\ExperimentsToValidateWithMail.txt", new string[] { entity.Name + "," + entity.SourceTenantAttributes["createdBy"]["userName"].ToString() });
                    }
                }
            }
            catch (Exception ex)
            {
                File.AppendAllLines(@"C:\temp\SignalsMigration\FillExperimentsLogs.txt", new string[] { " Failed Filling existing " + entity.Name + " - " + entity.SourceTenantAttributes["createdBy"]["userName"].ToString() });
            }
        }

        private async Task CreateLegacyPageAndFiles(ISNBEntity entity, bool addMissingObjects, bool overwrtieExperiments)
        {
            try
            {
                Dictionary<string, string> dctHeaders = new()
                {
                    { "content-type", "application/vnd.api+json" }
                                    };
                int offset = 0; int historyCount = 1;

                string temporaryFolder = @"C:\temp\Pesto2026\HistoryExport";// System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "History");

                if (!Directory.Exists(temporaryFolder))
                    Directory.CreateDirectory(temporaryFolder);

                string localFileName = @"C:\temp\Pesto2026\HistorySandbox\" + entity.Name + "_History.xlsx";// System.IO.Path.Combine(temporaryFolder,
                                                                                                            //string.Join("_", entity.Name!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + "_History.csv";
                if (File.Exists(localFileName))
                {
                    //    File.Delete(localFileName);
                }
                else
                {

                    //File.AppendAllLines(@"C:\temp\pesto2026\HistorySandbox\" + s + "_HistoryRevisions.csv", new string[] { "ExpName,RevisionId,action,Expid,ChildI,ChildName,description,createdAt,editedAt,type,ChildName2,Owner,Creator,Editor,reviewers,reason,statement" });
                    File.AppendAllLines(localFileName, new string[] { "user id,user mail,event,type,object,start time,end time" });

                    string expid = entity.SourceTenantUniqueIdentifier;// expobj["data"][0]["id"].ToString();
                    int count = 0;

                    string s = entity.Name;
                    List<string[]> listStrings = new List<string[]>();
                    listStrings.Add(new string[] { "Experiment", "Created Date", "Modified Date", "User", "Action", "Object", "Action Description", "Reason", "Statement" });
                    offset = 0; historyCount = 1;
                    int lastHistoryCount = 1;
                    while (lastHistoryCount > 0) // historyCount >= count)
                    {
                        //if (count >= historyCount)
                        //{
                        //    offset = offset + historyCount;
                        //}
                        string searchUrl = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + expid + "/history?depth=-1&page%5Boffset%5D=" + offset + "&page%5Blimit%5D=100";

                        var history = ServiceCalls.ServiceCalls.GetContentFromService(searchUrl, dctHeaders, SourceTenantBearerToken, "token").response;
                        if (history == null || history.Contains("The SSL connection could not be established, see inner exception"))
                        {
                            Thread.Sleep(3000);
                            history = ServiceCalls.ServiceCalls.GetContentFromService(searchUrl, dctHeaders, SourceTenantBearerToken, "token").response;
                        }

                        try
                        {
                            var hisotyobjs = JObject.Parse(history);
                            if (historyCount == 1 || offset > 0)
                            {
                                historyCount = hisotyobjs["data"].Children().Count();
                            }
                            lastHistoryCount = hisotyobjs["data"].Children().Count();
                            foreach (var obj in hisotyobjs["data"])
                            {
                                count = count + 1;
                                string id = obj["id"].ToString();
                                string action = obj["attributes"]["action"].ToString();




                                string revisionUrl = SourceTenantBaseAddress + "/api/rest/v1.0/history/revisions/" + id + "/entities/" + expid;

                                var revision = ServiceCalls.ServiceCalls.GetContentFromService(revisionUrl, dctHeaders, SourceTenantBearerToken, "token");

                                if (revision == null || revision.response.Contains("The SSL connection could not be established, see inner exception"))
                                {
                                    Thread.Sleep(3000);
                                    revision = ServiceCalls.ServiceCalls.GetContentFromService(revisionUrl, dctHeaders, SourceTenantBearerToken, "token");
                                }


                                var revisionobjs = JObject.Parse(revision.response);
                                //foreach (var obj2_ in revisionobjs["data"])
                                // {
                                var obj2 = (JToken)revisionobjs["data"]["attributes"];
                                string fileeid = obj2["eid"].ToString();
                                string fileename = obj2["name"].ToString();
                                string description = obj2["description"] == null ? "" : obj2["description"].ToString();
                                string createdAt = obj2["createdAt"] == null ? "" : obj2["createdAt"].ToString();
                                string editedAt = obj2["editedAt"] == null ? "" : obj2["editedAt"].ToString();
                                string type = obj2["type"].ToString();
                                string fieldsName = obj2["fields"]["Name"]["value"].ToString();
                                string createdby = revisionobjs["data"]["relationships"] == null || revisionobjs["data"]["relationships"]["createdBy"] == null ? "" : revisionobjs["data"]["relationships"]["createdBy"]["data"]["id"].ToString();
                                string editedby = "";
                                if (revisionobjs["data"]["relationships"] != null && revisionobjs["data"]["relationships"]["editedBy"] != null)
                                {
                                    editedby = revisionobjs["data"]["relationships"] == null ? "" : revisionobjs["data"]["relationships"]["editedBy"]["data"]["id"].ToString();
                                }

                                string owner = "";// revisionobjs["data"]["relationships"] == null ? "" : revisionobjs["data"]["relationships"]["owner"]["data"]["id"].ToString();


                                if (createdby == "" || action == "update-share" || action == "share")
                                {
                                    createdby = obj["relationships"] == null || obj["relationships"]["createdBy"] == null ? "" : obj["relationships"]["createdBy"]["data"]["id"].ToString();
                                }

                                string useremailCreator = "";
                                string useremailEditor = "";
                                string useremailowner = "";
                                if (revisionobjs["included"] != null)
                                {
                                    foreach (var obj3 in revisionobjs["included"])
                                    {
                                        if (obj3["type"].ToString() == "user" && obj3["id"].ToString() == createdby)
                                        {
                                            useremailCreator = obj3["attributes"]["userName"].ToString();
                                        }
                                        if (obj3["type"].ToString() == "user" && obj3["id"].ToString() == editedby)
                                        {
                                            useremailEditor = obj3["attributes"]["userName"].ToString();
                                        }
                                        if (obj3["type"].ToString() == "user" && obj3["id"].ToString() == owner)
                                        {
                                            useremailowner = obj3["attributes"]["userName"].ToString();
                                        }
                                    }
                                }

                                string _strAction = action;
                                if (useremailCreator == "" && createdby != "")
                                {
                                    int userid = 0;
                                    if (int.TryParse(createdby, out userid))
                                    {
                                        RespMessage json = new RespMessage();

                                        json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        var entityData = JObject.Parse(json.response);
                                        useremailCreator = entityData["data"]["attributes"]["userName"].ToString();
                                    }
                                }


                                if (action == "print")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";


                                    string _createdAt = obj["attributes"]["createdAt"].ToString();


                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    // obj["attributes"]["data"]["owners"]["userName"].ToString();
                                    int userid = 0;
                                    if (int.TryParse(createdby, out userid))
                                    {
                                        RespMessage json = new RespMessage();

                                        json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + createdby, dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        var entityData = JObject.Parse(json.response);
                                        useremailCreator = entityData["data"]["attributes"]["userName"].ToString();
                                    }
                                    string _owner = useremailCreator;
                                    if (createdAt == "")
                                    {
                                        createdAt = obj["attributes"]["createdAt"].ToString();
                                    }
                                    if (editedAt == "")
                                    {
                                        editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    }
                                    string strAction = "Printed Experiment " + s;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");


                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1; _strAction = strAction;
                                }
                                else
                                if (action == "close")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";

                                    string _createdAt = obj["attributes"]["createdAt"].ToString();


                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    //string sentence = "Signed Experiment " + s + " and invited " + reviewers + " as reviewers";

                                    string strAction = "Signed and closed Experiment " + s;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1; _strAction = strAction;
                                }
                                else
                                if (action == "share")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailCreator;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    //string sentence = "Signed Experiment " + s + " and invited " + reviewers + " as reviewers";

                                    string carRead = obj["attributes"]["data"]["canRead"].ToString();
                                    string isAdmin = obj["attributes"]["data"]["isAdmin"].ToString();
                                    string canWrite = obj["attributes"]["data"]["canWrite"].ToString();
                                    string hasFullControl = obj["attributes"]["data"]["hasFullControl"].ToString();
                                    string isTrashable = obj["attributes"]["data"]["isTrashable"].ToString();
                                    string isEditable = obj["attributes"]["data"]["isEditable"].ToString();
                                    string sharedRights = "";
                                    if (hasFullControl.ToLower() == "true")
                                    {
                                        sharedRights = "full control access";
                                    }
                                    else if (canWrite.ToLower() == "true")
                                    {
                                        sharedRights = "access to write";
                                    }
                                    else if (carRead.ToLower() == "true")
                                    {
                                        sharedRights = "read access";
                                    }

                                    string sharedWith = "";
                                    if (obj["attributes"]["data"]["group"] != null)
                                    {
                                        sharedWith = obj["attributes"]["data"]["group"]["name"].ToString();
                                    }
                                    else if (obj["attributes"]["data"]["user"] != null)
                                    {
                                        sharedWith = obj["attributes"]["data"]["user"]["firstName"] + " " + obj["attributes"]["data"]["user"]["lastName"];// obj["attributes"]["data"]["user"]["userName"].ToString();
                                    }

                                    string strAction = "Shared " + sharedRights + " on " + s + " to " + sharedWith;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else
                                if (action == "reopen")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    //string sentence = "Signed Experiment " + s + " and invited " + reviewers + " as reviewers";
                                    string strAction = "Reopened Experiment " + s;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else
                                if (action == "reject")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    if (obj["attributes"]["data"]["owners"] != null)
                                    {
                                        if (obj["attributes"]["data"]["owners"].Children().Count() > 0)
                                        {
                                            _owner = obj["attributes"]["data"]["owners"][0]["userName"].ToString();
                                        }
                                    }

                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                //if (reviewers == "")
                                                //{ reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                //else
                                                //{ reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }

                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["userName"].ToString() + " , " + reviewers; }
                                                _owner = reviewers;
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    //string sentence = "Signed Experiment " + s + " and invited " + reviewers + " as reviewers";
                                    string strAction = "Rejected review of Experiment " + s;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else
                                if (action == "edit")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                    string strAction = "Edited " + typeObj + " " + fieldsName;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else
                                if (action == "create")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    string strAction = "";
                                    if (obj2["type"].ToString() == "experiment" || fieldsName == s)
                                    {
                                        strAction = "Created Experiment " + fieldsName;
                                    }
                                    else
                                    {
                                        string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                        strAction = "Created " + typeObj + " " + fieldsName;

                                    }
                                    //string typeObj = GetTypeObjectSNB(obj["type"].ToString());
                                    //strAction = "Created " + typeObj + " " + fieldsName;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "edit-metadata")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }

                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    string strAction = "";
                                    if (obj2["type"].ToString() == "experiment" || fieldsName == s)
                                    {
                                        strAction = "Edited Properties of Experiment " + fieldsName;
                                    }
                                    else
                                    {
                                        string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                        strAction = "Edited Properties of " + typeObj + " " + fieldsName;

                                    }
                                    //string strAction = "Edited Properties of " + fieldsName;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "edit-layout")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    string strAction = "Edited layout of Experiment " + s;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "trash")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    //string _owner = useremailEditor;

                                    var jsontrashuser = ServiceCalls.ServiceCalls.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/users/" + obj["relationships"]["createdBy"]["data"]["id"].ToString(), dctHeaders, SourceTenantBearerToken, "token");
                                    var entityData = JObject.Parse(jsontrashuser.response);
                                    string _owner = entityData["data"]["attributes"]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "";
                                    if (obj2["type"].ToString() == "experiment" || fieldsName == s)
                                    {
                                        strAction = "Trashed Experiment " + fieldsName;
                                    }
                                    else
                                    {
                                        string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                        strAction = "Trashed " + typeObj + " " + fieldsName;

                                    }
                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    //string strAction = "Trashed " + fieldsName;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "copy")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    string strAction = "Created Experiment " + fieldsName + " from " + obj["attributes"]["data"]?["source"]?["name"]?.ToString();
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else
                                if (action == "accept")
                                {
                                    //edited by is the user who did the action
                                    //useremailEditor
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;


                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Accepted review of Experiment " + s;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "sign-and-add-reviewers")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Signed Experiment " + s + " and invited " + reviewers + " as reviewers";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }

                                else if (action == "update-link")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailCreator;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Updated link: " + s + " is related to " + obj["attributes"]["data"]["linked"]["name"].ToString();
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "create-link")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailCreator;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Created link: " + s + " is related to " + obj["attributes"]["data"]["linked"]["name"].ToString();
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "remove-link")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailCreator;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Removed link between " + s + " and " + obj["attributes"]["data"]["linked"]["name"].ToString();
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "update-share")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailCreator;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string carRead = obj["attributes"]["data"]["canRead"].ToString();
                                    string isAdmin = obj["attributes"]["data"]["isAdmin"].ToString();
                                    string canWrite = obj["attributes"]["data"]["canWrite"].ToString();
                                    string hasFullControl = obj["attributes"]["data"]["hasFullControl"].ToString();
                                    string isTrashable = obj["attributes"]["data"]["isTrashable"].ToString();
                                    string isEditable = obj["attributes"]["data"]["isEditable"].ToString();
                                    string sharedRights = "";
                                    if (hasFullControl.ToLower() == "true")
                                    {
                                        sharedRights = "full control";
                                    }
                                    else if (canWrite.ToLower() == "true")
                                    {
                                        sharedRights = "access to write";
                                    }
                                    else if (carRead.ToLower() == "true")
                                    {
                                        sharedRights = "read access";
                                    }

                                    string sharedWith = "";
                                    if (obj["attributes"]["data"]["group"] != null)
                                    {
                                        sharedWith = obj["attributes"]["data"]["group"]["name"].ToString();
                                    }
                                    else if (obj["attributes"]["data"]["user"] != null)
                                    {
                                        sharedWith = obj["attributes"]["data"]["user"]["firstName"] + " " + obj["attributes"]["data"]["user"]["lastName"];// obj["attributes"]["data"]["user"]["userName"].ToString();
                                    }

                                    string strAction = "Changed access to " + sharedRights + " on Experiment " + s + " for " + sharedWith;// obj["attributes"]["data"]["user"]["firstName"] + " " + obj["attributes"]["data"]["user"]["lastName"];
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "upload-preview")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                    string strAction = "Uploaded preview image for " + typeObj + " " + obj2["name"].ToString();
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "sign")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Signed Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "remove-share")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailCreator;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string carRead = obj["attributes"]["data"]["canRead"].ToString();
                                    string isAdmin = obj["attributes"]["data"]["isAdmin"].ToString();
                                    string canWrite = obj["attributes"]["data"]["canWrite"].ToString();
                                    string hasFullControl = obj["attributes"]["data"]["hasFullControl"].ToString();
                                    string isTrashable = obj["attributes"]["data"]["isTrashable"].ToString();
                                    string isEditable = obj["attributes"]["data"]["isEditable"].ToString();
                                    string sharedRights = "";
                                    if (hasFullControl.ToLower() == "true")
                                    {
                                        sharedRights = "full control";
                                    }
                                    else if (canWrite.ToLower() == "true")
                                    {
                                        sharedRights = "access to write";
                                    }
                                    else if (carRead.ToLower() == "true")
                                    {
                                        sharedRights = "read access";
                                    }

                                    string sharedWith = "";
                                    if (obj["attributes"]["data"]["group"] != null)
                                    {
                                        sharedWith = obj["attributes"]["data"]["group"]["name"].ToString();
                                    }
                                    else if (obj["attributes"]["data"]["user"] != null)
                                    {
                                        sharedWith = obj["attributes"]["data"]["user"]["firstName"] + " " + obj["attributes"]["data"]["user"]["lastName"];// obj["attributes"]["data"]["user"]["userName"].ToString();
                                    }

                                    string strAction = "Removed sharing access on Experiment " + s + " for " + sharedWith;// obj["attributes"]["data"]["user"]["firstName"] + " " + obj["attributes"]["data"]["user"]["lastName"];
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "change-reviewers")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Changed " + reviewers + " as reviewer for Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "revert")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                    string revertedTo = obj2["createdAt"].ToString();
                                    string nameObj = obj2["name"].ToString();
                                    string strAction = "Reverted " + typeObj + " " + nameObj + " to " + revertedTo;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "restore")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                    string nameObj = obj2["name"].ToString();
                                    string strAction = "Restored " + typeObj + " " + nameObj;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "replace")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string typeObj = GetTypeObjectSNB(obj2["type"].ToString());
                                    string nameObj = obj2["name"].ToString();
                                    string strAction = "Replaced " + typeObj + " " + nameObj + " with a new file";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "remove-preview")
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string statementaccept = "";
                                    string reasonaccept = "";
                                    string sentence = "Accepted review of Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;// obj["attributes"]["data"]["owners"][0]["userName"].ToString();

                                    if (obj["attributes"]["data"] != null)
                                    {


                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string typeObj = GetTypeObjectSNB(obj2["type"].ToString());

                                    string strAction = "Removed preview image for " + typeObj + " " + obj2["name"].ToString();
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "webdav_force_unlock")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";


                                    string _createdAt = obj["attributes"]["createdAt"].ToString();


                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    // obj["attributes"]["data"]["owners"]["userName"].ToString();
                                    //int userid = 0;
                                    string userid = obj["relationships"]["createdBy"]["data"]["id"].ToString();
                                    //if (int.TryParse(createdby, out userid))
                                    //{
                                    RespMessage json = new RespMessage();

                                    json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + userid, dctHeaders, TargetTenantBearerToken, "token");
                                    if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + userid, dctHeaders, TargetTenantBearerToken, "token");
                                    }
                                    if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + userid, dctHeaders, TargetTenantBearerToken, "token");
                                    }
                                    if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        json = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users/" + userid, dctHeaders, TargetTenantBearerToken, "token");
                                    }
                                    var entityData = JObject.Parse(json.response);
                                    useremailCreator = entityData["data"]["attributes"]["userName"].ToString();
                                    //}
                                    string _owner = useremailCreator;
                                    if (createdAt == "")
                                    {
                                        createdAt = obj["attributes"]["createdAt"].ToString();
                                    }
                                    if (editedAt == "")
                                    {
                                        editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    }
                                    string strAction = "Force Unlocked " + fileename;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    var duplicate = listStrings.Any(arr => arr.SequenceEqual(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") }));


                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else if (action == "void")
                                {
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString(); }
                                                else
                                                { reviewers = reviewers = rev["firstName"].ToString() + " " + rev["lastName"].ToString() + " , " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reasonaccept = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            statementaccept = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    string strAction = "Voided Experiment " + s;
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = useremailEditor;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;

                                }
                                else if (action == "refresh-definition-from-template")
                                {
                                    //count = count + 1;//empty
                                    string statementaccept = "";
                                    string reasonaccept = ""; string reviewers = "";
                                    string firstText = "";
                                    string secondText = "";


                                    string _createdAt = obj["attributes"]["createdAt"].ToString();


                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    // obj["attributes"]["data"]["owners"]["userName"].ToString();
                                    //int userid = 0;
                                    string userid = obj["relationships"]["createdBy"]["data"]["id"].ToString();
                                    //if (int.TryParse(createdby, out userid))
                                    //{
                                    //RespMessage json = new RespMessage();

                                    //json = ServiceCalls.GetContentFromService(url + "/api/rest/v1.0/users/" + userid, dctHeaders11, token, "token");
                                    //if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                    //{
                                    //    json = ServiceCalls.GetContentFromService(url + "/api/rest/v1.0/users/" + userid, dctHeaders11, token, "token");
                                    //}
                                    //if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                    //{
                                    //    json = ServiceCalls.GetContentFromService(url + "/api/rest/v1.0/users/" + userid, dctHeaders11, token, "token");
                                    //}
                                    //if (json == null || json.response.Contains("The SSL connection could not be established, see inner exception"))
                                    //{
                                    //    json = ServiceCalls.GetContentFromService(url + "/api/rest/v1.0/users/" + userid, dctHeaders11, token, "token");
                                    //}
                                    //var entityData = JObject.Parse(json.response);
                                    //useremailCreator = entityData["data"]["attributes"]["userName"].ToString();
                                    //}
                                    string _owner = useremailEditor;
                                    if (createdAt == "")
                                    {
                                        createdAt = obj["attributes"]["createdAt"].ToString();
                                    }
                                    if (editedAt == "")
                                    {
                                        editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    }
                                    string strAction = "Updated the definition of " + fileename;
                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    var duplicate = listStrings.Any(arr => arr.SequenceEqual(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") }));


                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    _strAction = strAction;
                                }
                                else
                                {
                                    string firstText = "";
                                    string secondText = "";
                                    string reviewers = ""; string reason = ""; string statement = "";
                                    string _createdAt = obj["attributes"]["createdAt"].ToString();
                                    string _editedAt = obj["attributes"]["modifiedAt"].ToString();
                                    string _owner = obj["attributes"]["data"]["owners"]["userName"].ToString();// obj["attributes"]["data"]["owners"]["userName"].ToString();
                                    if (obj["attributes"]["data"] != null)
                                    {
                                        if (obj["attributes"]["data"]["reviewers"] != null)
                                        {
                                            foreach (var rev in obj["attributes"]["data"]["reviewers"])
                                            {
                                                if (reviewers == "")
                                                { reviewers = rev["userName"].ToString(); }
                                                else
                                                { reviewers = rev["userName"].ToString() + " - " + reviewers; }
                                            }
                                        }

                                        if (obj["attributes"]["data"]["reason"] != null)
                                        {
                                            firstText = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            reason = obj["attributes"]["data"]["reason"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }

                                        if (obj["attributes"]["data"]["statement"] != null)
                                        {
                                            secondText = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                            statement = obj["attributes"]["data"]["statement"].ToString().Replace(",", ";").Replace("\r\n", "").Replace("\n", "").Replace("\"", "'");
                                        }
                                    }
                                    // string userUrl = url + "/api/rest/v1.0/users/" + createdby;
                                    //get user mail from source tenant
                                    //var userjson = ServiceCalls.PostContentToServiceQuery(userUrl, dctHeaders11, jsonsearch, null, token);
                                    //var user = JObject.Parse(userjson);
                                    //string useremail = user["data"]["attributes"]["email"].ToString();
                                    string strAction = action;

                                    var _createdAt1 = DateTimeOffset.Parse(_createdAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var _editedAt1 = DateTimeOffset.Parse(_editedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal).ToString("yyyy-MM-ddTHH:mm:ssZ");

                                    listStrings.Add(new string[] { s, _createdAt1, _editedAt1, _owner, action, fileename, strAction, firstText, secondText.Replace(",", " ") });
                                    count = count + 1;
                                    //File.AppendAllLines(@"C:\temp\pesto2026\HistorySandbox\" + s + "_HistoryRevisions.csv", new string[] { s + "," + id + "," + action + "," + expid + "," + fileeid + "," + fileename + "," + description.Replace(",", ";") + "," + createdAt + "," + editedAt + "," + type + "," + fieldsName + "," + useremailowner + "," + useremailCreator + "," + useremailEditor + "," + reviewers + "," + reason + "," + statement });
                                    _strAction = strAction;

                                }
                                //File.AppendAllLines(@"C:\temp\pesto2026\HistorySandbox24feb\" + s + "_History.csv", new string[] { createdby + "," + useremailCreator + "," + action + "," + type + "," + fileename + "," + createdAt + "," + editedAt });
                                //     }




                            }
                        }
                        catch (Exception ex)
                        {

                        }
                        if (lastHistoryCount == 0)
                        {
                        }
                        else
                        {
                            historyCount = listStrings.Count - 1;
                            offset = listStrings.Count - 1;
                        }

                    }


                    //string[] strings = File.ReadAllLines(@"C:\temp\pesto2026\HistorySandbox\" + s + "_HistoryNew.csv");

                    //foreach(string ss in strings)
                    //{
                    //    listStrings.Add(new string[] { ss });
                    //}
                    //listStrings.Add(strings);
                    System.Data.DataTable dtmerged = ToDataTable(listStrings);
                    using (var workbook = new XLWorkbook())
                    {
                        var worksheet = workbook.Worksheets.Add("Sheet1");
                        worksheet.Cell(1, 1).InsertTable(dtmerged);
                        workbook.SaveAs($@"C:\temp\pesto2026\HistorySandbox\" + s + "_History.xlsx");
                    }
                }
                localFileName = $@"C:\temp\pesto2026\HistorySandbox\" + entity.Name + "_History.xlsx";
                string layout = "{\"data\": {\"type\": \"layoutPage\",\"attributes\": {\"name\": \"Data Migration\", \"index\": -1 }}}";
                string pagesJsonStr = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantUniqueIdentifier);
                JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
                var found = jsonPages["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == "Data Migration").ToList();
                if (found.Count > 0)
                {
                    await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Excel, $"{entity.Name}_History", localFileName, TargetTenantBaseAddress, TargetTenantBearerToken);
                }
                else
                {
                    string pageName = "Data Migration";//srcpage["attributes"]["name"].ToString();                 
                    int index = -1;// jsonPages["data"].AsArray().Count;// Convert.ToInt32(srcpage["attributes"]["index"].ToString());
                    string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantUniqueIdentifier, pageName, index);
                    await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Excel, $"{entity.Name}_History", localFileName, TargetTenantBaseAddress, TargetTenantBearerToken);

                }





            }
            catch (Exception ex)
            {
                await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Csv, $"{entity.Name}_History", @"C:\temp\Pesto2026\HistorySandbox\" + entity.Name + "_History.csv", TargetTenantBaseAddress, TargetTenantBearerToken);
            }


















            //bool pageCreated = false;
            //if (entity is not SNBJournal && entity is not SNBJournalContent && dictLegacyMaterialsTables.Count > 0)
            //{
            //    string pagesJsonStr = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, entity.SourceTenantAttributes["eid"].ToString());
            //    JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
            //    string pageName = "Legacy Files";//srcpage["attributes"]["name"].ToString();                 
            //    int index = jsonPages["data"].AsArray().Count;// Convert.ToInt32(srcpage["attributes"]["index"].ToString());
            //    string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageName, index);
            //    pageCreated = true;
            //    foreach (string materialId in dictLegacyMaterialsTables.Keys)
            //    {
            //        bool attach = true;
            //        string materialTableName;
            //        dictLegacyMaterialsTables.TryGetValue(materialId, out materialTableName);
            //        string csvcontent = await GetApiRequestAsync(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + materialId + "/export", SourceTenantBearerToken);
            //        string localContentsFilePath = System.IO.Path.GetTempFileName() + ".csv";
            //        if (materialId.Contains("task") || materialId.Contains("linkedTaskContainer"))
            //        {
            //            try
            //            {
            //                var res = await SignalsCommonHttpMethods.GetTaskContainerData(this.signalsHttpClient, signalsResilientPolicies, SourceTenantBaseAddress, SourceTenantBearerToken, materialId);
            //                csvcontent = res.Result.Content.ReadAsStringAsync().Result;
            //                JsonToCsv.Convert(csvcontent, localContentsFilePath);
            //            }
            //            catch (Exception ex)
            //            {
            //                if (csvcontent.Contains("data\":[]"))
            //                {
            //                    dictLegacyMaterialsTables.Remove(materialId);
            //                }
            //                Log.Error($"Error converting task json to csv: {ex.Message}");
            //                attach = false;
            //            }
            //        }
            //        else
            //        {
            //            using (StreamWriter sw = new StreamWriter(localContentsFilePath))
            //            {
            //                sw.Write(csvcontent);
            //            }
            //        }
            //        //File.WriteAllText(localContentsFilePath, csvcontent);
            //        if (attach) { 
            //            await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Csv, materialTableName + " - Legacy", localContentsFilePath, TargetTenantBaseAddress, TargetTenantBearerToken); 
            //        }
            //    }
            //    dictLegacyMaterialsTables.Clear();
            //}

            //if (addMissingObjects)
            //{
            //    return;
            //}
            //if (!pageCreated)
            //{
            //    string pagesJsonStr = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, entity.SourceTenantAttributes["eid"].ToString());
            //    JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
            //    string pageName = "Legacy Files";//srcpage["attributes"]["name"].ToString();                 
            //    int index = jsonPages["data"].AsArray().Count;// Convert.ToInt32(srcpage["attributes"]["index"].ToString());
            //    string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageName, index);

            //}

            //if (entity != null && entity is SNBExperiment experiment  )
            //{


            //        var getHistoryPDF = await SignalsCommonHttpMethods.GetEntityHistoryPDFWithAPIKey(client: signalsHttpClient!,
            //                                                                               resilientPolicies: signalsResilientPolicies,
            //                                                                               tenantBaseAddress: SourceTenantBaseAddress!,
            //                                                                               apikey: "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg=="!,
            //                                                                               experiment.SourceTenantUniqueIdentifier,
            //                                                                               cancellationToken: SignalsCancellationToken);
            //    if (getHistoryPDF.Outcome == OutcomeType.Successful)
            //    {
            //        string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "History");

            //        if (!Directory.Exists(temporaryFolder))
            //            Directory.CreateDirectory(temporaryFolder);

            //        string localFileName = System.IO.Path.Combine(temporaryFolder,
            //                                            string.Join("_", experiment.SourceTenantUniqueIdentifier!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + "_history.pdf";
            //        if (File.Exists(localFileName))
            //        { File.Delete(localFileName); }
            //        using (var downloadFileContents = await getHistoryPDF.Result.Content.ReadAsStreamAsync())
            //        {
            //            using FileStream fs = new(localFileName, FileMode.Create, FileAccess.Write);
            //            await downloadFileContents.CopyToAsync(fs);
            //            fs.Close();
            //        }
            //        await AttachFileToEntity(entity.TargetTenantUniqueIdentifier, SignalsFieldTypes.Pdf, $"{experiment.SourceTenantAttributes!["name"]}_History", localFileName, TargetTenantBaseAddress, TargetTenantBearerToken);
            //        //string uuid = await UploadFieldContents(SignalsFieldTypes.Pdf, $"{experiment.SourceTenantAttributes!["name"]}_History", localFileName, "application/pdf");
            //        //JsonObject attributes = new()
            //        //{
            //        //    { "type", SignalsFieldTypes.Pdf },
            //        //    { "name", $"{experiment.SourceTenantAttributes!["name"]}_History" },
            //        //    { "contents_uuid", uuid },
            //        //    { "layout", new JsonObject() { ["id"] = Guid.NewGuid().ToString() }.ToJsonString() }
            //        //};

            //        //var historyPdfField = SNBContent.CreateContent(experiment, attributes, attributes);
            //        //await UpdateEntityLayout(LayoutOperations.AddElement, historyPdfField, "Experiment History");
            //        //await CreateEntity(historyPdfField);
            //        //await UpdateEntityLayout(LayoutOperations.SaveElement, historyPdfField, "Experiment History");
            //        //await RefreshEntityAttributesFromTargetTenant(experiment);
            //    }
            //}

        }
        public static string GetTypeObjectSNB(string typein)
        {
            string typeObj = typein;
            if (typein == "grid")
            {
                typeObj = "Table";
            }
            else if (typein == "presentation")
            {
                typeObj = "PowerPoint";
            }
            else if (typein == "viewonly")
            {
                typeObj = "Word";
            }
            else if (typein == "text")
            {
                typeObj = "Text";
            }
            else if (typein == "imageResource")
            {
                typeObj = "Image";
            }
            else if (typein == "excel")
            {
                typeObj = "Excel";
            }
            else if (typein == "uploadedResource")
            {
                typeObj = "Uploaded File";
            }
            else if (typein == "pdf")
            { typeObj = "PDF"; }
            else if (typein == "chemicalDrawing")
            {
                typeObj = "Chemical Drawing";
            }
            else
            {

            }
            return typeObj;
        }

        public static System.Data.DataTable ToDataTable(List<string[]> rows, bool hasHeaders = true)
        {
            System.Data.DataTable dt = new System.Data.DataTable();
            if (rows == null || rows.Count == 0)
                return dt;

            int startRow = 1;
            string cols = "Experiment,Created Date,Modified Date,User,Action,Object,Action Description,Reason,Statement";

            int columnCount = rows[0].Length;// [0].TrimStart('"').TrimEnd('"').Split(new string[] { "," }, StringSplitOptions.RemoveEmptyEntries).ToList().Count;// list[0].Length;
            var l = rows[0];// [0].TrimStart('"').TrimEnd('"').Split(new string[] { "," }, StringSplitOptions.RemoveEmptyEntries).ToList();
            for (int i = 0; i < columnCount; i++)
            {
                string columnName = hasHeaders ? l[i] : $"Column{i + 1}";
                dt.Columns.Add(columnName);
            }


            for (int i = startRow; i < rows.Count; i++)
            {
                try
                {
                    int c = rows[i].Count();

                    dt.Rows.Add(rows[i]);
                }
                catch (Exception ex)
                {
                    string s = ex.Message;
                }
            }
            return dt;
        }

        private async Task setSameState(ISNBEntity entity)
        {
            try
            {
                //get source state
                if (!entity.SourceTenantAttributes.ContainsKey("state"))
                {
                    return;
                }
                string srcState = entity.SourceTenantAttributes["state"].ToString();
                if (srcState.ToLower() == "closed")
                {
                    // Step 8: Close Entity
                    await CloseEntity(entity);
                }
                else if (srcState.ToLower() == "approved")
                {

                }
                //else if (srcState.ToLower() == "reviewed")
                //{
                //    await InReviewEntity(entity);
                //}
                else if (srcState.ToLower() == "active")
                {

                }
                else if (srcState.ToLower() == "reopened")
                {

                }
            }
            catch (Exception ex)
            {
                //skip for testing only
            }
        }
        #endregion

        #region IDisposable

        void Dispose(bool disposing)
        {
            if (!disposedValue)
            {
                if (disposing)
                {
                    if (signalsHttpClient != null)
                        signalsHttpClient.Dispose();
                }

                instance = null;
                signalsHttpClient = null;
                disposedValue = true;
            }
        }

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        #endregion

        #endregion

        #region Helper Methods
        public static async Task<string> UpdateEntityLocationAsync(string baseUrl, string token, string entityId, string pageId, int index, string digest)

        {
            var endpoint = $"/api/rest/v1.0/entities/{entityId}/layout/location?digest=" + digest + "&force=true";
            if (digest == "")
            {
                endpoint = $"/api/rest/v1.0/entities/{entityId}/layout/location?force=true";
            }
            var url = $"{baseUrl}{endpoint}";
            // Create the payload
            string payload = "{\"data\":{\"type\":\"layoutLocation\",\"attributes\":{\"pageId\":\"" + pageId + "\",\"index\": " + index + "}}}";
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");

                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    string layout = "{\"data\": {\"type\": \"layoutLocation\",\"attributes\": {\"pageId\": \"" + pageId + "\",\"index\": " + index + "} } }";
                    // Make the Get request
                    var content = new StringContent(layout, Encoding.UTF8, "application/vnd.api+json");

                    var response = await client.PutAsync(url, content);

                    //check if page has less objects
                    string res = response.Content.ReadAsStringAsync().Result;
                    if (res.ToLower().Contains("page index(" + index + ") is out of the bound"))
                    {
                        var res2 = await UpdateEntityLocationAsync(baseUrl, token, entityId, pageId, index - 1, digest);

                        return res2;
                    }
                    return res;

                }
                catch (Exception ex)
                {

                    return ex.Message;
                }
            }
        }

        public static async Task<string> UpdateEntityLocationApiAsync(string baseUrl, string token, string entityId, string pageId, int index, string digest)

        {
            var endpoint = $"/api/rest/v1.0/entities/{entityId}/layout/location?digest=" + digest + "&force=true";
            var url = $"{baseUrl}{endpoint}";
            // Create the payload
            string payload = "{\"data\":{\"type\":\"layoutLocation\",\"attributes\":{\"pageId\":\"" + pageId + "\",\"index\": " + index + "}}}";
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Add("x-api-key", token);
                try
                {
                    string layout = "{\"data\": {\"type\": \"layoutLocation\",\"attributes\": {\"pageId\": \"" + pageId + "\",\"index\": " + index + "} } }";
                    // Make the Get request
                    var content = new StringContent(layout, Encoding.UTF8, "application/vnd.api+json");

                    var response = await client.PutAsync(url, content);//, content);
                    return response.Content.ReadAsStringAsync().Result;

                }
                catch (Exception ex)
                {
                    return ex.Message;
                }
            }
        }

        private async Task CloseEntity(ISNBEntity? entity)
        {
            if (entity != null && entity is SNBExperiment experiment)
            {
                // Find the entry where "state" exists
                var stateEntry = entity.SourceTenantAttributes?.FirstOrDefault(attr => attr.Key == "state");
                string stateValue = "";
                if (stateEntry.HasValue)
                {
                    var stateValueNode = stateEntry.Value.Value;
                    stateValue = stateValueNode?.ToString();
                }

                if (stateValue == "closed")
                {
                    var closeEntity = await SignalsCommonHttpMethods.CloseEntity(client: signalsHttpClient!,
                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                 experiment.TargetTenantUniqueIdentifier!,
                                                                                 "Selective Import/Export",
                                                                                 cancellationToken: SignalsCancellationToken);
                    if (closeEntity.Outcome == OutcomeType.Failure)
                        throw new InvalidOperationException(await ParseErrorMessage("An error occurred while closing entity in target tenant", closeEntity));

                    // Refresh entity => keep digest up to date.
                }
                await RefreshEntityAttributesFromTargetTenant(experiment);
            }
        }
        private async Task ReopenEntity(ISNBEntity? entity)
        {
            if (entity != null && entity is SNBExperiment experiment)
            {
                // Find the entry where "state" exists
                var stateEntry = entity.SourceTenantAttributes?.FirstOrDefault(attr => attr.Key == "state");
                string stateValue = "";
                if (stateEntry.HasValue)
                {
                    var stateValueNode = stateEntry.Value.Value;
                    stateValue = stateValueNode?.ToString();
                }

                if (stateValue != "open")
                {
                    var closeEntity = await SignalsCommonHttpMethods.ReopenEntity(client: signalsHttpClient!,
                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                 experiment.TargetTenantUniqueIdentifier!,
                                                                                 "Selective Import/Export",
                                                                                 cancellationToken: SignalsCancellationToken);
                    if (closeEntity.Outcome == OutcomeType.Failure)
                        throw new InvalidOperationException(await ParseErrorMessage("An error occurred while closing entity in target tenant", closeEntity));

                    // Refresh entity => keep digest up to date.
                }
                await RefreshEntityAttributesFromTargetTenant(experiment);
            }
        }
        private async Task InReviewEntity(ISNBEntity? entity)
        {
            if (entity != null && entity is SNBExperiment experiment)
            {
                // Find the entry where "state" exists
                var stateEntry = entity.SourceTenantAttributes?.FirstOrDefault(attr => attr.Key == "state");
                string stateValue = "";
                if (stateEntry.HasValue)
                {
                    var stateValueNode = stateEntry.Value.Value;
                    stateValue = stateValueNode?.ToString();
                }

                if (stateValue == "in_review")
                {
                    //Get the reviews inf of the experiment to get the user
                    var reviewData = await SignalsCommonHttpMethods.GetReviewEntity(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                        bearerToken: SourceTenantBearerToken!,
                                                                                                        entityId: entity.SourceTenantUniqueIdentifier,
                                                                                                        cancellationToken: SignalsCancellationToken);
                    if (reviewData.Outcome == OutcomeType.Successful)
                    {
                        JsonObject? responseContent = JsonNode.Parse(await reviewData.Result.Content.ReadAsStringAsync())!.AsObject();
                        if (responseContent != null)
                        {
                            JsonArray reviewersArray = responseContent["reviewers"]!.AsArray();
                            JsonNode userNode = reviewersArray[0]!["user"]!;

                            // Deserialize the "user" node into the SNBUserAttributes class
                            SNBUserAttributes user = userNode.Deserialize<SNBUserAttributes>();


                            var getUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                                 email: user.email,
                                                                                                 enabled: true,
                                                                                                 cancellationToken: SignalsCancellationToken);
                            if (getUserDataInTargetTenant.Outcome == OutcomeType.Successful)
                            {
                                string rawContent = await getUserDataInTargetTenant.Result.Content.ReadAsStringAsync();
                                // Create a JsonNode DOM from a JSON string.
                                JsonObject? userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInTargetTenant.Result.Content.ReadAsStringAsync());

                                user = userAttributesInTargetTenant.Deserialize<SNBUserAttributes>();
                                if (user != null)
                                {
                                    string userJson = System.Text.Json.JsonSerializer.Serialize(user);

                                    // Construct the payload
                                    var payload = $@" {{
                                                    ""reason"": """",
                                                    ""reviewers"": [{userJson}]
                                                }}";
                                    var reviewEntity = await SignalsCommonHttpMethods.InReviewEntity(client: signalsHttpClient!,
                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                                 experiment.TargetTenantUniqueIdentifier!,
                                                                                                 payload,
                                                                                                 cancellationToken: SignalsCancellationToken);
                                    if (!reviewEntity.IsSuccessStatusCode)
                                    {
                                        throw new InvalidOperationException($"Error (Status Code: {(int)reviewEntity.StatusCode} - {reviewEntity.ReasonPhrase})");

                                    }
                                }
                                else
                                {
                                    throw new InvalidOperationException("The user that needs to be associated does not exist.");

                                }
                            }

                        }
                    }

                    // Refresh entity => keep digest up to date.
                }
                await RefreshEntityAttributesFromTargetTenant(experiment);
            }
        }

        private async Task CopyContents(ISNBEntity? entity, bool skipCreateExisting, bool addMissingObjects, bool overwrtieExperiments, bool skipLinks)
        {
            if (entity != null && entity.SourceTenantAttributes != null && entity.TargetTenantAttributes != null)
            {
                //cache target pages
                Dictionary<string, string> dctSourcePageIdIndex = new Dictionary<string, string>();
                Dictionary<string, string> dctSourcePageIdNames = new Dictionary<string, string>();
                Dictionary<string, string> dctTargetPageIdIndex = new Dictionary<string, string>();
                Dictionary<string, string> dctTargetPageIdNames = new Dictionary<string, string>();
                Dictionary<string, string> dctSourcePageNameIndexId = new Dictionary<string, string>();
                Dictionary<string, string> dctTargetChildNameId = new Dictionary<string, string>();
                Dictionary<string, string> dctChildNamePage = new Dictionary<string, string>();
                Dictionary<string, string> dctChildNameIndex = new Dictionary<string, string>();
                Dictionary<string, string> dctTargetPageNameIndexId = new Dictionary<string, string>();

                List<string> targetPages = new List<string>();
                Dictionary<string, string> targetPagesDct = new Dictionary<string, string>();
                Dictionary<string, string> sourcePages = new Dictionary<string, string>();
                Dictionary<string, string> childrenIndexes = new Dictionary<string, string>();
                List<string> listPageChildzIndexes = new List<string>();
                List<string> listSrcPages = new List<string>();
                if (entity is SNBExperiment experiment)
                {
                    //add empty pages to keep the same structure
                    string pagesJsonStr = "";
                    try
                    {
                        pagesJsonStr = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, entity.SourceTenantAttributes["eid"].ToString());
                        JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
                        string pagesTrgJson = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString());
                        JsonNode jsonNodeTrgPages = JsonNode.Parse(pagesTrgJson);
                        var listTrgPages = jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["name"].ToString()).ToList();
                        targetPages = listTrgPages;
                        bool exist = false;
                        string maintargetpage = targetPages[0];
                        var lst = jsonPages["data"].AsArray().ToList().Where(x => x["attributes"]["name"].ToString() == listTrgPages[0]).ToList();
                        string pageslayout = "{\"pages\":[";//],\"elements\":[]}";
                        foreach (JsonObject srcpage in jsonPages["data"].AsArray())
                        {
                            string pageName = srcpage["attributes"]["name"].ToString();
                            if (maintargetpage == pageName)
                            {
                                exist = true;
                            }
                            if (!listTrgPages.Contains(pageName))
                            {
                                string id = srcpage["attributes"]["id"].ToString();
                                int index = Convert.ToInt32(srcpage["attributes"]["index"].ToString());
                                sourcePages.Add(pageName, index.ToString());
                                listSrcPages.Add(pageName + "_" + index);
                                dctSourcePageIdNames.Add(id, pageName.ToString());
                                dctSourcePageIdIndex.Add(id, index.ToString());
                                dctSourcePageNameIndexId.Add(pageName + "###" + index, id);
                                if (index == 0)
                                {
                                    string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageName, index);
                                    JObject trgpage = JObject.Parse(newPage);

                                    string trgPageId = trgpage["data"]["attributes"]["id"].ToString();

                                    dctTargetPageIdIndex.Add(trgPageId, index.ToString());
                                    dctTargetPageIdNames.Add(trgPageId, pageName);
                                    dctTargetPageNameIndexId.Add(pageName + "###" + index.ToString(), trgPageId);
                                    //add this page then delete the next additional page
                                    if (!exist)
                                    {
                                        Dictionary<string, string> dctHeaders = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
                                        try
                                        {
                                            var del = ServiceCalls.ServiceCalls.DeleteMaterialRow(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + experiment.TargetTenantUniqueIdentifier + "/layout/pages/" + jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["id"].ToString()).ToList()[0] + "?force=true", dctHeaders, TargetTenantBearerToken, "token");
                                        }
                                        catch { }
                                    }
                                }
                     
                            }
                            else
                            {
                                string id = srcpage["attributes"]["id"].ToString();
                                int index = Convert.ToInt32(srcpage["attributes"]["index"].ToString());
                                sourcePages.Add(pageName, index.ToString());
                                listSrcPages.Add(pageName + "_" + index);
                                dctSourcePageIdIndex.Add(id, index.ToString());
                                dctSourcePageNameIndexId.Add(pageName + "###" + index, id);
                                string trgPageId = jsonNodeTrgPages["data"][0]["id"].ToString();
                                dctTargetPageIdIndex.Add(trgPageId, index.ToString());
                                dctTargetPageIdNames.Add(trgPageId, pageName);
                                dctTargetPageNameIndexId.Add(pageName + "###" + index.ToString(), trgPageId);
                                pageslayout = pageslayout + "{\"id\":\"" + trgPageId + "\",\"name\":\"" + pageName + "\",\"elements\":[]}";
                            }
                        }
                        if (!exist)
                        {
                            Dictionary<string, string> dctHeaders = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
                            try
                            {
                                var del = ServiceCalls.ServiceCalls.DeleteMaterialRow(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + experiment.TargetTenantUniqueIdentifier + "/layout/pages/" + jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["id"].ToString()).ToList()[0] + "?force=true", dctHeaders, TargetTenantBearerToken, "token");
                            }
                            catch { }
                        }
                        
                    }
                    catch (Exception ex)
                    {
                        //if error in UI in source
                        Log.Error($"Error getting pages info from source tenant : {ex.Message}");

                    }
                    //sample tables list to fix location later
                    List<string> sampleTables = new List<string>();
                    List<string> jsonsChildzTarget = new List<string>();
                    //JsonArray jsonsChildzTarget = new JsonArray();
                    if (addMissingObjects)
                    {
                        var getContentsFromNewlyCreatedExperiment = await SignalsCommonHttpMethods.GetEntityContents(client: signalsHttpClient!,
                                                                                                                             resilientPolicies: signalsResilientPolicies,
                                                                                                                             tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                             bearerToken: TargetTenantBearerToken!,
                                                                                                                             entityId: entity.TargetTenantUniqueIdentifier,
                                                                                                                             cancellationToken: SignalsCancellationToken);
                        if (getContentsFromNewlyCreatedExperiment.FinalHandledResult != null && getContentsFromNewlyCreatedExperiment.FinalHandledResult.StatusCode == HttpStatusCode.NotFound)
                        {
                            return;
                        }
                        JsonArray experimentFields = JsonNode.Parse(await getContentsFromNewlyCreatedExperiment.Result.Content.ReadAsStringAsync())!.AsArray();
                        foreach (var obj in experimentFields)
                        {
                            jsonsChildzTarget.Add(obj.AsObject()["name"].ToString());
                        }
                    }

 
                    // Step 1: For each field
                    foreach (SNBContent currentField in experiment.Fields)
                    {
                        //create page on target
                        string pageidSrc = GetFieldPageIDInSourceTenant(currentField);
                        string pageNameSrc = GetFieldPageNameInSourceTenant(currentField);
                        string pageIndexSrc = "0";
                        dctSourcePageIdIndex.TryGetValue(pageidSrc, out pageIndexSrc);
                        string trgPageId = "";
                        //create page  if not exist on target
                        if (!dctTargetPageNameIndexId.ContainsKey(pageNameSrc + "###" + pageIndexSrc))
                        {
                            while (dctTargetPageNameIndexId.Count < Convert.ToInt32(pageIndexSrc))
                            {
                                string emptypageindex = dctTargetPageNameIndexId.Count.ToString();
                                string emptypagename = dctSourcePageIdNames[dctSourcePageIdIndex.Keys.ToList()[Convert.ToInt32(emptypageindex)]];
                                string emptyPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), emptypagename, Convert.ToInt32(emptypageindex));
                                if (emptyPage.Contains("error"))
                                {
                                    Thread.Sleep(3000);
                                    emptyPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), emptypagename, Convert.ToInt32(emptypageindex));
                                }
                                if (emptyPage.Contains("error"))
                                {
                                    Thread.Sleep(3000);
                                    emptyPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), emptypagename, Convert.ToInt32(emptypageindex));
                                }
                                if (emptyPage.Contains("error"))
                                {
                                    Thread.Sleep(3000);
                                    emptyPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), emptypagename, Convert.ToInt32(emptypageindex));
                                }
                                if (emptyPage.Contains("error"))
                                {
                                    Thread.Sleep(3000);
                                    emptyPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), emptypagename, Convert.ToInt32(emptypageindex));
                                }
                                if (emptyPage.Contains("error"))
                                {
                                    Thread.Sleep(3000);
                                    emptyPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), emptypagename, Convert.ToInt32(emptypageindex));
                                }
                                JObject trgpageempty = JObject.Parse(emptyPage);

                                trgPageId = trgpageempty["data"]["attributes"]["id"].ToString();


                                dctTargetPageIdIndex.Add(trgPageId, trgpageempty["data"]["attributes"]["index"].ToString());
                                dctTargetPageIdNames.Add(trgPageId, emptypagename);
                                dctTargetPageNameIndexId.Add(emptypagename + "###" + emptypageindex, trgPageId);
                            }
                            string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageNameSrc, Convert.ToInt32(pageIndexSrc));
                            if (newPage.Contains("error"))
                            {
                                Thread.Sleep(3000);
                                newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageNameSrc, Convert.ToInt32(pageIndexSrc));
                            }
                            if (newPage.Contains("error"))
                            {
                                Thread.Sleep(3000);
                                newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageNameSrc, Convert.ToInt32(pageIndexSrc));
                            }
                            if (newPage.Contains("error"))
                            {
                                Thread.Sleep(3000);
                                newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageNameSrc, Convert.ToInt32(pageIndexSrc));
                            }
                            if (newPage.Contains("error"))
                            {
                                Thread.Sleep(3000);
                                newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageNameSrc, Convert.ToInt32(pageIndexSrc));
                            }
                            if (newPage.Contains("error"))
                            {
                                Thread.Sleep(3000);
                                newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageNameSrc, Convert.ToInt32(pageIndexSrc));
                            }
                            JObject trgpage = JObject.Parse(newPage);

                            trgPageId = trgpage["data"]["attributes"]["id"].ToString();


                            dctTargetPageIdIndex.Add(trgPageId, trgpage["data"]["attributes"]["index"].ToString());
                            dctTargetPageIdNames.Add(trgPageId, pageNameSrc);
                            dctTargetPageNameIndexId.Add(pageNameSrc + "###" + pageIndexSrc, trgPageId);


                        }
                        if (trgPageId == "")
                        {
                            dctTargetPageNameIndexId.TryGetValue(pageNameSrc + "###" + pageIndexSrc, out trgPageId);
                        }

                        string srcChildIndex = await GetLocationIndexAsync(SourceTenantBaseAddress, SourceTenantBearerToken, currentField.SourceTenantUniqueIdentifier);
                        JsonNode jsonChildIndexNode = JsonNode.Parse(srcChildIndex);
                        string childIndex = jsonChildIndexNode["data"]["attributes"]["index"].ToString();
                        childrenIndexes.Add(currentField.Name, childIndex);
                        listPageChildzIndexes.Add(currentField.Name + "," + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc);


                        dctChildNameIndex.Add(currentField.Name, childIndex);
                        dctChildNamePage.Add(currentField.Name, trgPageId);

                        //objectsToRelocate.Add(entityId + "," + pageId + "," + newIndex + "," + digest);
                        bool objectExistOnTarget = false;
                        if (addMissingObjects)
                        {
                            if (jsonsChildzTarget.Contains(currentField.Name))
                            // Step 1.0: Refresh the parent entity before each creation => keep digest up to date.
                            //await RefreshEntityAttributesFromTargetTenant(experiment);
                            { continue; }
                        }
                        // if the field is not "materialsTable"
                        if (!currentField.SourceTenantUniqueIdentifier.Contains("materialsTable"))
                        {
                            // Step 1.1 Create entity attributes for target tenant.
                            PrepareEntityAttributesForTargetTenant(currentField);

                            if (currentField.TargetTenantAttributes["type"].ToString() == "samplesContainer")
                            {
                                string pageid = GetFieldPageIDInSourceTenant(currentField);
                                string pageName = GetFieldPageNameInSourceTenant(currentField);
                                string response = await CreateSample(currentField, experiment);
                                // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                await RefreshEntityAttributesFromTargetTenant(experiment);
                                if (!response.Contains("Fields is not supported for chemical samples"))
                                {
                                    JsonNode jsonNode = JsonNode.Parse(response);
                                    var listSampleContainer = jsonNode.AsObject()["data"]["relationships"]["ancestors"]["data"].AsArray().Where(x => x["id"].ToString().Contains("samplesContainer")).ToList();
                                    string link = listSampleContainer[0]["meta"]["links"]["self"].ToString();

                                    string samplesContainerId = listSampleContainer[0]["id"].ToString();
                                    if (!sampleTables.Contains(samplesContainerId))
                                    {
                                        var resp = await FetchEntityAsync(link, TargetTenantBearerToken);
                                        JsonNode responseSamplesContainer = JsonNode.Parse(resp);
                                        string digest = responseSamplesContainer["data"]["attributes"]["digest"].ToString();// jsonNode["data"]["attributes"]["digest"].ToString();
                                        string srcSampleId = (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();
                                        sampleTables.Add(samplesContainerId + "," + pageName + "," + srcSampleId + "," + digest);
                                    }
                                }
                            }
                            //lit
                            else if (currentField.TargetTenantAttributes["type"].ToString() == "taskContainer")
                            {
                                string task_container_id = Convert.ToString(currentField.SourceTenantAttributes["eid"]);
                                var task_container_data = await SignalsCommonHttpMethods.GetTaskContainerData(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       task_container_id: task_container_id,
                                                                                                       cancellationToken: SignalsCancellationToken);
                                if (task_container_data.Outcome == OutcomeType.Successful)
                                {
                                    //add as legacy csv
                                    dictLegacyMaterialsTables.Add(task_container_id, currentField.SourceTenantAttributes["name"]!.ToString());

                                    JsonNode srctaskcontainerjnode = JsonNode.Parse(await task_container_data.Result.Content.ReadAsStringAsync())!.AsObject();
                                    string destination_taskContainer_id = string.Empty;
                                    string destination_taskContainer_name = string.Empty;
                                    foreach (JsonObject task in srctaskcontainerjnode.AsObject()["data"].AsArray())
                                    {
                                        string task_Id = task["id"].ToString();
                                        JsonNode cells = task["attributes"]["cells"];

                                        var task_data = await SignalsCommonHttpMethods.GetTaskData(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       taskId: task_Id,
                                                                                                       cancellationToken: SignalsCancellationToken);

                                        JsonNode tasknode = JsonNode.Parse(await task_data.Result.Content.ReadAsStringAsync())!.AsObject();
                                        var data = JsonConvert.DeserializeObject<IDictionary<string, object>>(tasknode["data"].ToString());
                                        var attributes = data.ContainsKey("attributes") ? ((JObject)(data["attributes"])).ToObject<Dictionary<string, object>>() : new Dictionary<string, object>();
                                        var relationships = data.ContainsKey("relationships") ? ((JObject)(data["relationships"])).ToObject<Dictionary<string, object>>() : new Dictionary<string, object>();

                                        var template = relationships.ContainsKey("template") ? ((JObject)relationships["template"]).ToObject<Dictionary<string, object>>() : null;
                                        var templateId = template != null ? ((JObject)template["data"]).ToObject<Dictionary<string, object>>()["id"] : null;
                                        string templateIdDev = await SignalsCommonHttpMethods.GetTemplate(signalsHttpClient, SourceTenantBaseAddress,
                                                            SourceTenantBearerToken, TargetTenantBaseAddress, TargetTenantBearerToken, templateId.ToString(),
                                                              signalsResilientPolicies, SignalsCancellationToken);

                                        var res = await SignalsCommonHttpMethods.GetTemplateByName(signalsHttpClient!,
                                                                                             TargetTenantBaseAddress, TargetTenantBearerToken, templateIdDev, SignalsCancellationToken,
                                                                                             signalsResilientPolicies);

                                        JsonNode tnode = JsonNode.Parse(await res.Result.Content.ReadAsStringAsync())!.AsObject();
                                        if (tnode["data"].ToString() == "[]")
                                        {
                                            //handle null template then fetch systemtemplate
                                            template = relationships.ContainsKey("systemTemplate") ? ((JObject)relationships["systemTemplate"]).ToObject<Dictionary<string, object>>() : null;
                                            templateId = template != null ? ((JObject)template["data"]).ToObject<Dictionary<string, object>>()["id"] : null;
                                            templateIdDev = await SignalsCommonHttpMethods.GetTemplate(signalsHttpClient, SourceTenantBaseAddress,
                                                               SourceTenantBearerToken, TargetTenantBaseAddress, TargetTenantBearerToken, templateId.ToString(),
                                                                 signalsResilientPolicies, SignalsCancellationToken);

                                            res = await SignalsCommonHttpMethods.GetTemplateByName(signalsHttpClient!,
                                                                                                TargetTenantBaseAddress, TargetTenantBearerToken, templateIdDev, SignalsCancellationToken,
                                                                                                signalsResilientPolicies);

                                            tnode = JsonNode.Parse(await res.Result.Content.ReadAsStringAsync())!.AsObject();
                                        }
                                        PolicyResult<HttpResponseMessage> create_task = null;
                                        if (destination_taskContainer_id == "")
                                        {
                                            string pageid = ""; string index = "-1";
                                            if (dctChildNamePage != null)
                                            {
                                                pageid = dctChildNamePage[entity.Name];
                                            }
                                            if (dctChildNameIndex != null)
                                            {
                                                index = dctChildNameIndex[entity.Name];
                                            }
                                            create_task = await SignalsCommonHttpMethods.CreateTask(client: signalsHttpClient!,
                                                                                                          resilientPolicies: signalsResilientPolicies,
                                                                                                          tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                          bearerToken: SourceTenantBearerToken!,
                                                                                                          targetBaseAddress: TargetTenantBaseAddress,
                                                                                                          targetBearerToken: TargetTenantBearerToken,
                                                                                                          data: data,
                                                                                                          experiment.TargetTenantUniqueIdentifier,
                                                                                                          cancellationToken: SignalsCancellationToken,
                                                                                                          templateIdDev: tnode["data"][0]["id"].ToString(), pageid,index);
                                            if (create_task.Result is not null)
                                            {
                                                JsonNode taskdetailsnode = JsonNode.Parse(await create_task.Result.Content.ReadAsStringAsync())!.AsObject();
                                                foreach (JsonObject item in taskdetailsnode["included"].AsArray())
                                                {
                                                    if (item["id"].ToString().Contains("taskContainer"))
                                                    {
                                                        destination_taskContainer_id = item["id"].ToString();
                                                        destination_taskContainer_name = item["attributes"]["name"].ToString();
                                                        break;
                                                    }
                                                }
                                            }
                                        }
                                        else
                                        {
                                            try
                                            {
                                                string pageid = ""; string index = "-1";
                                                if (dctChildNamePage != null)
                                                {
                                                    pageid = dctChildNamePage[entity.Name];
                                                }
                                                if (dctChildNameIndex != null)
                                                {
                                                    index = dctChildNameIndex[entity.Name];
                                                }
                                                create_task = await SignalsCommonHttpMethods.CreateTask(client: signalsHttpClient!,
                                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                                 tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                                 bearerToken: SourceTenantBearerToken!,
                                                                                                                 targetBaseAddress: TargetTenantBaseAddress,
                                                                                                                 targetBearerToken: TargetTenantBearerToken,
                                                                                                                 data: data,
                                                                                                                 destination_taskContainer_id,
                                                                                                                 cancellationToken: SignalsCancellationToken,
                                                                                                                 templateIdDev: tnode["data"][0]["id"].ToString());
                                            }
                                            catch (Exception ex)
                                            {
                                                Log.Error($"Error creating task in destination tenant: {data}", ex.Message);
                                            }
                                        }
                                        JsonNode taskdetails1node = JsonNode.Parse(await create_task.Result.Content.ReadAsStringAsync())!.AsObject();
                                        string new_task_id = taskdetails1node["data"]["id"].ToString();
                                        var task_properties = await SignalsCommonHttpMethods.GetTaskEntityProperties(signalsHttpClient, resilientPolicies: signalsResilientPolicies, SourceTenantBaseAddress, SourceTenantBearerToken,
                                            task_Id, cancellationToken: SignalsCancellationToken);

                                        string newMatId = destination_taskContainer_id;
                                        string digest1 = taskdetails1node["data"]["attributes"]["digest"].ToString();
                                        string srcMatId = task_container_id;// (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();
                                        string pagename = GetFieldPageNameInSourceTenant(currentField);
                                        string pagedata = newMatId + "," + pagename + "," + srcMatId + "," + digest1;
                                        if (!sampleTables.Contains(pagedata))
                                        { sampleTables.Add(pagedata); }
                                        JsonNode task_propertiesnode = JsonNode.Parse(await task_properties.Result.Content.ReadAsStringAsync())!.AsObject();
                                        string assignedgroupFieldkey = null;
                                        string status = null;
                                        string analystFieldkey = ""; string analystkey = ""; string assignedgroupkey = "";
                                        JsonObject gpObj = new JsonObject(); string asn_grp = ""; string grpeid = "";
                                        string analystSrcMail = null;
                                        foreach (var item in task_propertiesnode["data"].AsArray())
                                        {
                                            if (item["attributes"]["name"].ToString().Equals("Analyst") && item["attributes"]["content"] != null)
                                            {
                                                if (item["attributes"]["content"].ToString() != "{}")
                                                {
                                                    analystSrcMail = item["attributes"]["content"]["value"]["email"].ToString();
                                                    analystFieldkey = item["id"].ToString();
                                                    analystkey = item["attributes"]["key"] != null ? item["attributes"]["key"].ToString() : item["attributes"]["content"]["userInfo"]["data"]["id"].ToString();
                                                }
                                            }
                                            else if (item["attributes"]["name"].ToString().Equals("Assigned Group") && item["attributes"]["content"] != null)
                                            {
                                                assignedgroupFieldkey = item["id"].ToString();
                                                assignedgroupkey = item["attributes"]["key"] != null ? item["attributes"]["key"].ToString() : (item["attributes"]["content"].ToString() != "{}" ? (item["attributes"]["content"]["userGroup"]["data"] != null ? item["attributes"]["content"]["userGroup"]["data"]["id"].ToString() : item["attributes"]["content"]["userGroup"]["eid"].ToString()) : "");
                                                asn_grp = item["attributes"]["content"]["userGroup"] != null ? item["attributes"]["content"]["userGroup"]["name"].ToString() : "";
                                            }
                                        }

                                        // Assign Status
                                        string targetTaskState = taskdetails1node["data"]["attributes"]["fields"]["Status"]["value"].ToString();
                                        if (targetTaskState == "New")
                                        {
                                            //submit then set the next state
                                            var submit_task = await SignalsCommonHttpMethods.AssignStatus(resilientPolicies: signalsResilientPolicies,
                                                 TargetTenantBaseAddress, TargetTenantBearerToken, "submit", new_task_id, destination_taskContainer_id,
                                                 signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                        }
                                        string nextState = "submit";

                                        //get target task properties
                                        var target_task_properties = await SignalsCommonHttpMethods.GetTaskEntityProperties(signalsHttpClient, resilientPolicies: signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken,
                                            new_task_id, cancellationToken: SignalsCancellationToken);
                                        JsonNode target_task_propertiesnode = JsonNode.Parse(await target_task_properties.Result.Content.ReadAsStringAsync())!.AsObject();

                                        // Here updated the rows of the Task table to set the info including legacy info                                       
                                        // 
                                        string reqComment = string.Empty, analystComment = "", taskidkey = "", legcreator = string.Empty, legacyname = string.Empty, RequiredBy = string.Empty; string srcCreatorKey = "";
                                        string legacyCreator = "";
                                        string srclegacyNamKey = "", srcreqcommentKey = "", srcRequiredByKey = string.Empty, srcanalystcommentKey = "";
                                        // Extract property keys with LINQ
                                        var propertyDict = target_task_propertiesnode["data"]
                                            .AsArray()
                                            .OfType<JsonObject>()
                                            .Where(o => o["attributes"]?["name"] != null)
                                            .ToDictionary(
                                                o => o["attributes"]["name"].ToString().ToLower(),
                                                o => o["attributes"]["id"].ToString()
                                            );

                                        // Assign keys
                                        propertyDict.TryGetValue("task id", out taskidkey);
                                        propertyDict.TryGetValue("requestor comment", out srcreqcommentKey);
                                        propertyDict.TryGetValue("analyst comment", out srcanalystcommentKey);
                                        propertyDict.TryGetValue("required by", out srcRequiredByKey);
                                        propertyDict.TryGetValue("creator", out srcCreatorKey);
                                        // Extract cell values
                                        var cellDict = cells
                                            .AsArray()
                                            .OfType<JsonObject>()
                                            .Where(o => o["key"] != null)
                                            .ToDictionary(
                                                o => o["key"].ToString(),
                                                o => o
                                            );

                                        // Assign values
                                        if (srcanalystcommentKey != null && cellDict.TryGetValue(srcanalystcommentKey, out var analystCommentObj))
                                            analystComment = analystCommentObj["value"].ToString();

                                        if (srcreqcommentKey != null && cellDict.TryGetValue(srcreqcommentKey, out var reqCommentObj))
                                            reqComment = reqCommentObj["value"].ToString();

                                        if (taskidkey != null && cellDict.TryGetValue(taskidkey, out var legacyObj))
                                            legacyname = legacyObj["display"].ToString();

                                        if (srcRequiredByKey != null && cellDict.TryGetValue(srcRequiredByKey, out var requiredByObj))
                                            RequiredBy = requiredByObj["value"].ToString();

                                        if (srcCreatorKey != null && cellDict.TryGetValue(srcCreatorKey, out var creatorObj))
                                            legacyCreator = creatorObj["value"]["firstName"].ToString() + " " + creatorObj["value"]["lastName"].ToString();// creatorObj["value"].ToString();
                                        // Second set of keys (case-sensitive names this time)
                                        var legacyDict = target_task_propertiesnode["data"]
                                            .AsArray()
                                            .OfType<JsonObject>()
                                            .Where(o => o["attributes"]?["name"] != null)
                                            .ToDictionary(
                                                o => o["attributes"]["name"].ToString(),
                                                o => o["attributes"]["id"].ToString()
                                            );
                                        legacyDict.TryGetValue("Analyst Comment", out string analystcommentKey);
                                        legacyDict.TryGetValue("Legacy Name", out string legacyNamKey);
                                        legacyDict.TryGetValue("Requestor Comment", out string reqcommentKey);
                                        legacyDict.TryGetValue("Required By", out string RequiredByKey);
                                        legacyDict.TryGetValue("Legacy creator", out string legacyCreatorKey);
                                        var requiredByProp = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                          TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, RequiredByKey, RequiredBy,
                                          signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                        var reqcommenprop = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                          TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, reqcommentKey, reqComment,
                                          signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                        var analystcommenprop = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                         TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, analystcommentKey, analystComment,
                                         signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                        var legacyCreatorprop = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                         TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, legacyCreatorKey, legacyCreator,
                                         signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                        //handle null legacy name field key and get it from the rows return results
                                        if (legacyNamKey == null)
                                        {
                                            var containerrows = await SignalsCommonHttpMethods.GetTaskContainerData(client: signalsHttpClient!,
                                                                                                      resilientPolicies: signalsResilientPolicies,
                                                                                                      tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                      bearerToken: TargetTenantBearerToken!, destination_taskContainer_id, cancellationToken: SignalsCancellationToken);
                                            JsonNode rowsjson = JsonNode.Parse(await containerrows.Result.Content.ReadAsStringAsync())!.AsObject();
                                            foreach (var r in rowsjson["included"][0]["attributes"]["cols"].AsArray())
                                            {
                                                if (r["title"].ToString() == "Legacy Name")
                                                {
                                                    legacyNamKey = r["key"].ToString();
                                                }
                                            }

                                        }
                                        var legacydata = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                          TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, legacyNamKey, legacyname,
                                          signalsHttpClient, cancellationToken: SignalsCancellationToken);
 
                                        // Assign analyst                                        

                                        string digest = await SignalsCommonHttpMethods.GetObjectDigest(TargetTenantBaseAddress, TargetTenantBearerToken, destination_taskContainer_id);
                                        if (analystSrcMail != null)
                                        {
                                            //get user key in target tenant
                                            var userAnalyst = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                      resilientPolicies: signalsResilientPolicies,
                                                                                                      tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                      bearerToken: TargetTenantBearerToken!,
                                                                                                      email: analystSrcMail,
                                                                                                      enabled: true,
                                                                                                      cancellationToken: SignalsCancellationToken);

                                            try
                                            {


                                                var userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await userAnalyst.Result.Content.ReadAsStringAsync());
                                                if (userAttributesInTargetTenant != null)
                                                {
                                                    var analyst = await SignalsCommonHttpMethods.AssignAnalystNew(
                                                   TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, destination_taskContainer_id, digest,
                                                  signalsHttpClient, userAttributesInTargetTenant["userId"].ToString(), "7", resilientPolicies: signalsResilientPolicies, cancellationToken: SignalsCancellationToken);
                                                }
                                            }
                                            catch (Exception ex)
                                            {
                                               Log.Error($"Error assigning analyst with email {analystSrcMail} to task {new_task_id}: {ex.Message}");
                                            }
                                            
                                        }
                                        // Assign assigned group

                                        foreach (JsonObject gp in cells.AsArray())
                                        {
                                            if (gp is JsonArray)
                                            {
                                                //if (usr["key"].ToString() == analystkey)
                                                if (gp[0]["userId"] != null)
                                                {
                                                    if (gp[0]["userGroupId"].ToString() == analystkey)
                                                    {
                                                        gpObj = gp;
                                                        break;
                                                    }
                                                }
                                            }
                                        }

                                        if (asn_grp != "")
                                        {
                                             
                                            var user_groups = await SignalsCommonHttpMethods.fetch_usergroup_properties(signalsHttpClient, resilientPolicies: signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken,
                                            new_task_id, cancellationToken: SignalsCancellationToken);
                                            JsonNode user_groupsnode = JsonNode.Parse(await user_groups.Result.Content.ReadAsStringAsync())!.AsObject();
                                            foreach (var item in user_groupsnode["data"].AsArray())
                                            {
                                                if (item["attributes"]["name"].ToString().Equals(asn_grp))
                                                {
                                                    grpeid = item["attributes"]["eid"].ToString();
                                                    break;
                                                }
                                            }
                                            if (grpeid != "")
                                            {
                                                gpObj["eid"] = grpeid;
                                                gpObj["name"] = asn_grp;
                                            }
                                        }
                                        if (asn_grp != "" && grpeid != "")
                                        {
                                            digest = await SignalsCommonHttpMethods.GetObjectDigest(TargetTenantBaseAddress, TargetTenantBearerToken, destination_taskContainer_id);
                                            var analystGroup = await SignalsCommonHttpMethods.AssignAnalystNew(
                                                                                          TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, destination_taskContainer_id, digest,
                                                                                         signalsHttpClient, grpeid, "14", resilientPolicies: signalsResilientPolicies, cancellationToken: SignalsCancellationToken);
                                            await SignalsCommonHttpMethods.AssignAssignedGroup(
                                                TargetTenantBaseAddress, TargetTenantBearerToken, new_task_id, destination_taskContainer_id, digest,
                                               signalsHttpClient, gpObj, resilientPolicies: signalsResilientPolicies, cancellationToken: SignalsCancellationToken);
                                            
                                        }


                                        //moved to the end of the process
                                        if (task["attributes"]["status"].ToString().ToLower() == "cancelled")
                                        {
                                            nextState = "cancel";
                                            try
                                            {
                                                await SignalsCommonHttpMethods.AssignStatus(resilientPolicies: signalsResilientPolicies,
                                                     TargetTenantBaseAddress, TargetTenantBearerToken, nextState, new_task_id, destination_taskContainer_id,
                                                     signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                            }
                                            catch (Exception ex)
                                            {
                                                Log.Error($"Error assigning status {nextState} to task {new_task_id}: {ex.Message}");
                                            }
                                        }
                                        else if (task["attributes"]["status"].ToString().ToLower() == "completed")
                                        {
                                            nextState = "complete";
                                        }


                                    }
                                }
                            }
                            else if (currentField.TargetTenantAttributes["type"].ToString() == "linkedTaskContainer")
                            {
                                string src_linked_task_container_id = Convert.ToString(currentField.SourceTenantAttributes["eid"]);
                                var task_container_data = await SignalsCommonHttpMethods.GetLinkedTaskContainerData(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       task_container_id: src_linked_task_container_id,
                                                                                                       cancellationToken: SignalsCancellationToken);
                                if (task_container_data.Outcome == OutcomeType.Successful)
                                {
                                    JsonNode srctaskcontainerjnode = JsonNode.Parse(await task_container_data.Result.Content.ReadAsStringAsync())!.AsObject();
                                    string destination_taskContainer_id = string.Empty;
                                    string digest = await SignalsCommonHttpMethods.GetObjectDigest(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantUniqueIdentifier);


                                    string pageid = ""; string index = "-1";
                                    if (dctChildNamePage != null)
                                    {
                                        pageid = dctChildNamePage[entity.Name];
                                    }
                                    if (dctChildNameIndex != null)
                                    {
                                        index = dctChildNameIndex[entity.Name];
                                    }
                                 

                                    var tasktodoresult = await SignalsCommonHttpMethods.create_task_to_do(signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantUniqueIdentifier,
                                         digest, entity.Name,pageid,index, signalsHttpClient, SignalsCancellationToken);
                                    // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                    await RefreshEntityAttributesFromTargetTenant(experiment);


                                    JsonNode trgtasktodonode = JsonNode.Parse(await tasktodoresult.Result.Content.ReadAsStringAsync())!.AsObject();
                                    string newTaskId = "";
                                    if (trgtasktodonode != null)
                                    {
                                        newTaskId = trgtasktodonode["eid"].ToString();
                                        digest = trgtasktodonode["digest"].ToString();
                                        string srcMatId = src_linked_task_container_id;// (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();
                                        string pagename = GetFieldPageNameInSourceTenant(currentField);
                                        string pagedata = newTaskId + "," + pagename + "," + srcMatId + "," + digest;
                                        if (!sampleTables.Contains(pagedata))
                                        { sampleTables.Add(pagedata); }
                                    }


                                    Dictionary<string, string> dctHeaders1 = new()
                {
                    { "content-type", "application/vnd.api+json" }
                                    };
                                    var linkedTaskContainerTarget = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + newTaskId, dctHeaders1, TargetTenantBearerToken, "token");

                                    if (linkedTaskContainerTarget == null || linkedTaskContainerTarget.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        Thread.Sleep(3000);
                                        linkedTaskContainerTarget = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + newTaskId, dctHeaders1, TargetTenantBearerToken, "token");
                                    }

                                    JsonNode linkedTaskContainerTargetJson = JsonNode.Parse(linkedTaskContainerTarget)!.AsObject();
                                    digest = linkedTaskContainerTargetJson["data"]["attributes"]["digest"].ToString();
                                   

                                    string linked_task_containerid = trgtasktodonode["eid"].ToString();

                                    //add as legacy csv
                                    dictLegacyMaterialsTables.Add(src_linked_task_container_id, trgtasktodonode["name"]!.ToString());

                                    foreach (JsonObject task in srctaskcontainerjnode.AsObject()["data"].AsArray())
                                    {
                                        string task_Id = task["id"].ToString();
                                        JsonNode cells = task["attributes"]["cells"];

                                        var task_data = await SignalsCommonHttpMethods.GetTaskData(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       taskId: task_Id,
                                                                                                       cancellationToken: SignalsCancellationToken);

                                        JsonNode tasknode = JsonNode.Parse(await task_data.Result.Content.ReadAsStringAsync())!.AsObject();
                                        var data = JsonConvert.DeserializeObject<IDictionary<string, object>>(tasknode["data"].ToString());
                                        var attributes = data.ContainsKey("attributes") ? ((JObject)(data["attributes"])).ToObject<Dictionary<string, object>>() : new Dictionary<string, object>();
                                        var relationships = data.ContainsKey("relationships") ? ((JObject)(data["relationships"])).ToObject<Dictionary<string, object>>() : new Dictionary<string, object>();
                                        string task_name = attributes["name"].ToString();

                                        var task_id_info = await SignalsCommonHttpMethods.get_taskId_by_legacy_name(signalsHttpClient!,
                                                                                            TargetTenantBaseAddress, TargetTenantBearerToken, task_name, SignalsCancellationToken,
                                                                                            signalsResilientPolicies);
                                        JsonNode trgtasknode = JsonNode.Parse(await task_id_info.Result.Content.ReadAsStringAsync())!.AsObject();
                                        if (trgtasknode["data"].ToString() != "[]")
                                        {
                                            string tasks_taskid = trgtasknode["data"][0]["id"].ToString();

                                            //# assign the task to the new "Task to do" table created
                                            var result = await SignalsCommonHttpMethods.assing_to_linkedTaskContainer(signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken, linked_task_containerid, tasks_taskid, signalsHttpClient, SignalsCancellationToken);
                                            if (result.Result == null)
                                            {
                                                string taskAddingResult = result.FinalHandledResult.ToString();
                                                if (taskAddingResult.Contains("StatusCode: 474"))
                                                {
                                                    throw new Exception(task_name + " have a status completed and cannot assign it as TaskToDo in " + entity.Name);
                                                }
                                            }

                                            var task_properties = await SignalsCommonHttpMethods.GetTaskEntityProperties(signalsHttpClient, resilientPolicies: signalsResilientPolicies, SourceTenantBaseAddress, SourceTenantBearerToken,
                                               task_Id, cancellationToken: SignalsCancellationToken);
                                            JsonNode task_propertiesnode = JsonNode.Parse(await task_properties.Result.Content.ReadAsStringAsync())!.AsObject();
                                            JsonObject cmnt = null;

                                            string assignedgroupFieldkey = null;
                                            string status = null;
                                            string analystFieldkey = ""; string analystkey = ""; string assignedgroupkey = "";
                                            JsonObject gpObj = new JsonObject(); string asn_grp = ""; string grpeid = "";
                                            string analystSrcMail = null;
                                            foreach (var item in task_propertiesnode["data"].AsArray())
                                            {
                                                if (item["attributes"]["name"].ToString().Equals("Analyst") && item["attributes"]["content"] != null)
                                                {
                                                    if (item["attributes"]["content"].ToString() != "{}")
                                                    {
                                                        analystSrcMail = item["attributes"]["content"]["value"]["email"].ToString();
                                                        analystFieldkey = item["id"].ToString();
                                                        analystkey = item["attributes"]["key"] != null ? item["attributes"]["key"].ToString() : item["attributes"]["content"]["userInfo"]["data"]["id"].ToString();
                                                    }
                                                }
                                                else if (item["attributes"]["name"].ToString().Equals("Assigned Group") && item["attributes"]["content"] != null)
                                                {
                                                    assignedgroupFieldkey = item["id"].ToString();
                                                    assignedgroupkey = item["attributes"]["key"] != null ? item["attributes"]["key"].ToString() : (item["attributes"]["content"].ToString() != "{}" ? (item["attributes"]["content"]["userGroup"]["data"] != null ? item["attributes"]["content"]["userGroup"]["data"]["id"].ToString() : item["attributes"]["content"]["userGroup"]["eid"].ToString()) : "");
                                                    asn_grp = item["attributes"]["content"]["userGroup"] != null ? item["attributes"]["content"]["userGroup"]["name"].ToString() : "";
                                                }
                                            }


                                            foreach (var item in task_propertiesnode["data"].AsArray())
                                            {
                                                if (item["attributes"]["name"].ToString().Equals("Analyst Comment"))
                                                {
                                                    if (item["attributes"]["content"] != null)
                                                    {
                                                        cmnt = item["attributes"]["content"].AsObject();
                                                        break;
                                                    }
                                                }
                                            }


                                            //get target task properties
                                            var target_task_properties = await SignalsCommonHttpMethods.GetTaskEntityProperties(signalsHttpClient, resilientPolicies: signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken,
                                                tasks_taskid, cancellationToken: SignalsCancellationToken);
                                            JsonNode target_task_propertiesnode = JsonNode.Parse(await target_task_properties.Result.Content.ReadAsStringAsync())!.AsObject();

                                            // Here updated the rows of the Task table to set the info including legacy info                                       
                                            // 
                                            string reqComment = string.Empty, taskidkey = "", analystComment = "", legcreator = string.Empty, legacyname = string.Empty, RequiredBy = string.Empty;

                                            string srclegacyNamKey = "", srcreqcommentKey = "", srcanalystcommentKey = "", srcRequiredByKey = string.Empty;
                                            // Extract property keys with LINQ
                                            var propertyDict = target_task_propertiesnode["data"]
                                                .AsArray()
                                                .OfType<JsonObject>()
                                                .Where(o => o["attributes"]?["name"] != null)
                                                .ToDictionary(
                                                    o => o["attributes"]["name"].ToString().ToLower(),
                                                    o => o["attributes"]["id"].ToString()
                                                );

                                            // Assign keys
                                            propertyDict.TryGetValue("task id", out taskidkey);
                                            propertyDict.TryGetValue("requestor comment", out srcreqcommentKey);
                                            propertyDict.TryGetValue("required by", out srcRequiredByKey);
                                            propertyDict.TryGetValue("analyst comment", out srcanalystcommentKey);
                                            // Extract cell values
                                            var cellDict = cells
                                                .AsArray()
                                                .OfType<JsonObject>()
                                                .Where(o => o["key"] != null)
                                                .ToDictionary(
                                                    o => o["key"].ToString(),
                                                    o => o
                                                );

                                            // Assign values
                                            if (srcanalystcommentKey != null && cellDict.TryGetValue(srcanalystcommentKey, out var analystCommentObj))
                                                analystComment = analystCommentObj["value"].ToString();

                                            if (srcreqcommentKey != null && cellDict.TryGetValue(srcreqcommentKey, out var reqCommentObj))
                                                reqComment = reqCommentObj["value"].ToString();

                                            if (taskidkey != null && cellDict.TryGetValue(taskidkey, out var legacyObj))
                                                legacyname = legacyObj["display"].ToString();

                                            if (srcRequiredByKey != null && cellDict.TryGetValue(srcRequiredByKey, out var requiredByObj))
                                                RequiredBy = requiredByObj["value"].ToString();

                                            // Second set of keys (case-sensitive names this time)
                                            var legacyDict = target_task_propertiesnode["data"]
                                                .AsArray()
                                                .OfType<JsonObject>()
                                                .Where(o => o["attributes"]?["name"] != null)
                                                .ToDictionary(
                                                    o => o["attributes"]["name"].ToString(),
                                                    o => o["attributes"]["id"].ToString()
                                                );

                                            legacyDict.TryGetValue("Legacy Name", out string legacyNamKey);
                                            legacyDict.TryGetValue("Requestor Comment", out string reqcommentKey);
                                            legacyDict.TryGetValue("Required By", out string RequiredByKey);
                                            legacyDict.TryGetValue("Analyst Comment", out string analystcommentKey);
                                            //handle null legacy name field key and get it from the rows return results
                                            if (legacyNamKey == null)
                                            {
                                                var containerrows = await SignalsCommonHttpMethods.GetTaskContainerData(client: signalsHttpClient!,
                                                                                                          resilientPolicies: signalsResilientPolicies,
                                                                                                          tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                          bearerToken: TargetTenantBearerToken!, linked_task_containerid, cancellationToken: SignalsCancellationToken);
                                                JsonNode rowsjson = JsonNode.Parse(await containerrows.Result.Content.ReadAsStringAsync())!.AsObject();
                                                foreach (var r in rowsjson["included"][0]["attributes"]["cols"].AsArray())
                                                {
                                                    if (r["title"].ToString() == "Legacy Name")
                                                    {
                                                        legacyNamKey = r["key"].ToString();
                                                    }
                                                }

                                            }

                                            var requiredByProp = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                              TargetTenantBaseAddress, TargetTenantBearerToken, tasks_taskid, RequiredByKey, RequiredBy,
                                              signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                            var reqcommenprop = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                              TargetTenantBaseAddress, TargetTenantBearerToken, tasks_taskid, reqcommentKey, reqComment,
                                              signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                            var legacydata = await SignalsCommonHttpMethods.PatchPropRowTable(resilientPolicies: signalsResilientPolicies,
                                              TargetTenantBaseAddress, TargetTenantBearerToken, tasks_taskid, legacyNamKey, legacyname,
                                              signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                            if (analystComment != "")
                                            {
                                                var analystcommenprop = await SignalsCommonHttpMethods.PatchReadOnlyPropRowTable(resilientPolicies: signalsResilientPolicies,
                                     TargetTenantBaseAddress, TargetTenantBearerToken, linked_task_containerid, tasks_taskid, digest, analystcommentKey, analystComment,
                                     signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                                if (analystcommenprop.Outcome == OutcomeType.Failure)
                                                {
                                                    string patchresult = await analystcommenprop.FinalHandledResult.Content.ReadAsStringAsync();
                                                    digest = patchresult.Substring(patchresult.IndexOf("expected digests ("), patchresult.IndexOf(") do not match") - patchresult.IndexOf("expected digests (")).Replace("expected digests (", "").ToString();
                                                    analystcommenprop = await SignalsCommonHttpMethods.PatchReadOnlyPropRowTable(resilientPolicies: signalsResilientPolicies,
                                         TargetTenantBaseAddress, TargetTenantBearerToken, linked_task_containerid, tasks_taskid, digest, analystcommentKey, analystComment,
                                         signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                                }
                                            }
                                            // Assign assigned group
                                            foreach (JsonObject gp in cells.AsArray())                                               
                                                if (cmnt != null)
                                                {
                                                    if (!string.IsNullOrEmpty(cmnt.ToJsonString()) && cmnt.ToJsonString() != "{}")
                                                    {
                                                        digest = await SignalsCommonHttpMethods.GetObjectDigest(TargetTenantBaseAddress, TargetTenantBearerToken, linked_task_containerid);
                                                        var analyst = await SignalsCommonHttpMethods.assign_analyst_comment(
                                                          TargetTenantBaseAddress, TargetTenantBearerToken, tasks_taskid, linked_task_containerid, digest,
                                                          signalsHttpClient, cmnt, resilientPolicies: signalsResilientPolicies, cancellationToken: SignalsCancellationToken);
                                                    }
                                                    if (task["attributes"]["status"].ToString() == "completed")
                                                    {
                                                        // Assign Status
                                                        var assign_task = await SignalsCommonHttpMethods.complete_task(resilientPolicies: signalsResilientPolicies,
                                                             TargetTenantBaseAddress, TargetTenantBearerToken, task["attributes"]["status"].ToString().ToLower(), tasks_taskid, linked_task_containerid,
                                                             signalsHttpClient, cancellationToken: SignalsCancellationToken);
                                                    }
                                                }
                                        }


                                    }
                                }
                            }
                            // End lit 
                            else if (currentField.TargetTenantAttributes["type"].ToString() == "worksheet")
                            {
                                string pageid = GetFieldPageIDInSourceTenant(currentField);
                                string pageName = GetFieldPageNameInSourceTenant(currentField);
                                string response = await CreateWorksheet(currentField);
                                // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                await RefreshEntityAttributesFromTargetTenant(experiment);
                                JsonNode jsonNode = JsonNode.Parse(response);
                                string worksheetId = jsonNode.AsObject()["data"].AsObject()["id"].ToString();
                                string digest = "";
                                if (jsonNode["included"][0]["attributes"]["digest"] != null)
                                {
                                    digest = jsonNode["included"][0]["attributes"]["digest"].ToString();
                                }
                                else if (jsonNode["included"][1]["attributes"]["digest"] != null)
                                {
                                    digest = jsonNode["included"][1]["attributes"]["digest"].ToString();
                                }
                                string srcWorksheetId = (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();
                                if (string.IsNullOrEmpty(pageName))
                                { pageName = GetFieldPageNameInSourceTenant(currentField); }
                                sampleTables.Add(worksheetId + "," + pageName + "," + srcWorksheetId + "," + digest);
                            }
                            else if (currentField.TargetTenantAttributes["type"].ToString() == "uploadedResource" && addMissingObjects)
                            {

                                objectExistOnTarget = true;

                                //   string srcObjectIndex = await GetLocationIndexAsync(SourceTenantBaseAddress, SourceTenantBearerToken, currentField.SourceTenantUniqueIdentifier);
                                //     JsonNode jsonNodeSrcPage = JsonNode.Parse(srcObjectIndex);


                                string srcPageName = pageNameSrc;// jsonNodeSrcPage["data"]["attributes"]["pageName"].ToString();
                                string srcPageIndex = pageIndexSrc;// jsonNodeSrcPage["data"]["attributes"]["index"].ToString();
                                string srcPageId = pageidSrc;// jsonNodeSrcPage["data"]["attributes"]["id"].ToString();
                                string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + currentField.SourceTenantAttributes["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                //patch the existing field
                                string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                                if (!Directory.Exists(temporaryFolder))
                                    Directory.CreateDirectory(temporaryFolder);
                                string contentsRelativePath = "";
                                try
                                {
                                    if (string.Compare(currentField.TargetTenantAttributes["type"]!.ToString(), SignalsFieldTypes.Worksheet, true) == 0)
                                    {
                                        contentsRelativePath = "/api/rest/v1.0/worksheet/" + currentField.SourceTenantUniqueIdentifier;
                                    }
                                    else if (string.Compare(currentField.TargetTenantAttributes["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                                    { contentsRelativePath = currentField.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString(); }
                                    else
                                    { contentsRelativePath = currentField.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString(); }
                                }
                                catch (Exception)
                                {

                                }
                                string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                    string.Join("_", currentField.Name!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);
                                var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                           resilientPolicies: signalsResilientPolicies,
                                                                                           tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                           bearerToken: SourceTenantBearerToken!,
                                                                                           contentsLink: contentsRelativePath,
                                                                                           cancellationToken: SignalsCancellationToken);
                                using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                                {
                                    using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                    await downloadFileContents.CopyToAsync(contentsFileStream);
                                    contentsFileStream.Close();
                                }

                                //get target page from the dict
                                string trgpageid = "";
                                targetPagesDct.TryGetValue(srcPageName + "_" + srcPageIndex, out trgpageid);
                                if (trgpageid == "")
                                {
                                    string response = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString());
                                    JsonNode jsonNode = JsonNode.Parse(response);
                                    var listPages = jsonNode.AsObject()["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == srcPageName).ToList();
                                    string pageId = "";
                                    //string newIndex = srcObjectIndex;
                                    if (listPages.Count > 0)
                                    {
                                        foreach (var _page in listPages)
                                        {
                                            //JsonNode jsonIndexNode = JsonNode.Parse(srcObjectIndex);
                                            //newIndex = jsonIndexNode["data"]["attributes"]["index"].ToString();
                                            pageId = _page.AsObject()["id"].ToString();
                                            trgpageid = pageId;
                                            break;
                                        }
                                    }
                                }
                                string r = "";
                                if (trgpageid != "")
                                {
                                    Dictionary<string, string> headers1 = new()
                    {
                        { "content-type", "application/json" }

                    };
                                    string srcObjectIndex = await GetLocationIndexAsync(SourceTenantBaseAddress, SourceTenantBearerToken, currentField.SourceTenantUniqueIdentifier);
                                    JsonNode jsonIndexNode = JsonNode.Parse(srcObjectIndex);
                                    string newChildIndex = jsonIndexNode["data"]["attributes"]["index"].ToString();
                                    r = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + entity.TargetTenantUniqueIdentifier + "/children/" + currentField.Name + "?pageId=" + trgpageid + "&pageOffset=" + newChildIndex + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                }
                                else
                                {
                                    r = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + entity.TargetTenantUniqueIdentifier + "/children/" + currentField.Name + "?pageOffset=" + trgpageid + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                }
                                JObject result = JObject.Parse(r);




                                //get mime type
                                var neweid = result["data"]["id"].ToString();
                                //string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + currentField.SourceTenantUniqueIdentifier!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                //    var put = await SignalsCommonHttpMethods.PutUploadFileExternalAsync(signalsHttpClient, signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken, neweid, currentField.Name, contentType, localContentsFilePath, CancellationToken.None);
                                //    if (put.Outcome == OutcomeType.Successful)
                                //    {

                                currentField.TargetTenantAttributes!.Add("contents_uuid", neweid);
                                //    }
                                //sampleTables.Add(neweid + "," + srcPageName + "," + srcPageId + ",");

                                try
                                {
                                    File.Delete(localContentsFilePath);
                                }
                                catch (Exception ex)
                                {
                                    Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                                }


                            }
                            else
                            {

                                // Step 1.3 Create Field in target tenant using contents from step 1.2
                                var trgchidlz = await GetEntityChildren(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["name"].ToString(), entity.TargetTenantUniqueIdentifier);
                                JsonNode jsonNodeTrgChildz = JsonNode.Parse(trgchidlz);
                                bool patched = false;
                                foreach (var c in jsonNodeTrgChildz.AsArray())
                                {
                                    if (currentField.Name == c["name"].ToString())
                                    {
                                        objectExistOnTarget = true;
                                        string trgObjectIndex = await GetLocationIndexAsync(TargetTenantBaseAddress, TargetTenantBearerToken, c["eid"].ToString());
                                        JsonNode jsonNodeTrgPage = JsonNode.Parse(trgObjectIndex);
                                        string srcObjectIndex = await GetLocationIndexAsync(SourceTenantBaseAddress, SourceTenantBearerToken, currentField.SourceTenantUniqueIdentifier);
                                        JsonNode jsonNodeSrcPage = JsonNode.Parse(srcObjectIndex);

                                        string trgPageName = jsonNodeTrgPage["data"]["attributes"]["pageName"].ToString();
                                        string trgPageIndex = jsonNodeTrgPage["data"]["attributes"]["index"].ToString();

                                        string srcPageName = jsonNodeSrcPage["data"]["attributes"]["pageName"].ToString();
                                        string srcPageIndex = jsonNodeSrcPage["data"]["attributes"]["index"].ToString();
                                        if (trgPageName == srcPageName && trgPageIndex == srcPageIndex)
                                        {

                                            //patch the existing field
                                            string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                                            if (!Directory.Exists(temporaryFolder))
                                                Directory.CreateDirectory(temporaryFolder);
                                            string contentsRelativePath = "";
                                            try
                                            {
                                                if (string.Compare(c["type"]!.ToString(), SignalsFieldTypes.Worksheet, true) == 0)
                                                {
                                                    contentsRelativePath = "/api/rest/v1.0/worksheet/" + currentField.SourceTenantUniqueIdentifier;
                                                }
                                                else if (string.Compare(c!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                                                { contentsRelativePath = currentField.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString(); }
                                                else
                                                { contentsRelativePath = currentField.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString(); }
                                            }
                                            catch (Exception)
                                            {
                                                Log.Warning($"Failed to determine contents link for field '{currentField.Name}' (ID: {currentField.SourceTenantUniqueIdentifier}) in source tenant. Skipping contents migration for this field.");
                                            }
                                            string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                                string.Join("_", currentField.Name!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);
                                            var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       contentsLink: contentsRelativePath,
                                                                                                       cancellationToken: SignalsCancellationToken);
                                            using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                                            {
                                                using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                                await downloadFileContents.CopyToAsync(contentsFileStream);
                                                contentsFileStream.Close();
                                            }



                                            //get mime type
                                            string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + currentField.SourceTenantUniqueIdentifier!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                            var put = await SignalsCommonHttpMethods.PutUploadFileExternalAsync(signalsHttpClient, signalsResilientPolicies, TargetTenantBaseAddress, TargetTenantBearerToken, c["eid"].ToString(), currentField.Name, contentType, localContentsFilePath, CancellationToken.None);
                                            if (put.Outcome == OutcomeType.Successful)
                                            {
                                                currentField.TargetTenantAttributes!.Add("contents_uuid", c["eid"]);
                                            }


                                            try
                                            {
                                                File.Delete(localContentsFilePath);
                                            }
                                            catch (Exception ex)
                                            {
                                                Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                                            }
                                            patched = true;
                                            break;
                                        }
                                    }
                                }


                                //in case field already exist check its page name and field name to be certain that it already exists and get its id and patch it instead of creating it
 

                                if (!patched)
                                {
                                    if (objectExistOnTarget && addMissingObjects)
                                    {
                                        continue;
                                    }
                                    // Step 1.2 Patch Experiment Layout (add field to be created at the end)
                                    if (!addMissingObjects)
                                    {
                                        //await UpdateEntityLayout(LayoutOperations.AddElement, currentField, GetFieldPageNameInSourceTenant(currentField)); 
                                    }

                                    await CreateEntity(currentField, null, null, null, dctChildNamePage, dctChildNameIndex, dctTargetPageIdNames, addMissingObjects: addMissingObjects, skipCreateExisting: skipCreateExisting, skipLinks: skipLinks);
                                    if (addMissingObjects)
                                    {
                                        string pageid = GetFieldPageIDInSourceTenant(currentField);
                                        string pageName = GetFieldPageNameInSourceTenant(currentField);
                                         
                                        string objid = currentField.TargetTenantUniqueIdentifier; 
                                        string srcobjid = (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();
                                        if (string.IsNullOrEmpty(pageName))
                                        { pageName = GetFieldPageNameInSourceTenant(currentField); }
                                        sampleTables.Add(objid + "," + pageName + "," + srcobjid + ",");
                                    }

                                }

                                 

                            }

                            // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                            await RefreshEntityAttributesFromTargetTenant(experiment);
                        }
                        else if (currentField.SourceTenantAttributes["type"].ToString() == "materialsTable")
                        {
                            string pageid = GetFieldPageIDInSourceTenant(currentField);
                            string pagename = GetFieldPageNameInSourceTenant(currentField);

                            //create material table and rows
                            string response = await CreateMaterialsTable(currentField, entity);
                            if (response.startswith("error: no materials library is set for this table"))
                            {
                                //add the substitue of a non configured materials table with a text message
                                // Step 1.1 Create entity attributes for target tenant.
                                PrepareEntityAttributesForTargetTenant(currentField);
                                // Step 1.2 Patch Experiment Layout (add field to be created at the end)
                                await UpdateEntityLayout(LayoutOperations.AddElement, currentField, GetFieldPageNameInSourceTenant(currentField));
                                // Step 1.3 Create Field in target tenant using contents from step 1.2

                                var createEntityInTargetTenant = await SignalsCommonHttpMethods.CreateEntity(client: signalsHttpClient!,
                                                                                             resilientPolicies: signalsResilientPolicies,
                                                                                             tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                             bearerToken: TargetTenantBearerToken!,
                                                                                             entity: currentField,
                                                                                             entityTemplate: null,
                                                                                             entityFields: null,
                                                                                             cancellationToken: SignalsCancellationToken);
                                if (createEntityInTargetTenant.Outcome == OutcomeType.Successful)
                                {
                                    currentField.TargetTenantAttributes = JsonNode.Parse(await createEntityInTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject();

                                    if (currentField.ParentEntity != null && currentField.ParentEntity is not SNBUser)
                                        await RefreshEntityAttributesFromTargetTenant(currentField.ParentEntity);

                                    if (currentField is SNBContent newlyCreatedField && newlyCreatedField.ParentEntity != null && string.Compare(newlyCreatedField.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                                    {
                                        var getExperimentInternalReferences = await SignalsCommonHttpMethods.GetEntityReferences(client: signalsHttpClient!,
                                                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                                                                 entityId: newlyCreatedField.ParentEntity.TargetTenantUniqueIdentifier,
                                                                                                                                 cancellationToken: SignalsCancellationToken);
                                        if (getExperimentInternalReferences.Outcome == OutcomeType.Successful)
                                        {
                                            var internalReferences = System.Text.Json.JsonSerializer.Deserialize<List<SNBReference>>(
                                                await getExperimentInternalReferences.Result.Content.ReadAsStringAsync(),
                                                new JsonSerializerOptions
                                                {
                                                    PropertyNameCaseInsensitive = true
                                                }
                                            );

                                            if (internalReferences != null)
                                            {
                                                ((SNBExperiment)newlyCreatedField.ParentEntity).TargetTenantInternalReferences = internalReferences;
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    if (createEntityInTargetTenant.FinalHandledResult.ReasonPhrase == "Conflict")
                                    {
                                        Log.Warning($"An error occurred while creating '{currentField.Name}':", createEntityInTargetTenant);
                                    }
                                    else
                                    {
                                        throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while creating '{currentField.Name}'", createEntityInTargetTenant));
                                    }
                                }
                                // Step 1.4 Remove placeholder from layout
                                await UpdateEntityLayout(LayoutOperations.SaveElement, currentField, GetFieldPageNameInSourceTenant(currentField));

                                //skip unconfigured materials table
                                continue;
                            }
                            //if material not found on target
                            if ((response.Contains("error") || response.Contains("not found")) && !response.StartsWith("{\"links\":{\"self\":\"https://"))
                            {
                                throw new Exception(response);
                            }

                            // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                            await RefreshEntityAttributesFromTargetTenant(experiment);
                            if (response != "")
                            {
                                JsonNode jsonNewTrgWrk = JsonNode.Parse(response);
                                string newMatId = jsonNewTrgWrk["data"]["id"].ToString();
                                string digest = jsonNewTrgWrk["data"]["attributes"]["digest"].ToString();
                                string srcMatId = (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();
                                string pagedata = newMatId + "," + pagename + "," + srcMatId + "," + digest;
                                if (!sampleTables.Contains(pagedata))
                                { sampleTables.Add(pagedata); }

                            }
                            else
                            {
                                Log.Information("CreateMaterialsTable Response empty for entity : " + entity.Name + " field " + currentField.Name);

                            }
                        }

                        dctTargetChildNameId.Add(currentField.Name, currentField.TargetTenantUniqueIdentifier);

                        string _pageid = GetFieldPageIDInSourceTenant(currentField);
                        string _pageName = GetFieldPageNameInSourceTenant(currentField);

                        string _objid = currentField.TargetTenantUniqueIdentifier;// jsonNode.AsObject()["data"].AsObject()["id"].ToString();
                        string _digest = "";
                        string _srcobjid = (currentField as SNBContent).SourceTenantAttributes!["eid"].ToString();

                        if (!sampleTables.Contains(_objid + "," + _pageName + "," + _srcobjid + "," + _digest))
                        {
                            sampleTables.Add(_objid + "," + _pageName + "," + _srcobjid + "," + _digest);
                        }
                    }

                    ////add empty pages to keep the same structure
                    //string pagesJsonStr = "";
                    try
                    {
                        pagesJsonStr = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, entity.SourceTenantAttributes["eid"].ToString());
                        JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
                        string pagesTrgJson = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString());
                        if (pagesTrgJson == "Response status code does not indicate success: 500 (Internal Server Error).")
                        {
                            Thread.Sleep(3000);
                            pagesTrgJson = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString());
                        }
                        JsonNode jsonNodeTrgPages = JsonNode.Parse(pagesTrgJson);
                        var listTrgPages = jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["name"].ToString()).ToList();
                        foreach (JsonObject srcpage in jsonPages["data"].AsArray())
                        {
                            string pageName = srcpage["attributes"]["name"].ToString();
                            if (!listTrgPages.Contains(pageName))
                            {
                                int index = Convert.ToInt32(srcpage["attributes"]["index"].ToString());
                                string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageName, index);
                                JObject trgpage = JObject.Parse(newPage);
                                dctTargetPageIdIndex.Add(trgpage["data"]["attributes"]["id"].ToString(), index.ToString());
                                dctTargetPageIdNames.Add(trgpage["data"]["attributes"]["id"].ToString(), pageName);
                                dctTargetPageNameIndexId.Add(pageName + "###" + index, trgpage["data"]["attributes"]["id"].ToString());
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        //if error in UI in source
                        Log.Error("Error i UI on source : "+ex.Message);
                    }

                   



                }
                else if (entity is SNBJournal jrnal)
                {
                    // Step 1: For each field
                    foreach (SNBJournalContent currentField in jrnal.Fields)
                    {
                        // Step 1.1 Create entity attributes for target tenant.
                        PrepareEntityAttributesForTargetTenant(currentField);
                        await CreateEntity(currentField, null);
                    }
                }
            }
            else
                throw new InvalidOperationException($"Cloning Entity => Failed to read attributes");
        }

        private async Task<string> CreateMaterialsTable(SNBContent currentField, ISNBEntity entity)
        {
            string sourceMaterialNameLog = "";
            string response = "";
            string insertSuccess = "";
            string materialContainerId = currentField.SourceTenantUniqueIdentifier;
            var sourceMaterialsData = await FetchMaterialsData(SourceTenantBaseAddress, SourceTenantBearerToken, materialContainerId);
            if (sourceMaterialsData == null)
            {
                return response;
            }
            //get the template from target
            string contentsRelativePath = "";
            try
            {
                if (string.Compare(currentField.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.MaterialsTable, true) == 0)
                {
                    contentsRelativePath = "/api/rest/v1.0/materialsTable/" + currentField.SourceTenantAttributes!["eid"];
                }
                else

                    if (string.Compare(currentField.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                { contentsRelativePath = currentField.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString(); }
                else
                { contentsRelativePath = currentField.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString(); }
            }
            catch (Exception)
            {

            }
            var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                           resilientPolicies: signalsResilientPolicies,
                                                                                           tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                           bearerToken: SourceTenantBearerToken!,
                                                                                           contentsLink: contentsRelativePath,
                                                                                           cancellationToken: SignalsCancellationToken);

            //check if material table is not configured so skip it
            bool noLibrary = false;
            string checkConfiguration = await GetApiRequestAsync(SourceTenantBaseAddress + contentsRelativePath, SourceTenantBearerToken);
            if (checkConfiguration.ToLower().Contains("no materials library is set for this table"))
            {
                //try to create table without library

                noLibrary = true;
                string trgExperimentId = entity.TargetTenantUniqueIdentifier;
                //create materialsTable
                string createLayout = "{\"data\": {\"type\": \"materialsTable\",\"attributes\": {\"libraryName\": \"\",\"cells\": []},\"relationships\": {\"ancestors\": {\"data\": [{\"type\": \"experiment\", \"id\": \"" + trgExperimentId + "\"}]}}}}";
                createLayout = "{\"data\": {   \"type\": \"grid\",    \"attributes\": {     \"name\": \"" + currentField.SourceTenantAttributes["name"].ToString() + " - Here Was a Non Configured Materials Table" + "\"   }, \"relationships\": { \"ancestors\": {  \"data\": [     {       \"type\": \"experiment\",   \"id\": \"" + trgExperimentId + "\" }   ]      },      \"template\": {        \"data\": {      \"type\": \"grid\"    }     }   }}}";

                return "error: no materials library is set for this table";// + "##"+ uid;
            }

            if (getFieldContents.Outcome == OutcomeType.Successful)
            {
                try
                {
                    string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                    if (!Directory.Exists(temporaryFolder))
                        Directory.CreateDirectory(temporaryFolder);

                    string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                        string.Join("_", currentField.SourceTenantAttributes["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);

                    using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                    {
                        using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                        await downloadFileContents.CopyToAsync(contentsFileStream);
                        contentsFileStream.Close();
                    }


                    string jsonString = File.ReadAllText(localContentsFilePath);
                    JsonNode json = JsonNode.Parse(jsonString);
                    string templateId = "";

                    //Check if materialsTable is empty
                    bool emptyTable = false;
                    if (json["data"].ToString() == "[]")
                    {
                        emptyTable = true;
                    }
                    else

                    if (json["included"][0]["attributes"]["id"] != null)
                    {
                        templateId = json["included"][0]["attributes"]["id"].ToString();
                    }
                    else
                    {
                        templateId = json["included"][1]["attributes"]["id"].ToString();

                    }
                    if (!emptyTable && !noLibrary)
                    {
                        dictLegacyMaterialsTables.Add(currentField.SourceTenantAttributes["eid"]!.ToString(), currentField.SourceTenantAttributes["name"]!.ToString());
                    }
                    string srcLibName = "";
                    string srcLibId = "";

                    if (emptyTable)
                    {
                        //get the material library from the source entity
                        var attributes = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/entities/" + currentField.SourceTenantUniqueIdentifier, SourceTenantBearerToken);
                        JsonObject obj = JsonNode.Parse(attributes.ToString()).AsObject();
                        srcLibName = obj["data"]["attributes"]["libraryName"].ToString();
                    }
                    else
                        if (json["included"][0]["attributes"]["libraryName"] != null)
                    {
                        srcLibName = json["included"][0]["attributes"]["libraryName"].ToString();
                        srcLibId = json["included"][0]["attributes"]["id"].ToString();
                    }
                    else
                    {

                        srcLibName = json["included"][1]["attributes"]["libraryName"].ToString();
                        srcLibId = json["included"][1]["attributes"]["id"].ToString();
                    }

                    string trgLib = "";
                    var trgLibCells = "";
                    string trgLibs = await GetMaterialLibrariesAsync(TargetTenantBaseAddress, TargetTenantBearerToken);

                    var temp = srcLibName;
                    var trgTemplateId = srcLibId;

                    JsonNode libraryCols = JsonNode.Parse("{}");


                    JsonNode jsonLibs = JsonNode.Parse(trgLibs);
                    var trgLibNames = jsonLibs["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == srcLibName).ToList();
                    if (trgLibNames.Count > 0)
                    {
                        trgLib = trgLibNames[0]["attributes"]["id"].ToString();
                        //contentsRelativePath = "/api/rest/v1.0/materials/" + trgLib + "/properties";
                        //trgLibCells = await GetMaterialLibraryPropsAsync(TargetTenantBaseAddress, TargetTenantBearerToken, trgLib);

                        //get materials_table_cells from the library
                        string colsJson = trgLibNames[0]["attributes"]["displayTable"]["content"].ToString();
                        libraryCols = JsonNode.Parse(colsJson);
                    }

                    if (emptyTable)
                    {
                        JsonNode jsonNode = JsonNode.Parse(sourceMaterialsData);

                        string trgExperimentId = entity.TargetTenantUniqueIdentifier;
                        //create materialsTable
                        string createLayout = "{\"data\": {\"type\": \"materialsTable\",\"attributes\": {\"libraryName\": \"" + srcLibName + "\",\"cells\": []},\"relationships\": {\"ancestors\": {\"data\": [{\"type\": \"experiment\", \"id\": \"" + trgExperimentId + "\"}]}}}}";

                        response = await CreateEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, createLayout);
                        JsonNode jsonResp = JsonNode.Parse(response);
                        int digest = Convert.ToInt32(jsonResp["data"]["attributes"]["digest"].ToString());
                        string newID = jsonResp["data"]["attributes"]["id"].ToString();
                        string renameLayout = "{\"digest\": " + digest + ",\"ancestors\": [],\"name\":\"" + currentField.SourceTenantAttributes["name"].ToString() + "\"}";
                        string resp = await RenameEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, newID, renameLayout);
                    }
                    else

                    if (trgLib != "" && libraryCols != null)
                    {
                        JsonNode jsonNode = JsonNode.Parse(sourceMaterialsData);

                        string trgExperimentId = entity.TargetTenantUniqueIdentifier;
                        //create materialsTable
                        string createLayout = "{\"data\": {\"type\": \"materialsTable\",\"attributes\": {\"libraryName\": \"" + srcLibName + "\",\"cells\": []},\"relationships\": {\"ancestors\": {\"data\": [{\"type\": \"experiment\", \"id\": \"" + trgExperimentId + "\"}]}}}}";

                        // createLayout = "{\"data\": {\"type\": \"materialsTable\",\"attributes\": {\"fields\": [  ]},   \"relationships\": {\"ancestors\": {\"data\": [{\"type\": \"experiment\",\"id\": \"" + trgExperimentId + "\"}]},\"template\": {\"data\": {\"type\": \"materialTable\",\"id\": \"" + trgLib + "\"         }       }     }   } }";

                        response = await CreateEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, createLayout);
                        JsonNode jsonResp = JsonNode.Parse(response);

                        int digest = Convert.ToInt32(jsonResp["data"]["attributes"]["digest"].ToString());
                        string newID = jsonResp["data"]["attributes"]["id"].ToString();
                        string renameLayout = "{\"digest\": " + digest + ",\"ancestors\": [],\"name\":\"" + currentField.SourceTenantAttributes["name"].ToString() + "\"}";
                        string resp = await RenameEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, newID, renameLayout);

                        foreach (var material in jsonNode["data"].AsArray())
                        {
                            string sourceMaterialId = material["id"].ToString();
                            string sourceMaterialDigest = material["attributes"]["materialDigest"]?.ToString();

                            if (sourceMaterialDigest == "undefined:undefined")
                            {//if the sourceMaterialDigest is undefined then the material was deleted from source so skip it
                                continue;
                            }
                            string sourceMaterialName = material["attributes"]["materialId"] != null ? material["attributes"]["materialId"].ToString() : material["attributes"]["cells"][0]["name"].ToString();
                            sourceMaterialNameLog = sourceMaterialName;
                            if (sourceMaterialName.Contains("#") && !sourceMaterialId.Contains("material"))
                            {
                                continue;

                            }
                            StringBuilder stringBuilder = new StringBuilder();

                            var srcFields = material["attributes"]["cells"];
                            bool barcodefound = false;
                            string containerfoundid = "";
                            foreach (var fld in libraryCols["cols"].AsArray())
                            {
                                List<string> listStrNames = srcFields.AsArray().Select(x => x["name"].ToString()).ToList();
                                var srcMatchedFld = srcFields.AsArray().Where(x => x["name"].ToString() == fld["title"].ToString()).ToList();
                                if (fld["key"] == null)
                                { continue; }
                                if (srcMatchedFld.Count > 0)
                                {
                                    if (srcMatchedFld[0]["content"]["value"] != null)
                                    {
                                        if (fld["type"].ToString() == "numeric")
                                        {
                                            stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":" + srcMatchedFld[0]["content"]["value"].ToString() + "}},");
                                        }
                                        else if (fld["title"].ToString() == "Barcode")
                                        {
                                            var trgLinkData = await SearchMaterialByBarcode( srcMatchedFld[0]["content"]["value"].ToString(), entity.ParentEntity.Name);
                                            //stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + trgLinkData + "\"}},");
                                            barcodefound = true;
                                            containerfoundid = trgLinkData;
                                        }
                                        else if (fld["type"].ToString() == "link")
                                        {
                                            if (barcodefound)
                                            {
                                                stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + containerfoundid + "\"}},");
                                            }
                                            else
                                            {
                                                var trgLinkData = await SearchMaterialByName(srcMatchedFld[0]["content"]["display"].ToString(), entity.ParentEntity.Name); //(TargetTenantBaseAddress, TargetTenantBearerToken, srcMatchedFld[0]["content"]["type"].ToString(), srcMatchedFld[0]["content"]["display"].ToString());
                                                stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + trgLinkData + "\"}},");
                                            }
                                        }
                                        else
                                        {
                                            //handle specific columns that requires setting by code sometimes
                                            
                                        }

                                    }
                                }
                            }

                            JsonNode jsonNewTrgWrk = JsonNode.Parse(response);
                            string newMatId = jsonNewTrgWrk["data"]["id"].ToString();
                            string newMatDigest = jsonNewTrgWrk["data"]["attributes"]["digest"].ToString();
                            string materialPayload = "{\"data\": {\"type\": \"materialsTableRow\",\"attributes\": {\"materialId\": \"" +  sourceMaterialName + "\",\"cells\": [" + stringBuilder.ToString().TrimEnd(',') + "]} } }";

                            insertSuccess = await InsertMaterial(TargetTenantBaseAddress, TargetTenantBearerToken, materialPayload, newMatId, newMatDigest);
                            if (insertSuccess.ToLower().Contains("not found"))
                            {
                                //if the material is not found on target tenant then check if it was deleted from source tenant then resume else throw error missing material
                                string sourceMaterialEid = material["attributes"]["eid"]?.ToString();
                                string sourceMaterialAssetId = material["attributes"]["assetId"]?.ToString();
                                bool exist = false;
                                if (sourceMaterialEid != null)
                                {
                                    var batchOnSource = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/materials/" + sourceMaterialEid, SourceTenantBearerToken);

                                    if (!batchOnSource.ToLower().Contains("not found"))
                                    {
                                        Log.Information("Error Material not on target " + sourceMaterialName + " ExperimentName " + entity.Name);
                                        JsonNode jsonbatchOnSource = JsonNode.Parse(batchOnSource);
                                        string hasTrashedAncestor = jsonbatchOnSource["data"]["attributes"]["flags"]["hasTrashedAncestor"] != null ? jsonbatchOnSource["data"]["attributes"]["flags"]["hasTrashedAncestor"].ToString() : Convert.ToString(jsonbatchOnSource["data"]["attributes"]["flags"]["isTrashed"]);
                                        if (hasTrashedAncestor == "true")
                                        {
                                            exist = false;
                                            Log.Information("Adding Material " + sourceMaterialName + " to Experiment '" + entity.Name + "' Failed cause Material is Deleted from source tenant or its parent is deleted");
                                        }
                                        else
                                        {
                                            exist = true;
                                        }
                                    }
                                    else
                                    {
                                        exist = false;
                                    }


                                }
                                if (exist && sourceMaterialAssetId != null)
                                {
                                    var assetOnSource = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/materials/" + sourceMaterialAssetId, SourceTenantBearerToken);
                                    if (!assetOnSource.ToLower().Contains("not found"))
                                    {
                                        JsonNode jsonAssetOnSource = JsonNode.Parse(assetOnSource);
                                        string hasTrashedAncestor = jsonAssetOnSource["data"]["attributes"]["flags"]["hasTrashedAncestor"].ToString();
                                        if (hasTrashedAncestor == "true")
                                        {
                                            exist = false;
                                            Log.Information("Adding Material " + sourceMaterialName + " to Experiment '" + entity.Name + "' Failed cause Material is Deleted from source tenant or its parent is deleted");
                                        }
                                        else
                                        {
                                            exist = true;
                                        }
                                    }
                                    else
                                    {
                                        exist = false;
                                    }
                                }

                                if (exist)
                                {
                                    return insertSuccess;
                                }
                                else
                                {
                                    continue;
                                }

                                var materialOnSource = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/entities/" + sourceMaterialId, SourceTenantBearerToken);
                                if (materialOnSource.ToLower().Contains("not found"))
                                {
                                    continue;

                                }
                                else
                                {
                                    return insertSuccess;
                                }
                                return insertSuccess;
                            }
                            else if (insertSuccess.Contains("It can not be set directly. Use attributes.materialId field"))
                            {
                                materialPayload = "{\"data\": {\"type\": \"materialsTableRow\",\"attributes\": {\"materialId\": \"" + sourceMaterialName + "\",\"cells\": []} } }";
                                insertSuccess = await InsertMaterial(TargetTenantBaseAddress, TargetTenantBearerToken, materialPayload, newMatId, newMatDigest);
                            }
                            else if (insertSuccess.Contains("Digest Mismatch"))
                            {
                                materialPayload = "{\"data\": {\"type\": \"materialsTableRow\",\"attributes\": {\"materialId\": \"" + sourceMaterialName + "\",\"cells\": [" + stringBuilder.ToString().TrimEnd(',') + "]} } }";

                                insertSuccess = await InsertMaterial(TargetTenantBaseAddress, TargetTenantBearerToken, materialPayload, newMatId, "");
                            }

                        }
                    }
                }
                catch (Exception ex)
                {
                    Log.Information("Error Material not on target " + sourceMaterialNameLog + " ExperimentName " + entity.Name);

                    dictLegacyMaterialsTables.Clear();
                    Log.Error("CreateMaterialsTable Response : " + response + " insertSuccess : " + insertSuccess + " ERROR : " + ex.Message + " StackTrace : " + ex.StackTrace);
                    throw ex;
                }
            }
            return response;
        }

        private async Task<string> InsertMaterial(string? baseurl, string? token, string layout, string materialContainerId, string materialDigest)
        {
            var url = baseurl.TrimEnd('/') + $"/api/rest/v1.0/materialsTable/{materialContainerId}?digest=" + materialDigest + "&force=true";
            if (materialDigest == "")
            {
                url = baseurl.TrimEnd('/') + $"/api/rest/v1.0/materialsTable/{materialContainerId}?force=true";
            }
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    // Make the Get request
                    var content = new StringContent(layout, Encoding.UTF8, "application/vnd.api+json");

                    var response = await client.PostAsync(url, content);//, content);
                    return response.Content.ReadAsStringAsync().Result;

                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;

            }
        }

        private async Task<string> FetchMaterialsData(string? baseurl, string? token, string materialContainerId)
        {
            var url = baseurl + $"/api/rest/v1.0/materialsTable/{materialContainerId}";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    // Make the Get request
                    var response = await client.GetStringAsync(url);//, content);
                    return response;

                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }

        private async Task CopyImageTags(ISNBEntity? entity)
        {
            if (entity != null && entity is SNBExperiment experiment)
            {
                foreach (SNBContent currentField in experiment.Fields)
                {
                    if (string.Compare(currentField.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ImageResource, true) == 0)
                    {
                        if (currentField.SourceTenantAttributes["data"]!.AsObject().ContainsKey("annotations"))
                        {
                            JsonObject sourceAnnotations = currentField.SourceTenantAttributes["data"]!.AsObject()["annotations"]!.AsObject();

                            if (sourceAnnotations.ContainsKey("objects") || sourceAnnotations.ContainsKey("image"))
                            {
                                var cloneImageTags = await SignalsCommonHttpMethods.PatchImageFieldTagsUsingInternalApi(client: signalsHttpClient!,
                                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                                        tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                        bearerToken: TargetTenantBearerToken!,
                                                                                                                        currentField,
                                                                                                                        cancellationToken: SignalsCancellationToken);
                                if (cloneImageTags.Outcome == OutcomeType.Successful)
                                {
                                    var refreshFieldAttributesAfterOperation = await SignalsCommonHttpMethods.GetEntityAttributes(client: signalsHttpClient!,
                                                                                                                                  resilientPolicies: signalsResilientPolicies,
                                                                                                                                  tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                                  bearerToken: TargetTenantBearerToken!,
                                                                                                                                  entityId: currentField.TargetTenantUniqueIdentifier!,
                                                                                                                                  cancellationToken: SignalsCancellationToken);
                                    if (refreshFieldAttributesAfterOperation.Outcome == OutcomeType.Successful)
                                        currentField.TargetTenantAttributes = JsonNode.Parse(await refreshFieldAttributesAfterOperation.Result.Content.ReadAsStringAsync())!.AsObject();
                                    else
                                        throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while refreshing {currentField.Name} from target tenant", refreshFieldAttributesAfterOperation));
                                }
                                else
                                    throw new InvalidOperationException(await ParseErrorMessage("An error occurred while cloning image tags", cloneImageTags));

                                // Refresh the parent entity => keep digest up to date.
                                await RefreshEntityAttributesFromTargetTenant(experiment);
                            }
                        }
                    }
                }
            }
        }

        private async Task CopyImagePreviews(ISNBEntity? entity)
        {
            if (entity != null && entity is SNBExperiment experiment)
            {
                string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Previews");

                if (!Directory.Exists(temporaryFolder))
                    Directory.CreateDirectory(temporaryFolder);

                foreach (SNBContent currentField in experiment.Fields)
                {
                    // Step 1: Check if the current field has a preview attribute
                    if (currentField.SourceTenantAttributes!["data"]!.AsObject().ContainsKey("preview") && string.Compare(currentField.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ImageResource, true) != 0)
                    {
                        /*
                            string previewFileExtension = Path.GetExtension(currentField.SourceTenantAttributes["data"]!.AsObject()["preview"]!.ToString());
                            string localFileName = Path.Combine(temporaryFolder,
                                                                string.Join("_", currentField.SourceTenantAttributes["eid"]!.ToString().Split(Path.GetInvalidFileNameChars())) + previewFileExtension);

                            string mediaType;
                            switch (previewFileExtension.ToLower())
                            {
                                case ".jpeg":
                                    mediaType = SignalsContentTypes.JPEG;
                                    break;
                                case ".png":
                                    mediaType = SignalsContentTypes.PNG;
                                    break;
                                case ".svg":
                                    mediaType = SignalsContentTypes.SVG;
                                    break;
                                default:
                                    mediaType = SignalsContentTypes.PNG;
                                    break;
                            }

                            // Step 2: Download the preview from the source tenant
                            var getFieldPreview = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                        bearerToken: SourceTenantBearerToken!,
                                                                                                        currentField.SourceTenantAttributes["data"]!.AsObject()["preview"]!.ToString(),
                                                                                                        cancellationToken: SignalsCancellationToken);

                            if (getFieldPreview.Outcome == OutcomeType.Successful)
                            {
                                // Step 3: Store the preview from source tenant in temp locaion.
                                using (var downloadFileContents = await getFieldPreview.Result.Content.ReadAsStreamAsync())
                                {
                                    using FileStream fs = new(localFileName, FileMode.Create, FileAccess.Write);
                                    await downloadFileContents.CopyToAsync(fs);
                                    fs.Close();
                                }

                                // Step 4: Refresh current field attrbutes => keep digest up to date.
                                await RefreshEntityAttributesFromTargetTenant(currentField);
                                // Step 5: Update the field in target tenant with source preview
                                var updateFieldPreview = await SignalsCommonHttpMethods.UpdateFieldPreviewImage(client: signalsHttpClient!,
                                                                                                                resilientPolicies: signalsResilientPolicies,
                                                                                                                tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                bearerToken: TargetTenantBearerToken!,
                                                                                                                entityId: currentField.TargetTenantUniqueIdentifier!,
                                                                                                                digest: currentField.TargetTenantAttributes!["digest"]!.ToString(),
                                                                                                                mediaType: mediaType,
                                                                                                                filePath: localFileName,
                                                                                                                cancellationToken: SignalsCancellationToken);
                                if (updateFieldPreview.Outcome == OutcomeType.Failure)
                                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while cloning preview images of field {currentField.Name}", updateFieldPreview));

                                // Step 6: Refresh current field attrbutes => keep digest up to date.
                                await RefreshEntityAttributesFromTargetTenant(currentField);
                                // Step 7: Refresh the parent entity => keep digest up to date.
                                await RefreshEntityAttributesFromTargetTenant(experiment);
                            }
                        */
                    }
                }
                // Step 7: Refresh the parent entity => keep digest up to date.
                await RefreshEntityAttributesFromTargetTenant(experiment);
            }
        }



        //EOR adding samples
        public async Task<string> RenameEntityAsync(string baseurl, string token, string entityId, string jsonPayload)
        {
            var url = baseurl + "/api/v1.0/entities/" + entityId;

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
                // Create the content to send
                var content = new StringContent(jsonPayload, Encoding.UTF8, "application/vnd.api+json");

                try
                {
                    var request = new HttpRequestMessage(new HttpMethod("PATCH"), url) { Content = content };
                    // Make the POST request
                    var response = await client.SendAsync(request);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("Request successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        Console.WriteLine($"Request failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }

        }
        public async Task<string> CreateWorksheetAsync(string baseurl, string token, string worksheetId, string jsonPayload)
        {
            var url = baseurl + "/api/rest/v1.0/worksheet/" + worksheetId + "?force=true";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);


                // Create the content to send
                var content = new StringContent(jsonPayload, Encoding.UTF8, "application/vnd.api+json");

                try
                {
                    var request = new HttpRequestMessage(new HttpMethod("PATCH"), url) { Content = content };
                    // Make the POST request
                    var response = await client.SendAsync(request);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("Request successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        //string msg = response.Content.ReadAsStringAsync();
                        Console.WriteLine($"Request failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }

        }
        public async Task<string> DeleteAPIKey(string baseurl, string token, string userid)
        {
            var url = baseurl + "/api/v1.0/settings/tenant/apikey/" + userid;

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);


                try
                {
                    // Make the POST request
                    var response = await client.DeleteAsync(url);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("APIKey Deletion successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        Console.WriteLine($"APIKey Deletion failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }

        }
        public async Task<string> GenberateAPIKey(string baseurl, string token, string jsonPayload)
        {
            var url = baseurl + "/api/v1.0/settings/tenant/apikey";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                // Create the content to send
                var content = new StringContent(jsonPayload, Encoding.UTF8, "application/vnd.api+json");

                try
                {
                    // Make the POST request
                    var response = await client.PostAsync(url, content);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("APIKey Generation successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        Console.WriteLine($"APIKey Generation failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }

        }


        public async Task<string> CreateEntityAsync(string baseurl, string token, string jsonPayload,string pageid="",string index="-1")
        {
            var url = baseurl + "/api/rest/v1.0/entities?force=true";
            if(pageid!="")
            {
                url = baseurl + "/api/rest/v1.0/entities?pageId="+pageid+"&pageOffset="+index+"&force=true";
            }
            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                // Create the content to send
                var content = new StringContent(jsonPayload, Encoding.UTF8, "application/vnd.api+json");

                try
                {
                    // Make the POST request
                    var response = await client.PostAsync(url, content);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("Request successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        Console.WriteLine($"Request failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }
        public async Task<string> CreateEntityUrlAsync(string url, string token, string jsonPayload)
        {

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                // Create the content to send
                var content = new StringContent(jsonPayload, Encoding.UTF8, "application/vnd.api+json");

                try
                {
                    // Make the POST request
                    var response = await client.PostAsync(url, content);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("Request successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        Console.WriteLine($"Request failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }
        public async Task<string> CreateEntityAPIKEYAsync(string url, string apikey, string jsonPayload)
        {


            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Add("x-api-key", apikey);

                // Create the content to send
                var content = new StringContent(jsonPayload, Encoding.UTF8, "application/vnd.api+json");

                try
                {
                    // Make the POST request
                    var response = await client.PostAsync(url, content);

                    // Check if the response is successful
                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine("Request successful.");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        Console.WriteLine($"Request failed with status code: {response.StatusCode}");
                        return response.Content.ReadAsStringAsync().Result;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }
        public static string TransformJson(string inputJson)
        {
            var inputObject = JsonConvert.DeserializeObject<JObject>(inputJson);
            var dataArray = inputObject["data"] as JArray;

            var fields = dataArray?.Select(d => new
            {
                id = d["id"].ToString(),
                content = d["attributes"]?["content"]
            }).Where(f => f.content != null).ToList();

            var transformed = new
            {
                data = new
                {
                    type = "sample",
                    attributes = new
                    {
                        fields
                    },
                    relationships = new
                    {
                        ancestors = new
                        {
                            data = new[]
                            {
                            new { type = "samplesContainer", id = "samplesContainer:3528f625-977d-480b-8c38-17c9477e9a0d" }
                        }
                        },
                        template = new
                        {
                            data = new { type = "sample", id = "sample:d4b7c6cb-4b90-4956-a63d-a1425ac41982" }
                        }
                    }
                }
            };

            return JsonConvert.SerializeObject(transformed, Newtonsoft.Json.Formatting.Indented);
        }


        public string TransformJsonToSample(string inputJson, string experimentId, string sampleId,string trgchemid,string stoicrowid)
        {

            // Deserialize the input JSON into a JObject

            var jsonObject = JObject.Parse(inputJson);

            // Extract the fields array

            var fields = jsonObject["data"];// ["attributes"]["fields"] as JArray;

            // Create a new list for the transformed fields

            var newFields = new JArray();

            // Add only the fields that are needed in the new structure (id 2, 3, 4)

            foreach (var field in fields)
            {
                var id = field["id"]?.ToString();

                if (id == "2" || id == "3" || id == "4")

                {
                    if (field["attributes"]["content"]?["value"] == null)
                    {
                        continue;
                    }

                    newFields.Add(new JObject
                    {

                        ["id"] = field["id"],

                        ["content"] = new JObject
                        {

                            ["value"] = field["attributes"]["content"]?["value"]?.ToString()

                        }
                    });
                }
            }

            // Build the new JSON structure as per your exact requirement
           
            if (trgchemid != "")
            {

                var transformedJson = new JObject
                {
                    ["data"] = new JObject
                    {
                        ["type"] = "sample",

                        ["attributes"] = new JObject
                        {
                            ["stoicRef"] = new JObject
                            {
                                ["eid"] = trgchemid,
                                ["rowId"] = stoicrowid
                            }
                        },
                        ["relationships"] = new JObject
                        {
                            ["ancestors"] = new JObject
                            {
                                ["data"] = new JArray
                        {
                            new JObject
                            {
                                ["type"] = "experiment",  // Corrected to 'experiment'

                                ["id"] = experimentId//"experiment:31669ef1-0d1f-4a57-8bac-70aa1e215787"  // Replace with the actual experiment ID

                            }
                        }
                            },

                            ["template"] = new JObject
                            {
                                ["data"] = new JObject
                                {
                                    ["type"] = "sample",
                                    ["id"] = sampleId
                                }
                            }
                        }
                    }
                };

                // Return the transformed JSON as a string

                return transformedJson.ToString();
            }
            else
            {
                var transformedJson = new JObject
                {
                    ["data"] = new JObject
                    {
                        ["type"] = "sample",

                        ["attributes"] = new JObject
                        {
                            ["fields"] = newFields
                        },
                        ["relationships"] = new JObject
                        {
                            ["ancestors"] = new JObject
                            {
                                ["data"] = new JArray
                        {
                            new JObject
                            {
                                ["type"] = "experiment",  // Corrected to 'experiment'

                                ["id"] = experimentId//"experiment:31669ef1-0d1f-4a57-8bac-70aa1e215787"  // Replace with the actual experiment ID

                            }
                        }
                            },

                            ["template"] = new JObject
                            {
                                ["data"] = new JObject
                                {
                                    ["type"] = "sample",
                                    ["id"] = sampleId
                                }
                            }
                        }
                    }
                };

                // Return the transformed JSON as a string

                return transformedJson.ToString();
            }
          
        }

        public static string ExtractGuidFromUrl(string url)
        {
            // Regular expression to match "sample:<GUID>"
            var pattern = @"sample:([a-fA-F0-9\-]{36})";

            // Create a Regex object
            var regex = new Regex(pattern);

            // Match the URL
            var match = regex.Match(url);

            // If a match is found, return the GUID part
            if (match.Success)
            {
                return match.Groups[1].Value;  // Return the extracted GUID
            }

            // Return null if no match is found
            return null;
        }
        public static MessageResponse PATCHContentToServiceToken(string url, string documentJSON, string token)
        {
            ServicePointManager.Expect100Continue = true;
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            MessageResponse messageResponse = new MessageResponse("Completed", string.Empty);

            try
            {
                using (HttpClient client = new HttpClient())
                {
                    HttpResponseMessage response;
                    var request = new HttpRequestMessage(new HttpMethod("PATCH"), url);
                    request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                    request.Content = new StringContent(documentJSON, System.Text.Encoding.UTF8, "application/vnd.api+json");
                    response = client.SendAsync(request).Result;


                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
                        messageResponse.Data = response.Content.ReadAsStringAsync().Result;
                        return messageResponse;
                    }
                    else
                    {
                        messageResponse.Status = "Failed";
                        messageResponse.Data = response.Content.ReadAsStringAsync().Result;
                        //Common.LogHelper.AddLineToLog(messageResponse.Data);
                        return messageResponse;
                    }
                }
            }

            catch (TimeoutException timeEx)
            {
                messageResponse.Data = timeEx.ToString();
                messageResponse.Status = "Failed";
                //Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                Thread.Sleep(1000);
                Console.WriteLine("Timeout occurred retrying...");

                return PATCHContentToService(url, documentJSON, token);
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.ToString();
                messageResponse.Status = "Failed";
                //Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
        }
        private static MessageResponse PATCHContentToService(string url, string documentJSON, string apiKey)
        {
            ServicePointManager.Expect100Continue = true;
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            MessageResponse messageResponse = new MessageResponse("Completed", string.Empty);

            try
            {
                using (HttpClient client = new HttpClient())
                {
                    HttpResponseMessage response;
                    var request = new HttpRequestMessage(new HttpMethod("PATCH"), url);
                    request.Headers.Add("x-api-key", apiKey);
                    request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));
                    request.Content = new StringContent(documentJSON, System.Text.Encoding.UTF8, "application/vnd.api+json");
                    response = client.SendAsync(request).Result;


                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
                        messageResponse.Data = response.Content.ReadAsStringAsync().Result;
                        return messageResponse;
                    }
                    else
                    {
                        messageResponse.Status = "Failed";
                        messageResponse.Data = response.Content.ReadAsStringAsync().Result;
                        //Common.LogHelper.AddLineToLog(messageResponse.Data);
                        return messageResponse;
                    }
                }
            }

            catch (TimeoutException timeEx)
            {
                messageResponse.Data = timeEx.ToString();
                messageResponse.Status = "Failed";
                //Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                Thread.Sleep(1000);
                Console.WriteLine("Timeout occurred retrying...");

                return PATCHContentToService(url, documentJSON, apiKey);
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.ToString();
                messageResponse.Status = "Failed";
                //Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
        }
        public async Task CreateEntity(ISNBEntity? entity, Dictionary<string, string> userzkeyz, ISNBEntity? template = null, Dictionary<string, string>? customFieldsValues = null, Dictionary<string, string>? dctChildPage = null, Dictionary<string, string>? dctChildNameIndex = null, Dictionary<string, string>? dctTargetPageIdNames = null, bool skipCreateExisting = false, bool addMissingObjects = false, bool overwrtieExperiments = false, bool skipLinks = false, bool isTemplate = false)
        {
            try
            {
                bool addedAsFile = false;
                if (entity != null)
                {
                    // TODO: Create the contents of the field.
                    if (entity is SNBContent field)
                    {

                        if (field.SourceTenantAttributes!.ContainsKey("data"))
                        {
                            string contentsRelativePath = "";
                            try
                            {
                                if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Worksheet, true) == 0)
                                {
                                    contentsRelativePath = "/api/rest/v1.0/worksheet/" + field.SourceTenantAttributes!["eid"];
                                }
                                else if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                                { contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString(); }
                                else
                                { contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString(); }
                            }
                            catch (Exception)
                            {

                            }
                            var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                           resilientPolicies: signalsResilientPolicies,
                                                                                                           tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                           bearerToken: SourceTenantBearerToken!,
                                                                                                           contentsLink: contentsRelativePath,
                                                                                                           cancellationToken: SignalsCancellationToken);

                            if (getFieldContents.Outcome == OutcomeType.Successful)
                            {

                                string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");
                                //string temporaryFolder = System.IO.Path.Combine("C:\\temp\\Pesto2026\\files", "SNBTransferTool", InstanceId.ToString(), "Contents");

                                if (!Directory.Exists(temporaryFolder))
                                    Directory.CreateDirectory(temporaryFolder);

                                string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                   string.Join("_", field.SourceTenantAttributes["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars())).replace("ü", "u"));// + System.IO.Path.GetExtension(contentsRelativePath).replace("ü", "u");


                                //set exact extension and ensure no duplicate extension set
                                if (!System.IO.Path.HasExtension(localContentsFilePath))
                                {
                                    localContentsFilePath = localContentsFilePath + System.IO.Path.GetExtension(contentsRelativePath).replace("ü", "u");
                                }


                                using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                                {
                                    using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                    await downloadFileContents.CopyToAsync(contentsFileStream);
                                    contentsFileStream.Close();
                                }

                                if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0 && field.SourceTenantAttributes["data"]!.AsObject().ContainsKey("stoichiometry"))
                                {
                                    var getStoichiometryContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                                            resilientPolicies: signalsResilientPolicies,
                                                                                                                            tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                                            bearerToken: SourceTenantBearerToken!,
                                                                                                                            field.SourceTenantAttributes["data"]!.AsObject()["stoichiometry"]!.ToString(),
                                                                                                                            cancellationToken: SignalsCancellationToken);

                                    field.TargetTenantAttributes!.Add("drawingContent", File.ReadAllText(localContentsFilePath));
                                    field.TargetTenantAttributes!.Add("drawingContentType", "chemical/x-cdxml");
                                    field.TargetTenantAttributes!.Add("stoichiometry", JsonNode.Parse(await getStoichiometryContents.Result.Content.ReadAsStringAsync())!.AsObject());
                                    //get mime type
                                    if (field.SourceTenantAttributes["data"]!.AsObject()["drawingContentType"].ToString() == "chemical/x-mdl-molfile" || field.SourceTenantAttributes["data"]!.AsObject()["drawingContentType"].ToString() == "chemical/x-mdl-rxnfile")
                                    {
                                        addedAsFile = true;
                                        
                                        string pageid = ""; string index = "-1";
                                        if (dctChildPage != null)
                                        {
                                            pageid = dctChildPage[entity.Name];
                                        }
                                        if (dctChildNameIndex != null)
                                        {
                                            index = dctChildNameIndex[entity.Name];
                                        }
                                        string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + field.SourceTenantAttributes["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                        if (pageid != "")
                                        {

                                            var r = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + entity.ParentEntity.TargetTenantUniqueIdentifier + "/children/" + entity.Name + "?pageId=" + pageid + "&pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                        }
                                        else
                                        {
                                            var r = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + entity.ParentEntity.TargetTenantUniqueIdentifier + "/children/" + entity.Name + "?pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);

                                        }
                                      
                                    }
                                }
                                else
                                {
                                    if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Text, true) == 0)
                                    {
                                        var htmlDocument = new HtmlAgilityPack.HtmlDocument();
                                        htmlDocument.Load(localContentsFilePath);
                                        HtmlNodeCollection spans = htmlDocument.DocumentNode.SelectNodes("//span");
                                        if (spans != null)
                                        {
                                            // Here we check if the referenced field already exists in target tenant
                                            foreach (HtmlNode currentSpan in spans)
                                            {
                                                if (currentSpan.Attributes.Contains("data-reactionid"))
                                                {
                                                    SNBContent? referencedField = ((SNBExperiment)entity.ParentEntity!).Fields.Find(f => string.Compare(f.SourceTenantUniqueIdentifier, currentSpan.Attributes["data-reactionid"].Value, true) == 0);
                                                    if (referencedField != null && !string.IsNullOrEmpty(referencedField.TargetTenantUniqueIdentifier))
                                                    {
                                                        var targetReference = ((SNBExperiment)entity.ParentEntity!).TargetTenantInternalReferences.Find(
                                                            i => string.Compare(i.Eid, referencedField.TargetTenantUniqueIdentifier) == 0 && string.Compare(i.Value, currentSpan.InnerText) == 0
                                                        );

                                                        if (targetReference != null)
                                                        {
                                                            currentSpan.Attributes["data-reactionid"].Value = targetReference.Eid;
                                                            currentSpan.Attributes["data-id"].Value = targetReference.Reference;
                                                        }
                                                    }
                                                    else
                                                    {
                                                        currentSpan.Attributes.Remove("contenteditable");
                                                        currentSpan.Attributes.Remove("title");
                                                        currentSpan.Attributes.Remove("data-type");
                                                        currentSpan.Attributes.Remove("data-reactionid");
                                                        currentSpan.Attributes.Remove("data-id");
                                                        currentSpan.Attributes.Remove("data-mce-contenteditable");
                                                    }
                                                }
                                                else
                                                {
                                                    currentSpan.Attributes.Remove("contenteditable");
                                                    currentSpan.Attributes.Remove("title");
                                                    currentSpan.Attributes.Remove("data-type");
                                                    currentSpan.Attributes.Remove("data-reactionid");
                                                    currentSpan.Attributes.Remove("data-id");
                                                    currentSpan.Attributes.Remove("data-mce-contenteditable");
                                                }
                                            }
                                            htmlDocument.Save(localContentsFilePath);
                                        }
                                        string fname = entity.Name;// entity.Name.Replace("#","").Replace("/","");
                                        bool rename = false;
                                        string trgPageId = "";


                                        if (entity.Name.Contains("#") || entity.Name.Contains("/"))
                                        {
                                            fname = entity.Name.Replace("#", "").Replace("/", "");
                                            rename = true;
                                        }
                                        string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + field.SourceTenantAttributes["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                        string pageid = ""; string index = "-1";
                                        if (dctChildPage != null)
                                        {
                                            pageid = dctChildPage[entity.Name];
                                        }
                                        if (dctChildNameIndex != null)
                                        {
                                            index = dctChildNameIndex[entity.Name];
                                        }
                                        //if (pageid != "")
                                        //{
                                        string fId = await UploadFieldContents(field.TargetTenantAttributes["type"]!.ToString(), entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), localContentsFilePath, contentType, fname, pageid, index, skipLinks);
                                        field.TargetTenantAttributes!.Add("contents_uuid", fId);
                                        field.TargetTenantAttributes.Add("eid", fId);
                                        if (rename)
                                        {
                                            Dictionary<string, string> dctHeaders11 = new()
{
    { "content-type", "application/vnd.api+json" }
                    };
                                            string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + entity.Name + "\"       }     }       ] }";
                                            string results = ServiceCalls.ServiceCalls.PatchProp(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + fId + "/properties?force=true", dctHeaders11, jsoninput, null, TargetTenantBearerToken);
                                        }
                                    }
                                    else if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Grid, true) == 0)
                                    {
                                        //EOR handle grids and sets the correct links ids
                                        bool updateJson = false;
                                        //Read the json created on the temp directory
                                        string jsonString = File.ReadAllText(localContentsFilePath);
                                        JsonNode json = JsonNode.Parse(jsonString);
                                        List<string> listTargetValue = new List<string>();
                                        List<string> listLinkColId = new List<string>();
                                        // Find GUID where editor is "link"
                                        JsonNode? configNode = json["config"]?["col"];
                                        string linkGuid = "";
                                        if (configNode != null)
                                        {
                                            foreach (var property in configNode.AsObject())
                                            {
                                                if (property.Value?["editor"]?.ToString() == "link")
                                                {
                                                    linkGuid = property.Key;
                                                    listLinkColId.Add(linkGuid);

                                                }
                                            }
                                        }

                                        foreach (string linkGuid1 in listLinkColId)
                                        {
                                            JsonArray? rows = json["rows"]?.AsArray();
                                            if (rows != null)
                                            {
                                                foreach (JsonNode row in rows)
                                                {
                                                    JsonNode? column = row[linkGuid1];
                                                    if (column != null)// && column["user"]?.ToString() == targetValue)
                                                    {
                                                        string targetValue = column["user"]?.ToString();
                                                        string[] arrDeletedMaterials = { "E00215-01", "E01048-09", "P-00174-004", "P-00293-005", "P-00413-002", "P-00413-003", "P-00413-004", "P-00441-002", "P-00441-012", "P-00521-001", "P-00521-002", "P-00531-003" };
                                                        if (!arrDeletedMaterials.Contains(targetValue))
                                                        {


                                                            //get the new guid from the target tenant by the entity link name
                                                            if (skipLinks)
                                                            {
                                                                //skip links otherwise if the link does not exist the application will throw an error and cancel the creation
                                                            }
                                                            else
                                                            {
                                                                string newLinkId = await GetEntityByNameAsync(targetValue, entity.ParentEntity.Name);
                                                                if (!string.IsNullOrEmpty(newLinkId))
                                                                {
                                                                    //set newLinkIdFromTargetTenant
                                                                    column["value"] = newLinkId;
                                                                    updateJson = true;
                                                                }
                                                            }
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                        //overwrite the json file
                                        if (updateJson)
                                        { File.WriteAllText(localContentsFilePath, json.ToString()); }

                                        var srctemplate = await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());
                                        var trgtemplate = await GetTemplateMetadataByNameAsync(srctemplate, "grid");
                                        Dictionary<string, string> dctHeaders = new()
                                        {
                                            //{ "content-type", "application/vnd.api+json" }
                                        };
                                        string pageid = ""; string index = "-1";
                                        if (dctChildPage != null)
                                        {
                                            pageid = dctChildPage[entity.Name];
                                        }
                                        if (dctChildNameIndex != null)
                                        {
                                            index = dctChildNameIndex[entity.Name];
                                        }
                                        //create grid on target
                                        string creategridurl = TargetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + trgtemplate.TargetTenantUniqueIdentifier + "&pageId=" + pageid + "&pageOffset=" + index;
                                        string creategridjson = "{\"type\":\"grid\",\"name\":\"" + entity.Name + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + entity.SourceTenantUniqueIdentifier + "\\\"}\",\"ancestors\":[{\"eid\":\"" + entity.ParentEntity.TargetTenantUniqueIdentifier + "\",\"name\":\"" + entity.ParentEntity.Name + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
                                        var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, TargetTenantBearerToken);

                                        JObject createdgridobj = JObject.Parse(createdgrid);
                                        string patchurl = TargetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
                                        dctHeaders = new()
                                        {
                                             { "content-type", "application/json" }
                                        };
                                        var cols = "{\"cols\":" + json["cols"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
                                        var addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, TargetTenantBearerToken);
                                        string correctdigest = "";
                                        //first try will return error digest with the correct digest in the message so extract it and retry
                                        string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
                                        string splitstring = arr22[1];
                                        string digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);
                                        if (addColumns == null || addColumns.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, TargetTenantBearerToken);
                                        }
                                        if (addColumns.Contains("and expected digests"))
                                        {

                                            correctdigest = addColumns.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                            patchurl = patchurl.Replace(digest, correctdigest);
                                            addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, TargetTenantBearerToken);
                                        }
                                        if (correctdigest == "")
                                        {
                                            correctdigest = digest;
                                        }
                                        //add rows from csv
                                        if (json["rows"] != null)
                                        {
                                            string jsoninputrows = "{\"cols\":" + json["cols"].ToJsonString() + ",\"config\":{\"version\":3},\"rows\":" + json["rows"]?.ToJsonString() + "}";
                                            var addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, jsoninputrows, null, TargetTenantBearerToken);
                                            if (addRows.Contains(":404"))
                                            {
                                                addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, jsoninputrows, null, TargetTenantBearerToken);
                                            }
                                            //first try will return error digest with the correct digest in the message so extract it and retry
                                            if (addRows.Contains("and expected digests"))
                                            {
                                                string[] arr222 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
                                                string splitstring222 = arr222[1];
                                                string digest222 = splitstring.Substring(splitstring.LastIndexOf("/") + 1);
                                                correctdigest = addRows.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                                patchurl = patchurl.Replace(digest222, correctdigest);

                                                addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, jsoninputrows, null, TargetTenantBearerToken);
                                            }

                                            JsonNode jsonrows = JsonNode.Parse(addRows); field.TargetTenantAttributes!.Add("contents_uuid", jsonrows["eid"].ToString());
                                            field.TargetTenantAttributes.Add("eid", jsonrows["eid"].ToString());
                                            //string result = await UpdateEntityLocationAsync(TargetTenantBaseAddress, TargetTenantBearerToken, jsonrows["eid"].ToString(), pageid, Convert.ToInt32(index), digest);
                                            //// Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                            ////await RefreshEntityAttributesFromTargetTenant(e);
                                            //if (result.Contains("error") || result.Contains("404"))
                                            //{
                                            //    Process bprocess = Process.Start(new ProcessStartInfo { FileName = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + entity.ParentEntity.TargetTenantUniqueIdentifier + "?focus=" + jsonrows["eid"].ToString(), UseShellExecute = true });
                                            //    await Task.Delay(10000);
                                            //    string resultHandle = await UpdateEntityLocationAsync(TargetTenantBaseAddress, TargetTenantBearerToken, jsonrows["eid"].ToString(), pageid, Convert.ToInt32(index), digest);
                                            //    // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                            //    //await RefreshEntityAttributesFromTargetTenant(experiment);
                                            //    if (resultHandle.Contains("error") || resultHandle.Contains("404") && !(resultHandle.startswith("{\"links\"")))
                                            //    {
                                            //        throw new InvalidOperationException($"Error while updating location of entity {jsonrows["eid"].ToString()}");
                                            //    }
                                            //}
                                        }
                                        else
                                        {
                                            //string pageid = ""; string index = "-1";
                                            //if (dctChildPage != null)
                                            //{
                                            //    pageid = dctChildPage[entity.Name];
                                            //}
                                            //if (dctChildNameIndex != null)
                                            //{
                                            //    index = dctChildNameIndex[entity.Name];
                                            //}

                                            JsonNode jsoncolsss = JsonNode.Parse(addColumns); field.TargetTenantAttributes!.Add("contents_uuid", jsoncolsss["eid"].ToString());
                                            field.TargetTenantAttributes.Add("eid", jsoncolsss["eid"].ToString());
                                            //string result = await UpdateEntityLocationAsync(TargetTenantBaseAddress, TargetTenantBearerToken, jsoncolsss["eid"].ToString(), pageid, Convert.ToInt32(index), digest);
                                            //// Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                            ////await RefreshEntityAttributesFromTargetTenant(e);
                                            //if (result.Contains("error") || result.Contains("404"))
                                            //{
                                            //    Process bprocess = Process.Start(new ProcessStartInfo { FileName = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + entity.ParentEntity.TargetTenantUniqueIdentifier + "?focus=" + jsoncolsss["eid"].ToString(), UseShellExecute = true });
                                            //    await Task.Delay(10000);
                                            //    string resultHandle = await UpdateEntityLocationAsync(TargetTenantBaseAddress, TargetTenantBearerToken, jsoncolsss["eid"].ToString(), pageid, Convert.ToInt32(index), digest);
                                            //    // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                            //    //await RefreshEntityAttributesFromTargetTenant(experiment);
                                            //    if (resultHandle.Contains("error") || resultHandle.Contains("404") && !(resultHandle.startswith("{\"links\"")))
                                            //    {
                                            //        throw new InvalidOperationException($"Error while updating location of entity {jsoncolsss["eid"].ToString()}");
                                            //    }
                                            //}
                                        }

                                        ////                                        //var trgtemplate =await GetEntityByNameAsync(srctemplate,"");
                                        ////                                        string payload1 = "{   \"data\": {     \"type\": \"grid\",     \"attributes\": {       \"name\": \"" + entity.Name + "\"     },     \"relationships\": {       \"ancestors\": {         \"data\": [           {             \"type\": \"experiment\",             \"id\": \"" + entity.ParentEntity.TargetTenantUniqueIdentifier + "\"           }         ]       },       \"template\": {         \"data\": {           \"type\": \"grid\",           \"id\": \"" + trgtemplate.TargetTenantUniqueIdentifier.ToString() + "\"         }       }     }   } }";


                                        ////                                        var srcGridColumns = await GetApiRequestAsync(SourceTenantBaseAddress + "/api/rest/v1.0/adt/" + entity.SourceTenantAttributes["eid"].ToString() + "/_column", SourceTenantBearerToken);

                                        ////                                        string pageid= dctChildPage[entity.Name];
                                        ////                                        string pagename =dctTargetPageIdNames[pageid];

                                        ////                                        JsonObject fieldLayout = JsonNode.Parse(field.TargetTenantAttributes!["layout"]!.ToString())!.AsObject();
                                        ////                                        JsonObject namedLayoutObject = new()
                                        ////                                    {
                                        ////                                        { "id", fieldLayout["id"]!.ToString() },
                                        ////                                        { "fname", field.TargetTenantAttributes["name"]!.ToString() }
                                        ////                                    };

                                        ////                                        JsonObject updatedLayout = JsonNode.Parse(entity.ParentEntity.TargetTenantAttributes!["layout"]!.ToString())!.AsObject();
                                        ////                                        JsonArray pages = updatedLayout!["pages"]!.AsArray();
                                        ////                                        JsonArray elements = updatedLayout!["elements"]!.AsArray();
                                        ////                                        JsonObject? targetPage = pages.Select(x => x!.AsObject()).ToList().Find(p => string.Compare(p["name"]!.ToString(), pagename, true) == 0);

                                        ////                                        targetPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());
                                        ////                                        elements.Add(namedLayoutObject);
                                        ////                                        entity.ParentEntity.TargetTenantAttributes.Add("newLayout", updatedLayout.ToJsonString());

                                        ////                                        var patchExperimentLayout = await SignalsCommonHttpMethods.UpdateExperimentLayout(client: signalsHttpClient!,
                                        ////                                                                                                                          resilientPolicies: signalsResilientPolicies,
                                        ////                                                                                                                          tenantBaseAddress: TargetTenantBaseAddress!,
                                        ////                                                                                                                          bearerToken: TargetTenantBearerToken!,
                                        ////                                                                                                                      experiment:    (entity.ParentEntity as SNBExperiment) ,
                                        ////                                                                                                                          cancellationToken: SignalsCancellationToken);
                                        ////                                        if (patchExperimentLayout.Outcome == OutcomeType.Successful)
                                        ////                                            entity.ParentEntity.TargetTenantAttributes = JsonNode.Parse(await patchExperimentLayout.Result.Content.ReadAsStringAsync())!.AsObject();
                                        ////                                        //var trgtemplatejson = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + trgtemplate.TargetTenantUniqueIdentifier.ToString() + "/export?format=csv", dctHeaders, TargetTenantBearerToken, "token");
                                        ////                                        //await UpdateEntityLayout(LayoutOperations.AddElement, entity, pagename);

                                        ////                                        var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFile(client: signalsHttpClient!,
                                        ////                                                                   resilientPolicies: signalsResilientPolicies,
                                        ////                                                                   tenantBaseAddress: TargetTenantBaseAddress!,
                                        ////                                                                   bearerToken: TargetTenantBearerToken!,
                                        ////                                                                   fileName: SignalsCommonHttpMethods.Slugify(entity.SourceTenantUniqueIdentifier!),
                                        ////                                                                   mediaType: "text/csv",
                                        ////                                                                   filePath: localContentsFilePath,
                                        ////                                                                   cancellationToken: SignalsCancellationToken);
                                        ////                                        string girdjsonstring = await uploadFileToTenant.Result.Content.ReadAsStringAsync();
                                        ////                                        var gridjson = JsonNode.Parse(girdjsonstring);
                                        ////                                        string gridid = gridjson!.AsObject()["uuid"]!.ToString();
                                        ////                                        field.TargetTenantAttributes!.Add("contents_uuid", gridid);

                                        ////                                        var resupload = await SignalsCommonHttpMethods.CreateEntity(client: signalsHttpClient!,
                                        ////resilientPolicies: signalsResilientPolicies,
                                        ////                                                                                    tenantBaseAddress: TargetTenantBaseAddress!,
                                        ////                                                                                    bearerToken: TargetTenantBearerToken!,
                                        ////                                                                                    entity: entity,
                                        ////                                                                                    entityTemplate: null,
                                        ////                                                                                    entityFields: null,
                                        ////                                                                                    cancellationToken: SignalsCancellationToken);
                                        ////                                        string girdresstring = await resupload.Result.Content.ReadAsStringAsync();
                                        ////                                        var gridresjson = JsonNode.Parse(girdresstring);
                                        ////                                        string grideid = gridresjson["eid"].ToString();
                                        ////                                        field.TargetTenantAttributes.Add("eid", grideid);
                                        //var grid = await SignalsCommonHttpMethods.CreateGridMigration(client: signalsHttpClient!,
                                        //                                                               resilientPolicies: signalsResilientPolicies,
                                        //                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                        //                                                               token:TargetTenantBearerToken,
                                        //                                                               entity: entity,
                                        //                                                               payload1: payload1,
                                        //                                                               entityFields: customFieldsValues,
                                        //                                                               cancellationToken: SignalsCancellationToken);
                                        //var targetgrid = await grid.Result.Content.ReadAsStringAsync();
                                        //JsonNode jsonTrgGrid = JsonNode.Parse(targetgrid);


                                        //                        //var grid = await SignalsCommonHttpMethods.CreateEntityMigrationUserAPIKEY(client: signalsHttpClient!,
                                        //                        //resilientPolicies: signalsResilientPolicies,
                                        //                        //tenantBaseAddress: TargetTenantBaseAddress!,
                                        //                        //apikey: "OV57VUOUUJQN8AXKmSwUMhXtW0AK7X6BOXUh5itxm6MOhyBl7BwQljjgKKuWzvwzMTH+tA==",
                                        //                        //entity: entity,
                                        //                        //entityTemplate: template,
                                        //                        //entityFields: customFieldsValues,
                                        //                        //cancellationToken: SignalsCancellationToken);
                                        //                        var trgGridColumns = await GetApiRequestAsync(TargetTenantBaseAddress + "/api/rest/v1.0/adt/" + jsonTrgGrid["data"]["id"].ToString() + "/_column", TargetTenantBearerToken);





                                        //         var pres =  PATCHContentToServiceToken(TargetTenantBaseAddress, json.ToString(), TargetTenantBearerToken);

                                        //AFTER PATCHING RELOCATE GRID

                                    }
                                    else if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Worksheet, true) == 0)
                                    {

                                        //EOR adding materials here

                                        bool updateJson = false;
                                        //Read the json created on the temp directory
                                        string jsonString = File.ReadAllText(localContentsFilePath);
                                        JsonNode json = JsonNode.Parse(jsonString);
                                        string templateId = field.SourceTenantAttributes["systemTemplate"]["eid"].ToString();
                                        contentsRelativePath = "/api/rest/v1.0/worksheet/" + templateId;

                                        var temp = await GetEntityByIdAsync(templateId);
                                        var trgTemplate = await GetTemplateMetadataByNameAsync(temp, "worksheet");
                                        var trgTemplateId = trgTemplate.TargetTenantAttributes["eid"].ToString();
                                        string tempUrl = "/api/rest/v1.0/worksheet/" + trgTemplateId + "";
                                        var getTrgContentsTemplate = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                       bearerToken: TargetTenantBearerToken!,
                                                                                                       contentsLink: tempUrl,
                                                                                                       cancellationToken: SignalsCancellationToken);

                                        if (getTrgContentsTemplate.Outcome == OutcomeType.Successful)
                                        {

                                            var targetWorksheet = await getTrgContentsTemplate.Result.Content.ReadAsStringAsync();
                                            JsonNode jsonTrgWrk = JsonNode.Parse(targetWorksheet);
                                            StringBuilder stringBuilder = new StringBuilder();
                                            var srcFields = json["data"]["attributes"]["fields"];
                                            string trgExperimentId = entity.ParentEntity.TargetTenantUniqueIdentifier;

                                            foreach (var fld in jsonTrgWrk["included"][1]["attributes"]["fieldsDefinition"].AsArray())
                                            {
                                                List<string> listStrNames = srcFields.AsArray().Select(x => x["name"].ToString()).ToList();
                                                var srcMatchedFld = srcFields.AsArray().Where(x => x["name"].ToString() == fld["title"].ToString()).ToList();

                                                if (srcMatchedFld.Count > 0)
                                                {
                                                    if (srcMatchedFld[0]["content"]["value"] != null)
                                                    {
                                                        if (fld["type"].ToString() == "numeric")
                                                        {
                                                            stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":" + srcMatchedFld[0]["content"]["value"].ToString() + "}},");
                                                        }
                                                        else if (fld["type"].ToString() == "link")
                                                        {
                                                            //var referece = await GetEntityByIdAsync(srcMatchedFld[0]["content"]["value"].ToString());
                                                            stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + srcMatchedFld[0]["content"]["value"].ToString() + "\"}},");
                                                        }
                                                        else
                                                        {
                                                            stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + srcMatchedFld[0]["content"]["value"].ToString() + "\"}},");
                                                        }

                                                    }
                                                }
                                            }
                                            string createLayout = "{\"data\": {\"type\": \"worksheet\",\"attributes\": {\"fields\": [  ]},   \"relationships\": {\"ancestors\": {\"data\": [{\"type\": \"experiment\",\"id\": \"" + trgExperimentId + "\"}]},\"template\": {\"data\": {\"type\": \"worksheet\",\"id\": \"" + trgTemplateId + "\"         }       }     }   } }";
                                            string pageid = ""; string index = "-1";
                                            if (dctChildPage != null)
                                            {
                                                pageid = dctChildPage[entity.Name];
                                            }
                                            if (dctChildNameIndex != null)
                                            {
                                                index = dctChildNameIndex[entity.Name];
                                            }
                                            string response = await CreateEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, createLayout, pageid,index);
                                            
                                                JsonNode jsonNewTrgWrk = JsonNode.Parse(response);
                                            string newWorksheetId = jsonNewTrgWrk["data"]["id"].ToString();
                                            string patchLayout = "{\"data\": {\"type\": \"worksheet\",\"id\":\"" + newWorksheetId + "\",\"attributes\": {\"fields\": [" + stringBuilder.ToString().TrimEnd(',') + " ]    }   } }";
                                            string responsePatch = await CreateWorksheetAsync(TargetTenantBaseAddress, TargetTenantBearerToken, newWorksheetId, patchLayout);

                                        }
                                    }
                                    else
                                    if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Text, true) == 0)
                                    {
                                        string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + field.SourceTenantAttributes["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                        string pageid = ""; string index = "-1";
                                        if (dctChildPage != null)
                                        {
                                            pageid = dctChildPage[entity.Name];
                                        }
                                        if (dctChildNameIndex != null)
                                        {
                                            index = dctChildNameIndex[entity.Name];
                                        }
                                        //if (pageid != "")
                                        //{
                                        string fId = await UploadFieldContents(field.TargetTenantAttributes["type"]!.ToString(), entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), localContentsFilePath, contentType, entity.Name, pageid, index, skipLinks);
                                        field.TargetTenantAttributes!.Add("contents_uuid", fId);
                                        field.TargetTenantAttributes.Add("eid", fId);
                                        //}
                                        //else
                                        //{
                                        //    //await PATCHContentToService()
                                        //    //field.TargetTenantAttributes!.Add("contents_uuid", await UploadFieldContentsApiKey(field.TargetTenantAttributes["type"]!.ToString(), entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), localContentsFilePath, contentType, entity.Name, "OV57VUOUUJQN8AXKmSwUMhXtW0AK7X6BOXUh5itxm6MOhyBl7BwQljjgKKuWzvwzMTH+tA=="));
                                        //    field.TargetTenantAttributes!.Add("contents_uuid", await UploadFieldContents(field.TargetTenantAttributes["type"]!.ToString(), entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), localContentsFilePath, contentType, entity.Name, skipLinks));
                                        //}
                                        //if (addMissingObjects)
                                        //{

                                        //    field.TargetTenantAttributes.Add("eid", field.TargetTenantAttributes["type"].ToString() + ":" + field.TargetTenantAttributes["contents_uuid"].ToString().Split(':')[0]);
                                        //    //field.TargetTenantUniqueIdentifier = field.TargetTenantAttributes["type"].ToString() + ":" + field.TargetTenantAttributes["contents_uuid"].ToString().Split(':')[0];
                                        //}
                                    }
                                    else
                                    {
                                        //get mime type
                                        string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + field.SourceTenantAttributes["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                        string fname = entity.Name;// entity.Name.Replace("#","").Replace("/","");
                                        bool rename = false;
                                        string trgPageId = "";
                                        string index = "";

                                        if (entity.Name.Contains("#") || entity.Name.Contains("/"))
                                        {
                                            fname = entity.Name.Replace("#", "").Replace("/", "");
                                            rename = true;
                                        }
                                        if (dctChildPage != null)
                                        {
                                            trgPageId = dctChildPage[entity.Name];
                                        }
                                        if (dctChildNameIndex != null)
                                        {
                                            index = dctChildNameIndex[entity.Name];
                                        }
                                        string res = "";
                                        if (trgPageId == "")
                                        {
                                            res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                        }
                                        else
                                        {
                                            if (index == "")
                                            { res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType); }
                                            else
                                            {
                                                res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                            }
                                        }
                                        if (res.Contains("Unexpected Error: Object reference not set to an instance of an object."))
                                        {
                                            res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                        }
                                        string fileeid = "";
                                        if (res == null || res.Contains("The SSL connection could not be established, see inner exception"))
                                        {
                                            if (trgPageId == "")
                                            {
                                                res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                            }
                                            else
                                            {
                                                if (index == "")
                                                { res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType); }
                                                else
                                                {
                                                    res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                                }
                                            }

                                        }


                                        if (res != null)
                                        {

                                            if (res.Contains("Digest is mismatch"))
                                            {
                                                if (trgPageId == "")
                                                {
                                                    res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                                }
                                                else
                                                {
                                                    if (index == "")
                                                    { res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType); }
                                                    else
                                                    {
                                                        res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                                    }
                                                }



                                            }
                                            if (res == null || res.Contains("The SSL connection could not be established, see inner exception")||res.Contains("Digest is mismatch"))
                                            {
                                                if (trgPageId == "")
                                                {
                                                    res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                                }
                                                else
                                                {
                                                    if (index == "")
                                                    { res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType); }
                                                    else
                                                    {
                                                        res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{entity.ParentEntity.TargetTenantUniqueIdentifier.ToString()}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                                                    }
                                                }


                                            }
                                            
                                                bool isGuid= Guid.TryParse(res.Split(':')[1], out Guid checkIfGuid);
                                            if (isGuid)
                                            {
                                                fileeid = res;
                                            }
                                            else
                                            {
                                                JObject jobj = JObject.Parse(res);
                                                fileeid = jobj["data"]["id"]!.ToString();
                                            }
                                            field.TargetTenantAttributes!.Add("contents_uuid", fileeid);
                                            field.TargetTenantAttributes.Add("eid", fileeid);
                                            if (rename)
                                            {
                                                Dictionary<string, string> dctHeaders11 = new()
{
    { "content-type", "application/vnd.api+json" }
                    };
                                                string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + entity.Name + "\"       }     }       ] }";
                                                string results = ServiceCalls.ServiceCalls.PatchProp(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + fileeid + "/properties?force=true", dctHeaders11, jsoninput, null, TargetTenantBearerToken);
                                            }
                                        }
                                        //https://sdevarchivals.signalsresearch.revvitycloud.eu/api/v1.0/entities/contents/grid:5eb85816-ed23-4378-b8b8-2c7a27500770/367c9306-a17a-4c7e-b512-44368800224d:ROtYjU3StMY_YFGQo1tTtGtwkadL9b9L/52278733/contents/HPLC%20Purification?digest=52278733
                                        //await PATCHContentToService()
                                        //field.TargetTenantAttributes!.Add("contents_uuid", await UploadFieldContentsApiKey(field.TargetTenantAttributes["type"]!.ToString(), entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), localContentsFilePath, contentType, entity.Name, "OV57VUOUUJQN8AXKmSwUMhXtW0AK7X6BOXUh5itxm6MOhyBl7BwQljjgKKuWzvwzMTH+tA=="));
                                        //field.TargetTenantAttributes!.Add("contents_uuid", await UploadFieldContentsChildren(field.TargetTenantAttributes["type"]!.ToString(), entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), localContentsFilePath, contentType, entity.Name, skipLinks));
                                        if (addMissingObjects)
                                        {
                                            field.TargetTenantAttributes.Add("eid", field.TargetTenantAttributes["contents_uuid"].ToString());
                                            //field.TargetTenantAttributes.Add("eid", field.TargetTenantAttributes["type"].ToString() + ":" + field.TargetTenantAttributes["contents_uuid"].ToString().Split(':')[0]);
                                            //field.TargetTenantUniqueIdentifier = field.TargetTenantAttributes["type"].ToString() + ":" + field.TargetTenantAttributes["contents_uuid"].ToString().Split(':')[0];
                                        }
                                    }
                                }

                                try
                                {
                                    File.Delete(localContentsFilePath);
                                }
                                catch (Exception ex)
                                {
                                    Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                                }
                            }
                        }
                    }
                    else if (entity is SNBJournalContent jrfield)
                    {
                        if (jrfield.SourceTenantAttributes!.ContainsKey("data"))
                        {
                            string contentsRelativePath = "";
                            try
                            {
                                contentsRelativePath = jrfield.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString();
                            }
                            catch (Exception)
                            {

                            }
                            var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                           resilientPolicies: signalsResilientPolicies,
                                                                                                           tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                           bearerToken: SourceTenantBearerToken!,
                                                                                                           contentsLink: contentsRelativePath,
                                                                                                           cancellationToken: SignalsCancellationToken);

                            if (getFieldContents.Outcome == OutcomeType.Successful)
                            {

                                string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                                if (!Directory.Exists(temporaryFolder))
                                    Directory.CreateDirectory(temporaryFolder);

                                string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                    string.Join("_", jrfield.SourceTenantAttributes["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);

                                using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                                {
                                    using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                    await downloadFileContents.CopyToAsync(contentsFileStream);
                                    contentsFileStream.Close();
                                }


                                if (string.Compare(jrfield.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Text, true) == 0)
                                {
                                    var htmlDocument = new HtmlAgilityPack.HtmlDocument();
                                    htmlDocument.Load(localContentsFilePath);
                                    HtmlNodeCollection spans = htmlDocument.DocumentNode.SelectNodes("//span");
                                    if (spans != null)
                                    {
                                        // Here we check if the referenced field already exists in target tenant
                                        foreach (HtmlNode currentSpan in spans)
                                        {
                                            if (currentSpan.Attributes.Contains("data-reactionid"))
                                            {
                                                SNBContent? referencedField = ((SNBExperiment)entity.ParentEntity!).Fields.Find(f => string.Compare(f.SourceTenantUniqueIdentifier, currentSpan.Attributes["data-reactionid"].Value, true) == 0);
                                                if (referencedField != null && !string.IsNullOrEmpty(referencedField.TargetTenantUniqueIdentifier))
                                                {
                                                    var targetReference = ((SNBExperiment)entity.ParentEntity!).TargetTenantInternalReferences.Find(
                                                        i => string.Compare(i.Eid, referencedField.TargetTenantUniqueIdentifier) == 0 && string.Compare(i.Value, currentSpan.InnerText) == 0
                                                    );

                                                    if (targetReference != null)
                                                    {
                                                        currentSpan.Attributes["data-reactionid"].Value = targetReference.Eid;
                                                        currentSpan.Attributes["data-id"].Value = targetReference.Reference;
                                                    }
                                                }
                                                else
                                                {
                                                    currentSpan.Attributes.Remove("contenteditable");
                                                    currentSpan.Attributes.Remove("title");
                                                    currentSpan.Attributes.Remove("data-type");
                                                    currentSpan.Attributes.Remove("data-reactionid");
                                                    currentSpan.Attributes.Remove("data-id");
                                                    currentSpan.Attributes.Remove("data-mce-contenteditable");
                                                }
                                            }
                                            else
                                            {
                                                currentSpan.Attributes.Remove("contenteditable");
                                                currentSpan.Attributes.Remove("title");
                                                currentSpan.Attributes.Remove("data-type");
                                                currentSpan.Attributes.Remove("data-reactionid");
                                                currentSpan.Attributes.Remove("data-id");
                                                currentSpan.Attributes.Remove("data-mce-contenteditable");
                                            }
                                        }
                                        htmlDocument.Save(localContentsFilePath);
                                    }
                                }
                                string pageid = ""; string index = "-1";
                                if (dctChildPage != null)
                                {
                                    pageid = dctChildPage[entity.Name];
                                }
                                if (dctChildNameIndex != null)
                                {
                                    index = dctChildNameIndex[entity.Name];
                                }
                                //get mime type
                                string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + jrfield.SourceTenantAttributes["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                                //jrfield.TargetTenantAttributes!.Add("contents_uuid", await UploadFieldContentsApiKey(jrfield.TargetTenantAttributes["type"]!.ToString(), entity.SourceTenantAttributes!["eid"]!.ToString(), localContentsFilePath, contentType, entity.Name, "OV57VUOUUJQN8AXKmSwUMhXtW0AK7X6BOXUh5itxm6MOhyBl7BwQljjgKKuWzvwzMTH+tA=="));
                                jrfield.TargetTenantAttributes!.Add("contents_uuid", await UploadFieldContents(jrfield.TargetTenantAttributes["type"]!.ToString(), entity.SourceTenantAttributes!["name"]!.ToString(), localContentsFilePath, contentType, entity.Name, pageid, index, skipLinks));


                                try
                                {
                                    File.Delete(localContentsFilePath);
                                }
                                catch (Exception ex)
                                {
                                    Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                                }
                            }
                        }
                    }
                    // Ensure sourceTenantAttributes and createdBy exist
                    JsonObject? sourceTenantAttributes = entity.SourceTenantAttributes;
                    string? modifiedAt = sourceTenantAttributes?["modifiedAt"]?.ToString();
                    string experimentName = entity.Name;

                    //get template fields
                    if (template != null)
                    {

                        var experimentsTemplateFields = await GetTemplateFieldsByIdAsync(template.TargetTenantUniqueIdentifier);

                        // Ensure targetTenantAttributes and fields exist
                        if (template != null)
                        {
                            if (!template.TargetTenantAttributes.ContainsKey("fields"))
                            {
                                template.TargetTenantAttributes["fields"] = new JsonObject();
                            }

                            if (template.TargetTenantAttributes["fields"] is JsonObject fields && sourceTenantAttributes["fields"] is JsonObject srcfields)
                            {
                                //handle properties with Links
                                JsonNode? templateFieldsJSON = JsonNode.Parse(experimentsTemplateFields!);
                                foreach (var obj in templateFieldsJSON["data"].AsArray())
                                {
                                    string type = obj["meta"]["definition"]["type"].ToString();
                                    //handle Legacy fields
                                    if (obj["attributes"]["name"].ToString().Contains("Legacy Creator"))
                                    {
                                        //entity.TargetTenantAttributes["fields"]["Legacy Creator"] = sourceTenantAttributes["createdBy"]["userName"]?.ToString();
                                        JsonObject? createdBy = sourceTenantAttributes?["createdBy"] as JsonObject;

                                        string? firstName = createdBy?["firstName"]?.ToString();
                                        string? lastName = createdBy?["lastName"]?.ToString();


                                        // Concatenate first and last name, handling possible null values
                                        entity.TargetTenantAttributes["fields"]["Legacy Creator"] = $"{firstName ?? ""} {lastName ?? ""}".Trim();
                                    }

                                    else if (obj["attributes"]["name"].ToString().Contains("Original Creation Date"))
                                    {
                                        entity.TargetTenantAttributes["fields"]["Original Creation Date"] = sourceTenantAttributes["createdAt"]?.ToString();
                                    }else if(obj["attributes"]["name"].ToString().Contains("Legacy Creation Date"))
                                    {
                                        entity.TargetTenantAttributes["fields"]["Legacy Creation Date"] = sourceTenantAttributes["createdAt"]?.ToString();

                                    }
                           
                                    else
                                    if (type == "internalRef")
                                    {
                                        if (skipLinks)
                                        { entity.TargetTenantAttributes["fields"][obj["attributes"]["name"].ToString()] = ""; }
                                        else
                                        {
                                            string name = obj["attributes"]["name"].ToString();
                                      
                                        
                                            string sourceFieldValue = srcfields[name].ToString();
                                            if (sourceFieldValue != "")
                                            {
                                                JsonNode? valueContent = JsonNode.Parse(sourceFieldValue!);
                                                string expName = valueContent["user"].ToString();
                                                try
                                                {
                                                    string expId = "";
                                                    if (valueContent["type"].ToString() == "experiment")
                                                    { 
                                                        JsonObject expSrc = await GetEntityAttributes(SourceTenantBaseAddress, SourceTenantBearerToken, "", valueContent["user"].ToString(), valueContent["value"].ToString());
                                                         
                                                        expId = await GetEntityByNameAsync(expName, entity.Name);
                                                    }
                                                    else if (valueContent["type"].ToString() == "journal")
                                                    {
                                                        //if link is from an experiment outside SurfaceSolutions then remove the link
                                                        JsonObject expSrc = await GetEntityAttributes(SourceTenantBaseAddress, SourceTenantBearerToken, "", valueContent["user"].ToString(), valueContent["value"].ToString());


                                                        expId = await GetEntityByNameAsync(expName, entity.Name);
                                                    }
                                                    else
                                                    {
                                                        //add the link to the object here
                                                        string objectId = valueContent["value"].ToString();
                                                        string objSrcJson = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/entities/" + objectId + "/ancestors", SourceTenantBearerToken);

                                                        //check if link is experiment or object                                               
                                                        JsonNode linkJsonObj = JsonNode.Parse(objSrcJson);
                                                        expId = linkJsonObj["data"][0]["id"].ToString();

                                                         

                                                        string linkEntityName = linkJsonObj["data"][0]["attributes"]["name"]!.ToString();
                                                        //check if it is a page

                                                        string srcChildsStr = await GetEntityChildren(SourceTenantBaseAddress, SourceTenantBearerToken, linkEntityName, expId);
                                                        JsonNode srcChilds = JsonObject.Parse(srcChildsStr);
                                                        string objSrcName = "";
                                                        foreach (JsonObject child in srcChilds.AsArray())
                                                        {
                                                            if (child["eid"].ToString() == objectId)
                                                            {
                                                                //get the child name from the source
                                                                objSrcName = child["name"].ToString();
                                                                break;
                                                            }
                                                        }
                                                        //get experiment at target
                                                        string trgEId = await GetEntityByNameAsync(linkEntityName, entity.Name);
                                                        string trgLinkChildsStr = await GetEntityChildren(TargetTenantBaseAddress, TargetTenantBearerToken, linkEntityName, trgEId);
                                                        JsonNode trgLinkChilds = JsonObject.Parse(trgLinkChildsStr);
                                                        foreach (JsonObject child in trgLinkChilds.AsArray())
                                                        {
                                                            //get the child name from the target
                                                            if (child["name"].ToString() == objSrcName)
                                                            {
                                                                //get the new link
                                                                string newLinkid = child["eid"].ToString();
                                                                expId = newLinkid;
                                                                break;
                                                            }
                                                        }
                                                    }

                                                    string sourceValue = valueContent["value"].ToString();

                                                    if (entity.TargetTenantAttributes["fields"][name] != null)
                                                    {
                                                        entity.TargetTenantAttributes["fields"][name] = entity.TargetTenantAttributes["fields"][name].GetValue<string>().replace(sourceValue, expId);

                                                    }

                                                }
                                                catch (Exception ex)
                                                {
                                                    Log.Error(ex, "Field " + name + " Link to " + expName + " Not Found on Target ");
                                                    throw ex;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                    PolicyResult<HttpResponseMessage> createEntityInTargetTenant = null;
                    string apikey = "";
                    SNBTransferTool.UI.MainForm.lstApiKeys.TryGetValue(entity.SourceTenantAttributes["createdBy"]["email"].ToString(), out apikey);
                    if (entity is SNBJournal && !string.IsNullOrEmpty(apikey))
                    {

                        createEntityInTargetTenant = await SignalsCommonHttpMethods.CreateJournalEntity(client: signalsHttpClient!,
                                                                                                    resilientPolicies: signalsResilientPolicies,
                                                                                                    tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                    apiKey: apikey!,
                                                                                                    entity: entity,
                                                                                                    cancellationToken: SignalsCancellationToken);
                        if (createEntityInTargetTenant.Outcome == OutcomeType.Successful)
                        {
                            //get  attributes
                            var getEntityPropertiesFromSource = await SignalsCommonHttpMethods.GetEntityProperties(client: signalsHttpClient!,
                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                 tenantBaseAddress: SourceTenantBaseAddress,
                                                                                                 bearerToken: SourceTenantBearerToken,
                                                                                                 entityId: entity.SourceTenantUniqueIdentifier,
                                                                                                 cancellationToken: SignalsCancellationToken);

                            if (getEntityPropertiesFromSource.Outcome == OutcomeType.Successful)
                            {
                                entity.TargetTenantAttributes = JsonNode.Parse(await createEntityInTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                                string jsondata = await getEntityPropertiesFromSource.Result.Content.ReadAsStringAsync();
                                JsonNode nde = JsonArray.Parse(jsondata);
                                JsonArray arr = null;// JsonArray.Parse(jsondata);
                                string desc = string.Empty;
                                if (nde is JsonArray jarr)
                                {
                                    foreach (var obj in jarr)
                                    {
                                        if (obj["key"].ToString().Equals("Description"))
                                        {
                                            desc = obj["value"].ToString();
                                        }
                                    }
                                }

                                JsonArray requestBodyElement = [];
                                JsonObject descprop = new JsonObject
                                {
                                    ["attributes"] = new JsonObject
                                    {
                                        ["name"] = "Description",
                                        ["value"] = desc
                                    }
                                };
                                JsonObject lmdpro = new JsonObject
                                {
                                    ["attributes"] = new JsonObject
                                    {
                                        ["name"] = "Original Creation Date",
                                        ["value"] = sourceTenantAttributes?["createdAt"]?.ToString()
                                    }
                                };
                                JsonObject? createdBy = sourceTenantAttributes?["createdBy"] as JsonObject;

                                string? firstName = createdBy?["firstName"]?.ToString();
                                string? lastName = createdBy?["lastName"]?.ToString();


                                // Concatenate first and last name, handling possible null values
                                string legacyCreator = $"{firstName ?? ""} {lastName ?? ""}".Trim();
                                JsonObject lcr = new JsonObject
                                {
                                    ["attributes"] = new JsonObject
                                    {
                                        ["name"] = "Legacy Creator",
                                        ["value"] = legacyCreator
                                    }
                                };
                                requestBodyElement.Add(descprop);
                                requestBodyElement.Add(lmdpro);
                                requestBodyElement.Add(lcr);

                                JsonObject data = new JsonObject
                                { ["data"] = requestBodyElement };

                                //update attributes
                                var updateEntityPropertiesFromSource = await SignalsCommonHttpMethods.UpdateEntityProperties(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: TargetTenantBaseAddress,
                                                                                                         apikey: apikey,
                                                                                                         entityId: entity.TargetTenantAttributes["data"]["id"].ToString(),
                                                                                                         requestBody: data,
                                                                                                         cancellationToken: SignalsCancellationToken);

                            }
                        }
                    }
                    else

                    if (entity is SNBExperiment)
                    {
                        if (!skipCreateExisting && !addMissingObjects)
                        {
                            //in case of creating experiment with the creator identity then generate apikey if not existent
                            //get user id
                            string userinuseapikey = "";
                            //check if user has an apikey 
                            JsonObject? createdBy = sourceTenantAttributes?["createdBy"] as JsonObject;
                            //var userinuse = GetUserAsync(createdBy["userName"].ToString());

                            string username = createdBy["userName"].ToString();
                            

                            var userinuse = SignalsClientService.GetApiRequestAsync(TargetTenantBaseAddress + "/api/rest/v1.0/users?q=" + username + "&enabled=true&page%5Boffset%5D=0&page%5Blimit%5D=20", TargetTenantBearerToken);
                            JObject jarrUserinuse = JObject.Parse(userinuse.Result);
                            if (jarrUserinuse["data"].Count() == 0)
                            {
                                File.AppendAllLines(@"C:\temp\SignalsMigration\FillExperimentsLogs.txt", new string[] { username + " - User does not exist on target " });
                            }
                            string payloadAPIKEY = "{\"userName\":\"" + username + "\",\"userId\":\"" + jarrUserinuse["data"][0]["id"].ToString() + "\"}";
                            
                             
                            userzkeyz.TryGetValue(username, out userinuseapikey);
                            if (userinuseapikey == "" || userinuseapikey == null)
                            {
                                if (userzkeyz.Count >= 20)
                                {
                                    string usermailtodeleteapikey = userzkeyz.First().Key;
                                    
                                    var useridtrgtodeleteapikey = await GetUserAsync(usermailtodeleteapikey);
                                    string resdel = await DeleteAPIKey(TargetTenantBaseAddress, TargetTenantBearerToken, useridtrgtodeleteapikey.TargetTenantUniqueIdentifier);
                                    if (resdel==null || resdel.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        Thread.Sleep(3000);
                                        resdel = await DeleteAPIKey(TargetTenantBaseAddress, TargetTenantBearerToken, useridtrgtodeleteapikey.TargetTenantUniqueIdentifier);
                                    }
                                    userzkeyz.Remove(usermailtodeleteapikey);
                                }
                                var apikeyget = GenberateAPIKey(TargetTenantBaseAddress, TargetTenantBearerToken, payloadAPIKEY).Result;
                                

                                if (apikeyget==null || apikeyget.Contains("The SSL connection could not be established, see inner exception"))
                                {
                                    Thread.Sleep(3000);
                                    apikeyget = GenberateAPIKey(TargetTenantBaseAddress, TargetTenantBearerToken, payloadAPIKEY).Result;
                                }
                                if (apikeyget.Contains("duplicated ext api key"))
                                {
                                    Dictionary<string, string> dctHeaders = new()
                {
                    { "content-type", "application/vnd.api+json" }
                                    };
                                    var responseUsersApikeys = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", dctHeaders, TargetTenantBearerToken, "token");
                                    if (responseUsersApikeys == null || responseUsersApikeys.response.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        Thread.Sleep(3000);
                                        responseUsersApikeys = ServiceCalls.ServiceCalls.GetContentFromService(TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", dctHeaders, TargetTenantBearerToken, "token");
                                    }
                                  
                                    JArray jarrUsersApikeys = JArray.Parse(responseUsersApikeys.response);
                                    foreach (var userkey in jarrUsersApikeys)
                                    {
                                       
                                        if (userzkeyz.ContainsKey(userkey["userName"].ToString()) == false)
                                            userzkeyz.Add(userkey["userName"].ToString(), userkey["apikey"].ToString());

                                    }
                                    userzkeyz.TryGetValue(username, out userinuseapikey);
                                }
                                else
                                {
                                    JObject objapikeyget = JObject.Parse(apikeyget);
                                    userinuseapikey = objapikeyget["apikey"].ToString();
                                    userzkeyz.Add(username, userinuseapikey);
                                }
                            }
                            ////createEntityInTargetTenant = await SignalsCommonHttpMethods.CreateEntity(client: signalsHttpClient!,
                            //                                                                            resilientPolicies: signalsResilientPolicies,
                            //                                                                            tenantBaseAddress: TargetTenantBaseAddress!,
                            //                                                                            bearerToken: TargetTenantBearerToken!,
                            //                                                                            entity: entity,
                            //                                                                            entityTemplate: template,
                            //                                                                            entityFields: customFieldsValues,
                            //                                                                            cancellationToken: SignalsCancellationToken);



                            createEntityInTargetTenant = await SignalsCommonHttpMethods.CreateEntityByAPIKEY(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                          TargetTenantBaseAddress!,
                                                                                                        userinuseapikey,
                                                                                                           TargetTenantBearerToken,
                                                                            SourceTenantBaseAddress,
                                                                            SourceTenantBearerToken,
                                                                                                        entity: entity,
                                                                                                        entityTemplate: template,
                                                                                                        entityFields: customFieldsValues,
                                                                                                        skipLinks: skipLinks,
                                                                                                        isTemplate: isTemplate,
                                                                                                        cancellationToken: SignalsCancellationToken);
                            if (createEntityInTargetTenant.Outcome != OutcomeType.Failure)
                            {
                              Log.Information("Experiment " + entity.Name + " created successfully in target tenant with user " + username);
                             
                            }
                            else
                                if (createEntityInTargetTenant.Outcome == OutcomeType.Failure)
                            {
                                //string err = await createEntityInTargetTenant.FinalHandledResult.Content.ReadAsStringAsync();
                               
                                try
                                {
                                    string _payload = SignalsJSONParsing.BuildCreateEmptyEntityRequestBody(entity, template, customFieldsValues)!.ToJsonString();
                                    Log.Error("Failed to create experiment " + entity.Name + " in target tenant with user " + username + " and API key " + userinuseapikey + ". Status Code: " + createEntityInTargetTenant.FinalHandledResult?.StatusCode + " Response: " + createEntityInTargetTenant.FinalHandledResult?.Content.ReadAsStringAsync().Result + " " + createEntityInTargetTenant.FinalHandledResult?.ReasonPhrase + " payload " + _payload);
                                    
                                }
                                catch(Exception ex)
                                {
                                    Log.Error(ex, "Failed to create experiment " + entity.Name + " in target tenant with user " + username + " and API key " + userinuseapikey + ". Status Code: " + createEntityInTargetTenant.FinalHandledResult?.StatusCode + " Response: " + createEntityInTargetTenant.FinalHandledResult?.Content.ReadAsStringAsync().Result + " " + createEntityInTargetTenant.FinalHandledResult?.ReasonPhrase);
                                }
                            }
                             
                        }
                        else
                        {
                            string name = entity.Name;
                            if (isTemplate)
                            {
                                name = name + "_Temp";
                            }
                            var trgentity = await GetEntityByNameAsync(name, "");


                            createEntityInTargetTenant = await SignalsCommonHttpMethods.GetEntity(client: signalsHttpClient!,
                                                                                                            resilientPolicies: signalsResilientPolicies,
                                                                                                            tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                            bearerToken: TargetTenantBearerToken!,
                                                                                                            //entityName: entity.Name,
                                                                                                            entityId: trgentity,//entity.TargetTenantUniqueIdentifier,
                                                                                                            cancellationToken: SignalsCancellationToken);
                            if (trgentity.Length > 0)
                            {
                                var getContentsFromNewlyCreatedExperiment = await SignalsCommonHttpMethods.GetEntityContents(client: signalsHttpClient!,
                                                                                                                             resilientPolicies: signalsResilientPolicies,
                                                                                                                             tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                           bearerToken: TargetTenantBearerToken!,
                                                                                                                             entityId: trgentity,
                                                                                                                             cancellationToken: SignalsCancellationToken);
                                if (!overwrtieExperiments)
                                {
                                    if (!addMissingObjects)
                                    {
                                        JsonArray experimentFields = JsonNode.Parse(await getContentsFromNewlyCreatedExperiment.Result.Content.ReadAsStringAsync())!.AsArray();
                                        foreach (var f in experimentFields.Reverse())
                                        {
                                            if (f.AsObject().ToString().Contains("_History"))
                                            {
                                                File.AppendAllLines(@"C:\temp\SignalsMigration\FillExperimentsLogs.txt", new string[] { "Already existing and filled experiment " + entity.Name });
                                                throw new InvalidOperationException("Already existing and filled experiment " + entity.Name);
                                            }
                                        }
                                        //if (experimentFields.Count > 1 && experimentFields[experimentFields.Count - 1].AsObject()["name"].ToString().Contains("History"))
                                        //{
                                        //    File.AppendAllLines(@"C:\temp\Pesto\FillExperimentsLogs.txt", new string[] { "Already existing and filled experiment " + entity.Name });
                                        //    throw new InvalidOperationException("Already existing and filled experiment " + entity.Name);
                                        //}
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        if (skipCreateExisting)
                        {
                            if (!addedAsFile)
                            {
                                if (entity.TargetTenantUniqueIdentifier == null || entity.TargetTenantUniqueIdentifier == "")
                                {
                                    string pageid = ""; string index = "-1";
                                    if (dctChildPage != null)
                                    {
                                        pageid = dctChildPage[entity.Name];
                                    }
                                    if (dctChildNameIndex != null)
                                    {
                                        index = dctChildNameIndex[entity.Name];
                                    }
                                    createEntityInTargetTenant = await SignalsCommonHttpMethods.CreateEntity(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                        bearerToken: TargetTenantBearerToken!,
                                                                                                        entity: entity,
                                                                                                        entityTemplate: template,
                                                                                                        entityFields: customFieldsValues,pageid,index,
                                                                                                        cancellationToken: SignalsCancellationToken);
                                }
                            }
                        }
                                                                                    

                    }
                    if (skipCreateExisting && !addedAsFile && createEntityInTargetTenant != null)
                    {

                        if (createEntityInTargetTenant.Outcome == OutcomeType.Successful)
                        {
                            //entity.TargetTenantAttributes = JsonNode.Parse(await createEntityInTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                            var val = await createEntityInTargetTenant.Result.Content.ReadAsStringAsync();
                            var res = JsonNode.Parse(val);
                            if (res!["data"]["attributes"] != null)
                                entity.TargetTenantAttributes = JsonNode.Parse(await createEntityInTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject()["data"]["attributes"].AsObject();
                            else if (res!["data"] != null)
                            {
                                entity.TargetTenantAttributes = res!.AsObject();
                            }
                            //entity.TargetTenantAttributes = JsonNode.Parse(await createEntityInTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject()["data"]["attributes"].AsObject();
                            if (entity.ParentEntity != null && entity.ParentEntity is not SNBUser)
                                await RefreshEntityAttributesFromTargetTenant(entity.ParentEntity);
                            createEntityInTargetTenant = await SignalsCommonHttpMethods.GetEntity(client: signalsHttpClient!,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                        bearerToken: TargetTenantBearerToken!,
                                                                                                        //entityName: entity.Name,
                                                                                                        entityId: entity.TargetTenantUniqueIdentifier,
                                                                                                        cancellationToken: SignalsCancellationToken);

                            // Remove existing content coming from template.
                            if (entity is SNBExperiment newlyCreatedExperiment) //&& !skipCreateExisting)
                            {
                                //newlyCreatedExperiment.TargetTenantUniqueIdentifier = newlyCreatedExperiment.TargetTenantAttributes["data"]["attributes"]["id"].ToString();
                                var getContentsFromNewlyCreatedExperiment = await SignalsCommonHttpMethods.GetEntityContents(client: signalsHttpClient!,
                                                                                                                             resilientPolicies: signalsResilientPolicies,
                                                                                                                             tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                             bearerToken: TargetTenantBearerToken!,
                                                                                                                             entityId: newlyCreatedExperiment.TargetTenantUniqueIdentifier,
                                                                                                                             cancellationToken: SignalsCancellationToken);
                                //var getContentsFromNewlyCreatedExperiment = await SignalsCommonHttpMethods.GetEntityContentsAPIKey(client: signalsHttpClient!,
                                //                                                                                            resilientPolicies: signalsResilientPolicies,
                                //                                                                                            tenantBaseAddress: TargetTenantBaseAddress!,
                                //                                                                                            apikey: "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg=="!,
                                //                                                                                            entityId: newlyCreatedExperiment.TargetTenantUniqueIdentifier,
                                //                                                                                            cancellationToken: SignalsCancellationToken);
                                if (getContentsFromNewlyCreatedExperiment.Outcome == OutcomeType.Successful)
                                {
                                    if (!addMissingObjects)
                                    {
                                        JsonArray experimentFields = JsonNode.Parse(await getContentsFromNewlyCreatedExperiment.Result.Content.ReadAsStringAsync())!.AsArray();
                                        for (int currentFieldIndex = 0; currentFieldIndex < experimentFields.Count; currentFieldIndex++)
                                        {
                                            await DeleteEntityApiKeyAsync(SNBContent.CreateContent(null, null, experimentFields[currentFieldIndex]!.AsObject()));
                                            await RefreshEntityAttributesFromTargetTenant(newlyCreatedExperiment);
                                        }
                                        // At this point, we have remove all content from the newly created experiment!
                                        // Let's patch its layout so we have one page matching name with the first page from source.
                                        //await UpdateEntityLayout(LayoutOperations.ClearLayout, newlyCreatedExperiment);
                                    }
                                }
                                else
                                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while removing preexisting content from '{entity.Name}'", getContentsFromNewlyCreatedExperiment));
                            }


                             

                            if (entity is SNBContent newlyCreatedField && newlyCreatedField.ParentEntity != null && string.Compare(newlyCreatedField.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                            {
                                var getExperimentInternalReferences = await SignalsCommonHttpMethods.GetEntityReferences(client: signalsHttpClient!,
                                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                                         entityId: newlyCreatedField.ParentEntity.TargetTenantUniqueIdentifier,
                                                                                                                         cancellationToken: SignalsCancellationToken);
                                if (getExperimentInternalReferences.Outcome == OutcomeType.Successful)
                                {
                                    var internalReferences = System.Text.Json.JsonSerializer.Deserialize<List<SNBReference>>(
                                        await getExperimentInternalReferences.Result.Content.ReadAsStringAsync(),
                                        new JsonSerializerOptions
                                        {
                                            PropertyNameCaseInsensitive = true
                                        }
                                    );

                                    if (internalReferences != null)
                                    {
                                        ((SNBExperiment)newlyCreatedField.ParentEntity).TargetTenantInternalReferences = internalReferences;
                                    }
                                }
                            }

                        }
                        else
                        {
                            if (createEntityInTargetTenant.FinalHandledResult.ReasonPhrase == "Conflict")
                            {
                                Log.Warning($"An error occurred while creating '{entity.Name}':", createEntityInTargetTenant);
                            }
                            else
                            {
                                throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while creating '{entity.Name}' {createEntityInTargetTenant.FinalHandledResult.ReasonPhrase}", createEntityInTargetTenant));
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                
                if (ex.Message.Contains("Already existing and filled experiment "))
                {
                    throw new InvalidOperationException(ex.Message);
                }
                Log.Error($"An error occurred while creating '{entity.Name}':", ex.Message);
                //File.AppendAllLines(@"C:\temp\Pesto\FillExperimentsLogs.txt", new string[] { " Failed Filling existing " + entity.Name + " - " + entity.SourceTenantAttributes["createdBy"]["userName"].ToString() + " -  " + ex.Message});
            }
        }

        private async Task<string> CreateWorksheet(ISNBEntity? entity, ISNBEntity? template = null, Dictionary<string, string>? customFieldsValues = null)
        {
            string responsePatch = "";
            if (entity != null)
            {
                // TODO: Create the contents of the field.
                if (entity is SNBContent field)
                {
                    if (field.SourceTenantAttributes!.ContainsKey("data"))
                    {
                        string contentsRelativePath = "";
                        try
                        {
                            if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Worksheet, true) == 0)
                            {
                                contentsRelativePath = "/api/rest/v1.0/worksheet/" + field.SourceTenantAttributes!["eid"];
                            }
                            else

                                if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                            { contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString(); }
                            else
                            { contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString(); }
                        }
                        catch (Exception)
                        {

                        }
                        var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       contentsLink: contentsRelativePath,
                                                                                                       cancellationToken: SignalsCancellationToken);

                        if (getFieldContents.Outcome == OutcomeType.Successful)
                        {

                            string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                            if (!Directory.Exists(temporaryFolder))
                                Directory.CreateDirectory(temporaryFolder);

                            string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                string.Join("_", field.SourceTenantAttributes["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);

                            using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                            {
                                using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                await downloadFileContents.CopyToAsync(contentsFileStream);
                                contentsFileStream.Close();
                            }


                            if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.Worksheet, true) == 0)
                            {

                                //EOR adding materials here

                                bool updateJson = false;
                                //Read the json created on the temp directory
                                string jsonString = File.ReadAllText(localContentsFilePath);
                                JsonNode json = JsonNode.Parse(jsonString);
                                string templateId = field.SourceTenantAttributes["systemTemplate"]["eid"].ToString();
                                contentsRelativePath = "/api/rest/v1.0/worksheet/" + templateId;

                                var temp = await GetEntityByIdAsync(templateId);
                                var trgTemplate = await GetTemplateMetadataByNameAsync(temp, "worksheet");
                                var trgTemplateId = trgTemplate.TargetTenantAttributes["eid"].ToString();
                                string tempUrl = "/api/rest/v1.0/worksheet/" + trgTemplateId + "";
                                var getTrgContentsTemplate = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                               resilientPolicies: signalsResilientPolicies,
                                                                                               tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                               bearerToken: TargetTenantBearerToken!,
                                                                                               contentsLink: tempUrl,
                                                                                               cancellationToken: SignalsCancellationToken);

                                if (getTrgContentsTemplate.Outcome == OutcomeType.Successful)
                                {

                                    var targetWorksheet = await getTrgContentsTemplate.Result.Content.ReadAsStringAsync();
                                    JsonNode jsonTrgWrk = JsonNode.Parse(targetWorksheet);
                                    StringBuilder stringBuilder = new StringBuilder();
                                    var srcFields = json["data"]["attributes"]["fields"];
                                    string trgExperimentId = entity.ParentEntity.TargetTenantUniqueIdentifier;

                                    foreach (var fld in jsonTrgWrk["included"][1]["attributes"]["fieldsDefinition"].AsArray())
                                    {
                                        List<string> listStrNames = srcFields.AsArray().Select(x => x["name"].ToString()).ToList();
                                        var srcMatchedFld = srcFields.AsArray().Where(x => x["name"].ToString() == fld["title"].ToString()).ToList();

                                        if (srcMatchedFld.Count > 0)
                                        {
                                            if (srcMatchedFld[0]["content"]["value"] != null)
                                            {
                                                if (fld["type"].ToString() == "numeric")
                                                {
                                                    stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":" + srcMatchedFld[0]["content"]["value"].ToString() + "}},");
                                                }
                                                else if (fld["type"].ToString() == "link")
                                                {
                                                    //var referece = await GetEntityByIdAsync(srcMatchedFld[0]["content"]["value"].ToString());
                                                    var trgLinkData = await SearchEntityByName("C-" + srcMatchedFld[0]["content"]["display"].ToString(), entity.ParentEntity.Name); //(TargetTenantBaseAddress, TargetTenantBearerToken, srcMatchedFld[0]["content"]["type"].ToString(), srcMatchedFld[0]["content"]["display"].ToString());
                                                    stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + trgLinkData + "\"}},");
                                                }
                                                else
                                                {
                                                    stringBuilder.Append("{\"key\":\"" + fld["key"].ToString() + "\",\"content\":{\"value\":\"" + srcMatchedFld[0]["content"]["value"].ToString() + "\"}},");
                                                }

                                            }
                                        }
                                    }

                                    string srcName = entity.SourceTenantAttributes["name"].ToString();
                                    string createLayout = "{\"data\": {\"type\": \"worksheet\",\"attributes\":{\"name\": \"" + srcName + "\", \"fields\": [  ]},   \"relationships\": {\"ancestors\": {\"data\": [{\"type\": \"experiment\",\"id\": \"" + trgExperimentId + "\"}]},\"template\": {\"data\": {\"type\": \"worksheet\",\"id\": \"" + trgTemplateId + "\"         }       }     }   } }";

                                    string response = await CreateEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, createLayout);

                                    JsonNode jsonNewTrgWrk = JsonNode.Parse(response);
                                    string newWorksheetId = jsonNewTrgWrk["data"]["id"].ToString();
                                    string patchLayout = "{\"data\": {\"type\": \"worksheet\",\"id\":\"" + newWorksheetId + "\",\"attributes\": {\"fields\": [" + stringBuilder.ToString().TrimEnd(',') + " ]    }   } }";
                                    responsePatch = await CreateWorksheetAsync(TargetTenantBaseAddress, TargetTenantBearerToken, newWorksheetId, patchLayout);

                                }
                            }
                            try
                            {
                                File.Delete(localContentsFilePath);
                            }
                            catch (Exception ex)
                            {
                                Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                            }
                        }
                    }
                }
            }
            return responsePatch;
        }

        //lit
        private async Task<string> CreateTask(ISNBEntity? entity, SNBExperiment experiment, ISNBEntity? template = null, Dictionary<string, string>? customFieldsValues = null)
        {
            string response = "";
            HttpResponseMessage httpResponseMessage = null;
            if (entity != null)
            {
                // TODO: Create the contents of the field.
                if (entity is SNBContent field)
                {
                    if (field.SourceTenantAttributes!.ContainsKey("data"))
                    {
                        string contentsRelativePath = "";
                        try
                        {
                            if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                                contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString();
                            else
                                contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString();
                        }
                        catch (Exception)
                        {

                        }
                        var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       contentsLink: contentsRelativePath,
                                                                                                       cancellationToken: SignalsCancellationToken);

                        if (getFieldContents.Outcome == OutcomeType.Successful)
                        {

                            string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                            if (!Directory.Exists(temporaryFolder))
                                Directory.CreateDirectory(temporaryFolder);

                            string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                string.Join("_", field.SourceTenantAttributes["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);

                            using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                            {
                                using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                await downloadFileContents.CopyToAsync(contentsFileStream);
                                contentsFileStream.Close();
                            }
                            if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.TaskContainer, true) == 0)
                            {
                                bool updateJson = false;
                                //Read the json created on the temp directory
                                string jsonString = File.ReadAllText(localContentsFilePath);
                                JsonNode json = JsonNode.Parse(jsonString);
                                List<string> listTargetValue = new List<string>();
                                List<string> listLinkColId = new List<string>();
                                List<string> listAttachDocColId = new List<string>();
                                // Find GUID where editor is "link"
                                JsonNode? configNode = json["cols"];
                                string linkGuid = "";
                                if (configNode != null)
                                {
                                    foreach (var property in configNode.AsArray())
                                    {
                                        if (property["type"]?.ToString() == "link")
                                        {
                                            linkGuid = property["key"].ToString();
                                            listLinkColId.Add(linkGuid);
                                        }
                                        else if (property["type"]?.ToString() == "childEntityCount")
                                        {
                                            linkGuid = property["key"].ToString();
                                            listAttachDocColId.Add(linkGuid);
                                        }
                                    }
                                }

                                JsonArray? rows = json["rows"]?.AsArray();
                                if (rows != null)
                                {
                                    foreach (JsonNode row in rows)
                                    {
                                        foreach (string linkGuid1 in listLinkColId)
                                        {
                                            JsonNode? column = row[linkGuid1];
                                            if (column != null)// && column["user"]?.ToString() == targetValue)
                                            {
                                                string templateName = "";
                                                string templateId = "";
                                                string targetValue = column["auto"]?.ToString();
                                                string sourceID = column["value"]?.ToString();
                                                //get the new guid from the target tenant by the entity link name
                                                string sampleProperties = await FetchEntityPropertiesAsync(SourceTenantBaseAddress, SourceTenantBearerToken, sourceID);
                                                JsonNode jsonObj = JsonObject.Parse(sampleProperties);


                                                string sampleId = "sample:" + ExtractGuidFromUrl(jsonObj["links"]["self"].ToString());
                                                foreach (var node in jsonObj["data"].AsArray())
                                                {
                                                    if (node["attributes"]["name"].ToString() == "Template")
                                                    {
                                                        templateName = node["attributes"]["content"]["value"]?.ToString();
                                                        var temp = await GetTemplateMetadataByNameAsync(templateName, "sample");
                                                        templateId = temp.TargetTenantUniqueIdentifier;
                                                        break;
                                                    }

                                                }
                                                string trgchemid = "";string stoicrowid = "";
                                                if (row["stoicRef"] != null)
                                                {
                                                    string chemid = row["stoicRef"]["eid"].ToString();
                                                    var match = experiment.Fields.Where(x => x.SourceTenantUniqueIdentifier == chemid).ToList();
                                                    if (match.Count > 0)
                                                    {
                                                        trgchemid = match[0].TargetTenantUniqueIdentifier;
                                                        stoicrowid= row["stoicRef"]["rowId"].ToString();
                                                    }
                                                }
                                                string createPayload = TransformJsonToSample(sampleProperties, entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), templateId, trgchemid, stoicrowid);

                                                response = await CreateEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, createPayload);
                                                // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                                await RefreshEntityAttributesFromTargetTenant(experiment);

                                            }
                                        }

                                        //set the attachments to the sample
                                        JsonNode trgSample = JsonObject.Parse(response);
                                        string trgSampleId = trgSample["data"]["attributes"]["eid"].ToString();
                                        string trgSampleDigest = trgSample["data"]["attributes"]["digest"].ToString();
                                        foreach (string strKey in listAttachDocColId)
                                        {
                                            JsonNode? column = row[strKey];
                                            string targetValue = column["auto"]?.ToString();
                                            string sourceID = column["eid"]?.ToString();
                                            var sampleChilds = await GetEntityChildren(SourceTenantBaseAddress, SourceTenantBearerToken, targetValue, sourceID);
                                            JsonNode jsonObjChilds = JsonObject.Parse(sampleChilds);
                                            foreach (var child in jsonObjChilds.AsArray())
                                            {
                                                await attachToSample(child["name"].ToString(), child["eid"].ToString(), entity, trgSampleId, trgSampleDigest);
                                            }
                                        }
                                    }
                                }
                                //overwrite the json file
                                if (updateJson)
                                { File.WriteAllText(localContentsFilePath, json.ToString()); }
                            }

                            try
                            {
                                File.Delete(localContentsFilePath);
                            }
                            catch (Exception ex)
                            {
                                Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                            }
                        }
                    }
                }
                //handle properties with links before creating the entity to avoid cancellation and errors when the system cannot find the linked entity id
                // Ensure sourceTenantAttributes and createdBy exist
                JsonObject? sourceTenantAttributes = entity.SourceTenantAttributes;
                string? modifiedAt = sourceTenantAttributes?["modifiedAt"]?.ToString();
                string experimentName = entity.Name;

            }

            return response;
        }


        private async Task<string> CreateSample(ISNBEntity? entity, SNBExperiment experiment, ISNBEntity? template = null, Dictionary<string, string>? customFieldsValues = null)
        {
            string response = "";
            HttpResponseMessage httpResponseMessage = null;
            if (entity != null)
            {
                // TODO: Create the contents of the field.
                if (entity is SNBContent field)
                {
                    if (field.SourceTenantAttributes!.ContainsKey("data"))
                    {
                        string contentsRelativePath = "";
                        try
                        {
                            if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.ChemicalDrawing, true) == 0)
                                contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["drawing"]!.ToString();
                            else
                                contentsRelativePath = field.SourceTenantAttributes["data"]!.AsObject()["link"]!.ToString();
                        }
                        catch (Exception)
                        {

                        }
                        var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                                       contentsLink: contentsRelativePath,
                                                                                                       cancellationToken: SignalsCancellationToken);

                        if (getFieldContents.Outcome == OutcomeType.Successful)
                        {

                            string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                            if (!Directory.Exists(temporaryFolder))
                                Directory.CreateDirectory(temporaryFolder);

                            string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                                string.Join("_", field.SourceTenantAttributes["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);

                            using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                            {
                                using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                                await downloadFileContents.CopyToAsync(contentsFileStream);
                                contentsFileStream.Close();
                            }
                            if (string.Compare(field.SourceTenantAttributes!["type"]!.ToString(), SignalsFieldTypes.SamplesContainer, true) == 0)
                            {
                                bool updateJson = false;
                                //Read the json created on the temp directory
                                string jsonString = File.ReadAllText(localContentsFilePath);
                                JsonNode json = JsonNode.Parse(jsonString);
                                List<string> listTargetValue = new List<string>();
                                List<string> listLinkColId = new List<string>();
                                List<string> listAttachDocColId = new List<string>();
                                // Find GUID where editor is "link"
                                JsonNode? configNode = json["cols"];
                                string linkGuid = "";
                                if (configNode != null)
                                {
                                    foreach (var property in configNode.AsArray())
                                    {
                                        if (property["type"]?.ToString() == "link")
                                        {
                                            linkGuid = property["key"].ToString();
                                            listLinkColId.Add(linkGuid);
                                        }
                                        else if (property["type"]?.ToString() == "childEntityCount")
                                        {
                                            linkGuid = property["key"].ToString();
                                            listAttachDocColId.Add(linkGuid);
                                        }
                                    }
                                }

                                JsonArray? rows = json["rows"]?.AsArray();
                                if (rows != null)
                                {
                                    foreach (JsonNode row in rows)
                                    {
                                        foreach (string linkGuid1 in listLinkColId)
                                        {
                                            JsonNode? column = row[linkGuid1];
                                            if (column != null)// && column["user"]?.ToString() == targetValue)
                                            {
                                                string templateName = "";
                                                string templateId = "";
                                                string targetValue = column["auto"]?.ToString();
                                                string sourceID = column["value"]?.ToString();
                                                //get the new guid from the target tenant by the entity link name
                                                string sampleProperties = await FetchEntityPropertiesAsync(SourceTenantBaseAddress, SourceTenantBearerToken, sourceID);
                                                JsonNode jsonObj = JsonObject.Parse(sampleProperties);


                                                string sampleId = "sample:" + ExtractGuidFromUrl(jsonObj["links"]["self"].ToString());
                                                foreach (var node in jsonObj["data"].AsArray())
                                                {
                                                    if (node["attributes"]["name"].ToString() == "Template")
                                                    {
                                                        templateName = node["attributes"]["content"]["value"]?.ToString();
                                                        var temp = await GetTemplateMetadataByNameAsync(templateName, "sample");
                                                        templateId = temp.TargetTenantUniqueIdentifier;
                                                        break;
                                                    }

                                                }
                                                string trgchemid = "";string stoicrowid = "";
                                                if (row["stoicRef"]!=null)
                                                {
                                                    string chemid = row["stoicRef"]["eid"].ToString();
                                                    var match=experiment.Fields.Where(x => x.SourceTenantUniqueIdentifier == chemid).ToList();
                                                    if(match.Count>0)
                                                    {
                                                          trgchemid = match[0].TargetTenantUniqueIdentifier;
                                                        stoicrowid= row["stoicRef"]["rowId"].ToString();
                                                    }
                                                }
                                                string createPayload = TransformJsonToSample(sampleProperties, entity.ParentEntity.TargetTenantUniqueIdentifier.ToString(), templateId, trgchemid, stoicrowid);

                                                response = await CreateEntityAsync(TargetTenantBaseAddress, TargetTenantBearerToken, createPayload);
                                                // Step 1.4: Refresh the parent entity after each creation => keep digest up to date.
                                                await RefreshEntityAttributesFromTargetTenant(experiment);

                                            }
                                        }

                                        //set the attachments to the sample
                                        if (!response.Contains("Fields is not supported for chemical samples"))
                                        {
                                            JsonNode trgSample = JsonObject.Parse(response);
                                            string trgSampleId = trgSample["data"]["attributes"]["eid"].ToString();
                                            string trgSampleDigest = trgSample["data"]["attributes"]["digest"].ToString();
                                            foreach (string strKey in listAttachDocColId)
                                            {
                                                JsonNode? column = row[strKey];
                                                string targetValue = column["auto"]?.ToString();
                                                string sourceID = column["eid"]?.ToString();
                                                var sampleChilds = await GetEntityChildren(SourceTenantBaseAddress, SourceTenantBearerToken, targetValue, sourceID);
                                                JsonNode jsonObjChilds = JsonObject.Parse(sampleChilds);
                                                foreach (var child in jsonObjChilds.AsArray())
                                                {
                                                    await attachToSample(child["name"].ToString(), child["eid"].ToString(), entity, trgSampleId, trgSampleDigest);
                                                }
                                            }
                                        }
                                        
                                    }
                                }
                                //overwrite the json file
                                if (updateJson)
                                { File.WriteAllText(localContentsFilePath, json.ToString()); }
                            }

                            try
                            {
                                File.Delete(localContentsFilePath);
                            }
                            catch (Exception ex)
                            {
                                Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                            }
                        }
                    }
                }
                //handle properties with links before creating the entity to avoid cancellation and errors when the system cannot find the linked entity id
                // Ensure sourceTenantAttributes and createdBy exist
                JsonObject? sourceTenantAttributes = entity.SourceTenantAttributes;
                string? modifiedAt = sourceTenantAttributes?["modifiedAt"]?.ToString();
                string experimentName = entity.Name;

            }

            return response;
        }
        public static string EnsureExtension(string fileName, string extension)
        {
            if (string.IsNullOrWhiteSpace(fileName))
                throw new ArgumentException("Invalid file name.", nameof(fileName));
            if (string.IsNullOrWhiteSpace(extension))
                throw new ArgumentException("Invalid extension.", nameof(extension));
            // Make sure extension starts with dot
            if (!extension.StartsWith("."))
                extension = "." + extension;
            // If file already has the correct extension (case-insensitive), return as is
            if (string.Equals(System.IO.Path.GetExtension(fileName), extension, StringComparison.OrdinalIgnoreCase))
                return fileName;
            // Otherwise replace existing extension or add new one
            return System.IO.Path.ChangeExtension(fileName, extension);
        }
        public async Task attachToSample(string name, string id, ISNBEntity entity, string sampleId, string trgSampleDigest)
        {
            ISNBEntity field = null;
            string contentsRelativePath = "";

            string sampleAttachSrc = await FetchEntityAsync(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + id, SourceTenantBearerToken);
            JsonNode json = JsonObject.Parse(sampleAttachSrc);
            contentsRelativePath = json["data"]["links"]["self"]!.ToString().replace(SourceTenantBaseAddress, "");
            var getFieldContents = await SignalsCommonHttpMethods.GetEntityRelatedResource(client: signalsHttpClient!,
                                                                                           resilientPolicies: signalsResilientPolicies,
                                                                                           tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                           bearerToken: SourceTenantBearerToken!,
                                                                                           contentsLink: contentsRelativePath,
                                                                                           cancellationToken: SignalsCancellationToken);

            if (getFieldContents.Outcome == OutcomeType.Successful)
            {
                string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "Contents");

                if (!Directory.Exists(temporaryFolder))
                    Directory.CreateDirectory(temporaryFolder);

                string localContentsFilePath = System.IO.Path.Combine(temporaryFolder,
                                                    string.Join("_", json["data"]["attributes"]["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + System.IO.Path.GetExtension(contentsRelativePath);

                //get attachment preview image screenshot
                string previewURL = SourceTenantBaseAddress + contentsRelativePath.Replace("/api/rest/v1.0/entities/", "/elements/entity/");
                string localPreviewFilePath = System.IO.Path.Combine(temporaryFolder,
                                                  string.Join("_", json["data"]["attributes"]["name"]!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + ".png";
                await new BrowserFetcher().DownloadAsync();
                await using var browser = await Puppeteer.LaunchAsync(new LaunchOptions { Headless = true, DefaultViewport = new ViewPortOptions { Width = 1920, Height = 1080, DeviceScaleFactor = 5 } });
                await using var page = await browser.NewPageAsync();
                await page.SetExtraHttpHeadersAsync(new Dictionary<string, string> { { "Authorization", $"Bearer {SourceTenantBearerToken}" } });
                await page.GoToAsync(previewURL);
                await Task.Delay(5000);
                await page.ScreenshotAsync(localPreviewFilePath);
                await Task.Delay(5000);
                using (var downloadFileContents = await getFieldContents.Result.Content.ReadAsStreamAsync())
                {
                    using FileStream contentsFileStream = new(localContentsFilePath, FileMode.Create, FileAccess.Write);
                    await downloadFileContents.CopyToAsync(contentsFileStream);
                    contentsFileStream.Close();
                }
                if (string.Compare(json["data"]["attributes"]!["type"]!.ToString(), SignalsFieldTypes.Text, true) == 0)
                {
                    var htmlDocument = new HtmlAgilityPack.HtmlDocument();
                    htmlDocument.Load(localContentsFilePath);
                    HtmlNodeCollection spans = htmlDocument.DocumentNode.SelectNodes("//span");
                    if (spans != null)
                    {
                        // Here we check if the referenced field already exists in target tenant
                        foreach (HtmlNode currentSpan in spans)
                        {
                            if (currentSpan.Attributes.Contains("data-reactionid"))
                            {
                                SNBContent? referencedField = ((SNBExperiment)entity.ParentEntity!).Fields.Find(f => string.Compare(f.SourceTenantUniqueIdentifier, currentSpan.Attributes["data-reactionid"].Value, true) == 0);
                                if (referencedField != null && !string.IsNullOrEmpty(referencedField.TargetTenantUniqueIdentifier))
                                {
                                    var targetReference = ((SNBExperiment)entity.ParentEntity!).TargetTenantInternalReferences.Find(
                                        i => string.Compare(i.Eid, referencedField.TargetTenantUniqueIdentifier) == 0 && string.Compare(i.Value, currentSpan.InnerText) == 0
                                    );

                                    if (targetReference != null)
                                    {
                                        currentSpan.Attributes["data-reactionid"].Value = targetReference.Eid;
                                        currentSpan.Attributes["data-id"].Value = targetReference.Reference;
                                    }
                                }
                                else
                                {
                                    currentSpan.Attributes.Remove("contenteditable");
                                    currentSpan.Attributes.Remove("title");
                                    currentSpan.Attributes.Remove("data-type");
                                    currentSpan.Attributes.Remove("data-reactionid");
                                    currentSpan.Attributes.Remove("data-id");
                                    currentSpan.Attributes.Remove("data-mce-contenteditable");
                                }
                            }
                            else
                            {
                                currentSpan.Attributes.Remove("contenteditable");
                                currentSpan.Attributes.Remove("title");
                                currentSpan.Attributes.Remove("data-type");
                                currentSpan.Attributes.Remove("data-reactionid");
                                currentSpan.Attributes.Remove("data-id");
                                currentSpan.Attributes.Remove("data-mce-contenteditable");
                            }
                        }
                        htmlDocument.Save(localContentsFilePath);
                    }
                }

                //get mime type
                string contentType = await HeadServiceCall(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + json["data"]["attributes"]["eid"]!.ToString() + "/export", new Dictionary<string, string>(), SourceTenantBearerToken);
                string res = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{sampleId}/children/{json["data"]["attributes"]["name"]!.ToString()}?digest=" + trgSampleDigest + "&force=true", localContentsFilePath, TargetTenantBearerToken, "");

                //attaching the screenshot

                string resImg = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{sampleId}/children/{json["data"]["attributes"]["name"]!.ToString()}?digest=" + trgSampleDigest + "&force=true", localPreviewFilePath, TargetTenantBearerToken, "image/png");

                try
                {
                    File.Delete(localContentsFilePath);
                }
                catch (Exception ex)
                {
                    Log.Warning($"Failed to remove temporary '{localContentsFilePath}': {ex.Message}");
                }
            }
        }
        public async Task<JsonObject?> GetEntityAttributes(string? tenantBaseAddress, string? tenantBearerToken, string? entityType, string? entityName, string? entityUniqueIdentifier)
        {
            if (!string.IsNullOrEmpty(tenantBaseAddress) && !string.IsNullOrEmpty(tenantBearerToken) && !string.IsNullOrEmpty(entityUniqueIdentifier))
            {
                var getEntityAttributesFromTenant = await SignalsCommonHttpMethods.GetEntityAttributes(client: signalsHttpClient!,
                                                                                              resilientPolicies: signalsResilientPolicies,
                                                                                              tenantBaseAddress: tenantBaseAddress,
                                                                                              bearerToken: tenantBearerToken,
                                                                                              entityId: entityUniqueIdentifier,
                                                                                              cancellationToken: SignalsCancellationToken);
                if (getEntityAttributesFromTenant.Outcome == OutcomeType.Successful)
                    return JsonNode.Parse(await getEntityAttributesFromTenant.Result.Content.ReadAsStringAsync())!.AsObject();
                else
                {
                    Log.Error("SearchEntityByName GetEntityAttributes " + await ParseErrorMessage($"An error occurred while retrieving {entityType} '{entityName}' metadata", getEntityAttributesFromTenant));

                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving {entityType} '{entityName}' metadata", getEntityAttributesFromTenant));
                }
            }
            else
                return null;
        }


        public async Task<string> GetEntityChildren(string? tenantBaseAddress, string? tenantBearerToken, string? entityName, string? entityUniqueIdentifier)
        {
            if (!string.IsNullOrEmpty(tenantBaseAddress) && !string.IsNullOrEmpty(tenantBearerToken) && !string.IsNullOrEmpty(entityUniqueIdentifier))
            {
                var getEntityContentFromTenant = await SignalsCommonHttpMethods.GetEntityContents(client: signalsHttpClient!,
                                                                                              resilientPolicies: signalsResilientPolicies,
                                                                                              tenantBaseAddress: tenantBaseAddress,
                                                                                              bearerToken: tenantBearerToken,
                                                                                              entityId: entityUniqueIdentifier,
                                                                                              cancellationToken: SignalsCancellationToken);
                if (getEntityContentFromTenant.Outcome == OutcomeType.Successful)
                    return await getEntityContentFromTenant.Result.Content.ReadAsStringAsync();
                else
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving   '{entityName}' GetEntityChildren", getEntityContentFromTenant));
            }
            else
                return null;
        }
        private async Task<string> GetPageChildren(string? tenantBaseAddress, string? tenantBearerToken, string? entityName, string? entityUniqueIdentifier, string? pageId)
        {
            if (!string.IsNullOrEmpty(tenantBaseAddress) && !string.IsNullOrEmpty(tenantBearerToken) && !string.IsNullOrEmpty(entityUniqueIdentifier))
            {
                var getEntityContentFromTenant = await SignalsCommonHttpMethods.GetPageContents(client: signalsHttpClient!,
                                                                                              resilientPolicies: signalsResilientPolicies,
                                                                                              tenantBaseAddress: tenantBaseAddress,
                                                                                              bearerToken: tenantBearerToken,
                                                                                              entityId: entityUniqueIdentifier,
                                                                                              pageid: pageId,
                                                                                              cancellationToken: SignalsCancellationToken);
                if (getEntityContentFromTenant.Outcome == OutcomeType.Successful)
                    return await getEntityContentFromTenant.Result.Content.ReadAsStringAsync();
                else
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving   '{entityName}' GetEntityChildren", getEntityContentFromTenant));
            }
            else
                return null;
        }

        public async Task<string> CreatePageAsync(string baseurl, string token, string entityId, string pageName, int index)
        {
            var url = baseurl + $"/api/rest/v1.0/entities/{entityId}/layout/pages?force=true";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    string layout = "{\"data\": {\"type\": \"layoutPage\",\"attributes\": {\"name\": \"" + pageName + "\",\"index\": " + (index) + "} } }";
                    // Make the Get request
                    var content = new StringContent(layout, Encoding.UTF8, "application/vnd.api+json");

                    var response = await client.PostAsync(url, content);//, content);
                    return response.Content.ReadAsStringAsync().Result;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }

        public async Task<string> GetMaterialLibrariesAsync(string baseurl, string token)
        {
            var url = baseurl + $"/api/rest/v1.0/materials/libraries/";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    // Make the Get request
                    var response = await client.GetStringAsync(url);//, content);
                    return response;

                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }
        public async Task<string> GetMaterialLibraryPropsAsync(string baseurl, string token, string enittyId)
        {
            var url = baseurl + $"/api/rest/v1.0/materials/" + enittyId + "/properties";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    // Make the Get request
                    var response = await client.GetStringAsync(url);//, content);
                    return response;

                }
                catch (Exception ex)
                {
                    Log.Error("GetMaterialLibraryPropsAsync " + $"Error during request: {ex.Message}");
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }

        public async Task<string> GetPageAsync(string baseurl, string token, string entityId)
        {
            var url = baseurl + $"/api/rest/v1.0/entities/{entityId}/layout/pages";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    // Make the Get request
                    var response = await client.GetStringAsync(url);//, content);
                    return response;

                }
                catch (Exception ex)
                {
                    Log.Error("GetPageAsync " + $"Error during request: {ex.Message}");
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }

        public async Task<string> GetLocationIndexAsync(string baseurl, string token, string entityId)
        {
            var url = baseurl + $"/api/rest/v1.0/entities/{entityId}/layout/location";

            // Create the HTTP client
            using (var client = new HttpClient())
            {
                // Set the request headers
                client.DefaultRequestHeaders.Add("accept", "application/vnd.api+json");
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

                try
                {
                    // Make the Get request
                    var response = await client.GetStringAsync(url);//, content);
                    return response;

                }
                catch (Exception ex)
                {
                    Log.Error("GetLocationIndexAsync " + $"Error during request: {ex.Message}");
                    Console.WriteLine($"Error during request: {ex.Message}");
                    return ex.Message;
                }
                return null;
            }
        }

        private static string GetFieldPageIDInSourceTenant(ISNBEntity? entity)
        {
            string pageName = "Contents";

            if (entity != null && entity is SNBContent field)
            {
                SNBExperiment hostingExperiment = (SNBExperiment)field.ParentEntity!;

                if (hostingExperiment != null)
                {
                    JsonObject fieldLayoutInSourceTenant = JsonNode.Parse(field.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();
                    JsonObject layoutInSourceTenant = JsonNode.Parse(hostingExperiment.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();
                    JsonArray pages = layoutInSourceTenant!["pages"]!.AsArray();

                    JsonObject? targetPage = pages.Select(x => x!.AsObject()).ToList().Find(p => p["elements"]!.AsArray().Select(i => i!.ToString()).Contains(fieldLayoutInSourceTenant["id"]!.ToString()));

                    if (targetPage != null)
                        pageName = targetPage["id"]!.ToString();
                }
            }
            return pageName;
        }
        private static string GetFieldPageNameInSourceTenant(ISNBEntity? entity)
        {
            string pageName = "Contents";

            if (entity != null && entity is SNBContent field)
            {
                SNBExperiment hostingExperiment = (SNBExperiment)field.ParentEntity!;

                if (hostingExperiment != null)
                {
                    JsonObject fieldLayoutInSourceTenant = JsonNode.Parse(field.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();
                    JsonObject layoutInSourceTenant = JsonNode.Parse(hostingExperiment.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();
                    JsonArray pages = layoutInSourceTenant!["pages"]!.AsArray();

                    JsonObject? targetPage = pages.Select(x => x!.AsObject()).ToList().Find(p => p["elements"]!.AsArray().Select(i => i!.ToString()).Contains(fieldLayoutInSourceTenant["id"]!.ToString()));

                    if (targetPage != null)
                        pageName = targetPage["name"]!.ToString();
                }
            }
            return pageName;
        }

        //private async Task GenerateSourceExperimentHistory(ISNBEntity? entity)
        //{
        //    if (entity != null && entity is SNBExperiment experiment)
        //    {
        //        var getHistoryPDF = await SignalsCommonHttpMethods.GetEntityHistoryPDF(client: signalsHttpClient!,
        //                                                                               resilientPolicies: signalsResilientPolicies,
        //                                                                               tenantBaseAddress: SourceTenantBaseAddress!,
        //                                                                               bearerToken: SourceTenantBearerToken!,
        //                                                                               experiment.SourceTenantUniqueIdentifier,
        //                                                                               cancellationToken: SignalsCancellationToken);
        //        if (getHistoryPDF.Outcome == OutcomeType.Successful)
        //        {
        //            string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "History");

        //            if (!Directory.Exists(temporaryFolder))
        //                Directory.CreateDirectory(temporaryFolder);

        //            string localFileName = System.IO.Path.Combine(temporaryFolder,
        //                                                string.Join("_", experiment.SourceTenantUniqueIdentifier!.ToString().Split(System.IO.Path.GetInvalidFileNameChars()))) + "_history.pdf";

        //            using (var downloadFileContents = await getHistoryPDF.Result.Content.ReadAsStreamAsync())
        //            {
        //                using FileStream fs = new(localFileName, FileMode.Create, FileAccess.Write);
        //                await downloadFileContents.CopyToAsync(fs);
        //                fs.Close();
        //            }

        //            string uuid = await UploadFieldContents(SignalsFieldTypes.Pdf, $"{experiment.SourceTenantAttributes!["name"]}_History", localFileName, "application/pdf", entity.Name, false);
        //            JsonObject attributes = new()
        //            {
        //                { "type", SignalsFieldTypes.Pdf },
        //                { "name", $"{experiment.SourceTenantAttributes!["name"]}_History" },
        //                { "contents_uuid", uuid },
        //                { "layout", new JsonObject() { ["id"] = Guid.NewGuid().ToString() }.ToJsonString() }
        //            };

        //            var historyPdfField = SNBContent.CreateContent(experiment, attributes, attributes);
        //            await UpdateEntityLayout(LayoutOperations.AddElement, historyPdfField, "Experiment History");
        //            await CreateEntity(historyPdfField, null);
        //            await UpdateEntityLayout(LayoutOperations.SaveElement, historyPdfField, "Experiment History");
        //            await RefreshEntityAttributesFromTargetTenant(experiment);
        //        }
        //    }
        //}

        private static async Task<string> ParseErrorMessage(string title, PolicyResult<HttpResponseMessage> serverResponse)
        {
            StringBuilder errorMessage = new();
            errorMessage.Append($"{title}: '");

            if (serverResponse.FinalException != null)
                errorMessage.Append(serverResponse.FinalException.Message);

            if (serverResponse.FinalHandledResult != null)
            {
                JsonObject serverException = JsonNode.Parse(await serverResponse.FinalHandledResult.Content.ReadAsStringAsync())!.AsObject();

                if (serverException != null && serverException.ContainsKey("errors"))
                {
                    JsonArray serverErrors = serverException["errors"]!.AsArray();
                    foreach (var currentError in serverErrors)
                    {
                        if (currentError!.AsObject().ContainsKey("detail"))
                            errorMessage.AppendLine(currentError!.AsObject()["detail"]!.ToString());
                    }
                }

                if (serverException != null && serverException.ContainsKey("error") && serverException.ContainsKey("causes"))
                {
                    JsonArray serverErrors = serverException["causes"]!.AsArray();
                    foreach (var currentError in serverErrors)
                    {
                        if (currentError!.AsObject().ContainsKey("description"))
                            errorMessage.AppendLine(currentError!.AsObject()["description"]!.ToString());
                    }
                }
            }

            errorMessage.Append("'.");
            return errorMessage.ToString();
        }

        private static void PrepareEntityAttributesForTargetTenant(ISNBEntity? entity)
        {
            if (entity != null && entity.SourceTenantAttributes != null)
            {
                JsonObject temporaryTargetAttributes = new()
                {
                    { "name", entity.SourceTenantAttributes!["name"]!.ToString() },
                    { "type", entity.SourceTenantAttributes!["type"]!.ToString() }
                };

                if (entity.SourceTenantAttributes.ContainsKey("digest"))
                    temporaryTargetAttributes.Add("digest", entity.SourceTenantAttributes["digest"]!.ToString());

                if (entity.SourceTenantAttributes.ContainsKey("description"))
                    temporaryTargetAttributes.Add("description", entity.SourceTenantAttributes["description"]!.ToString());

                if (entity.SourceTenantAttributes.ContainsKey("fields"))
                    temporaryTargetAttributes.Add("fields", JsonNode.Parse(entity.SourceTenantAttributes!["fields"]!.ToJsonString())!.AsObject());

                if (entity is SNBContent field)
                {
                    temporaryTargetAttributes.Add("layout", new JsonObject() { ["id"] = Guid.NewGuid().ToString() }.ToJsonString());
                }

                entity.TargetTenantAttributes = temporaryTargetAttributes;
            }
        }

        private async Task RefreshEntityAttributesFromTargetTenant(ISNBEntity? entity)
        {
            if (entity != null)
            {
                var refreshEntityAttributesFromTargetTenant = await SignalsCommonHttpMethods.GetEntityAttributes(client: signalsHttpClient!,
                                                                                                                     resilientPolicies: signalsResilientPolicies,
                                                                                                                     tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                     bearerToken: TargetTenantBearerToken!,
                                                                                                                     entityId: entity.TargetTenantUniqueIdentifier!,
                                                                                                                     cancellationToken: SignalsCancellationToken);
                if (refreshEntityAttributesFromTargetTenant.Outcome == OutcomeType.Successful)
                {
                    string json = await refreshEntityAttributesFromTargetTenant.Result.Content.ReadAsStringAsync();
                    try
                    { entity.TargetTenantAttributes = JsonNode.Parse(json)!.AsObject(); }catch(Exception ex)
                    {

                    }
                }
                else
                {
                    Log.Error("RefreshEntityAttributesFromTargetTenant " + await ParseErrorMessage($"An error occurred while refreshing {entity.Name} metadata", refreshEntityAttributesFromTargetTenant));
                    throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while refreshing {entity.Name} metadata", refreshEntityAttributesFromTargetTenant));
                }
            }
        }

        private async Task<SNBJournal?> SearchJournalByName(SNBUser owner, string journalName)
        {
            var getJournalMetadataByNameInSourceTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                    resilientPolicies: signalsResilientPolicies,
                                                                                                    tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                    bearerToken: SourceTenantBearerToken!,
                                                                                                    entityOwnerId: owner.SourceTenantUniqueIdentifier!,
                                                                                                    entityParentId: null,
                                                                                                    entityType: "journal",
                                                                                                    entityName: journalName,
                                                                                                    isTemplate: false,
                                                                                                    cancellationToken: SignalsCancellationToken);
            if (getJournalMetadataByNameInSourceTenant.Outcome == OutcomeType.Successful)
            {
                JsonObject? journalMetadataInSourceTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getJournalMetadataByNameInSourceTenant.Result.Content.ReadAsStringAsync());

                if (journalMetadataInSourceTenant != null)
                {
                    JsonObject? journalAttributesInSourceTenant = await GetEntityAttributes(SourceTenantBaseAddress, SourceTenantBearerToken, "-- in source tenant -- journal", journalName, journalMetadataInSourceTenant["eid"]!.ToString());
                    JsonObject? journalAttributesInTargetTenant = null;

                    if (journalAttributesInSourceTenant != null)
                    {
                        var getJournalMetadataByNameInTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                                                 entityOwnerId: owner.SourceTenantUniqueIdentifier!,
                                                                                                                 entityParentId: null,
                                                                                                                 entityType: "journal",
                                                                                                                 entityName: journalName,
                                                                                                                 isTemplate: false,
                                                                                                                 cancellationToken: SignalsCancellationToken);
                        if (getJournalMetadataByNameInTargetTenant.Outcome == OutcomeType.Successful)
                        {
                            JsonObject? journalMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getJournalMetadataByNameInTargetTenant.Result.Content.ReadAsStringAsync());

                            if (journalMetadataInTargetTenant != null)
                                journalAttributesInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- journal", journalName, journalMetadataInTargetTenant["eid"]!.ToString());

                            SNBJournal newlyAddedJournal = SNBJournal.CreateJournal(owner, journalAttributesInSourceTenant, journalAttributesInTargetTenant);
                            Log.Information($"Fetched Journal '{newlyAddedJournal.Name}'");

                            var getExperimentContentsInSourceTenant = await SignalsCommonHttpMethods.GetEntityContents(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                         bearerToken: SourceTenantBearerToken!,
                                                                                                         entityId: newlyAddedJournal.SourceTenantUniqueIdentifier,
                                                                                                         cancellationToken: SignalsCancellationToken);
                            if (getExperimentContentsInSourceTenant.Outcome == OutcomeType.Successful)
                            {
                                JsonArray experimentFields = JsonNode.Parse(await getExperimentContentsInSourceTenant.Result.Content.ReadAsStringAsync())!.AsArray();
                                if (newlyAddedJournal.SourceTenantAttributes!.ContainsKey("layout"))
                                {
                                    JsonObject experimentLayout = JsonNode.Parse(newlyAddedJournal.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();

                                    JsonArray experimentPages = experimentLayout!["pages"]!.AsArray();

                                    foreach (var currentPage in experimentPages)
                                    {
                                        JsonArray elementsInPage = currentPage!.AsObject()["elements"]!.AsArray();
                                        foreach (var currentElement in elementsInPage)
                                        {
                                            string currentElementId = currentElement!.ToString();
                                            for (int currentFieldIndex = 0; currentFieldIndex < experimentFields.Count; currentFieldIndex++)
                                            {
                                                JsonObject currentFieldLayout = JsonNode.Parse(experimentFields[currentFieldIndex]!.AsObject()["layout"]!.ToString())!.AsObject();
                                                if (string.Compare(currentFieldLayout["id"]!.ToString(), currentElementId, true) == 0)
                                                {
                                                    SNBJournalContent.CreateContent(newlyAddedJournal, experimentFields[currentFieldIndex]!.AsObject(), null);
                                                    break;
                                                }
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    for (int currentFieldIndex = 0; currentFieldIndex < experimentFields.Count; currentFieldIndex++)
                                    {
                                        if (!experimentFields[currentFieldIndex]["type"].ToString().ToLower().Equals("experiment"))
                                            SNBJournalContent.CreateContent(newlyAddedJournal, experimentFields[currentFieldIndex]!.AsObject(), null);
                                    }
                                }
                            }
                            return newlyAddedJournal;
                        }
                        else
                            throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving journal '{journalName}' metadata from target tenant", getJournalMetadataByNameInTargetTenant));
                    }
                    else
                        return null;
                }
                else
                    return null;
            }
            else
                throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving journal '{journalName}' metadata from source tenant", getJournalMetadataByNameInSourceTenant));
        }

        //handle samples
        private static readonly HttpClient httpClient = new HttpClient();

        public static async Task<string> FetchEntityPropertiesAsync(string baseUrl, string apiKey, string entityId)
        {
            string endpoint = $"/api/rest/v1.0/samples/{entityId}/properties";
            string url = $"{baseUrl}{endpoint}";

            httpClient.DefaultRequestHeaders.Clear();
            httpClient.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", apiKey);

            JObject response = null;
            string resp = "";

            response = await GetApiRequestAsync(url);
            if (response == null)
            {
                Log.Error("FetchEntityPropertiesAsync " + $"Error fetching properties for entity {entityId}: No response data.");
                Console.Error.WriteLine($"Error fetching properties for entity {entityId}: No response data.");

            }

            resp = response?.ToString();

            return resp;
        }
        public static async Task<string> FetchEntityAsync(string url, string token)
        {
            httpClient.DefaultRequestHeaders.Clear();

            httpClient.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);

            JObject response = null;
            string resp = "";
            response = await GetApiRequestAsync(url);
            if (response == null)
            {
                Log.Error("FetchEntityAsync " + $"Error fetching entity {url}: No response data.");
                Console.Error.WriteLine($"Error fetching entity {url}: No response data.");

            }
            resp = response?.ToString();
            return resp;
        }

        public static async Task<JObject> GetApiRequestAsync(string url)
        {
            try
            {
                HttpResponseMessage response = await httpClient.GetAsync(url);

                string responseBody = await response.Content.ReadAsStringAsync();
                return JObject.Parse(responseBody);
            }
            catch (Exception ex)
            {
                Log.Error("GetApiRequestAsync " + ex.Message.ToString());
                return null;
            }
        }

        public static async Task<string> GetApiRequestAsync(string url, string token)
        {
            try
            {
                var handler = new HttpClientHandler
                {
                    //UseProxy = true,
                    //Proxy = WebRequest.DefaultWebProxy,
                    //DefaultProxyCredentials = CredentialCache.DefaultCredentials
                    ServerCertificateCustomValidationCallback = HttpClientHandler.DangerousAcceptAnyServerCertificateValidator
                };
                var _httpClient = new HttpClient(handler);
                //System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls13;
                httpClient.DefaultRequestHeaders.Clear();
                httpClient.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
                //httpClient.DefaultRequestHeaders.Add("x-api-key", token);
                HttpResponseMessage response = await httpClient.GetAsync(url);

                string responseBody = await response.Content.ReadAsStringAsync();
                return responseBody;
            }
            catch (Exception ex)
            {

                return $"Error fetching data from {url}: {ex.Message}";
            }
        }
        public static async Task<string> GetApiRequestApikeyAsync(string url, string token)
        {
            try
            {
                var handler = new HttpClientHandler
                {
                    //UseProxy = true,
                    //Proxy = WebRequest.DefaultWebProxy,
                    //DefaultProxyCredentials = CredentialCache.DefaultCredentials
                    ServerCertificateCustomValidationCallback = HttpClientHandler.DangerousAcceptAnyServerCertificateValidator
                };
                var _httpClient = new HttpClient(handler);
                //System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls13;
                httpClient.DefaultRequestHeaders.Clear();
                // httpClient.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
                httpClient.DefaultRequestHeaders.Add("x-api-key", token);
                HttpResponseMessage response = await httpClient.GetAsync(url);

                string responseBody = await response.Content.ReadAsStringAsync();
                return responseBody;
            }
            catch (Exception ex)
            {

                return $"Error fetching data from {url}: {ex.Message}";
            }
        }
        private async Task<SNBExperiment?> SearchExperimentByName(SNBUser owner, string experimentName, bool isTemplate)
        {
            var getExperimentMetadataByOwnerInSourceTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                         bearerToken: SourceTenantBearerToken!,
                                                                                                         entityOwnerId: owner.SourceTenantUniqueIdentifier!,
                                                                                                         entityParentId: null,
                                                                                                         entityType: "experiment",
                                                                                                         entityName: experimentName,
                                                                                                         isTemplate: isTemplate,
                                                                                                         cancellationToken: SignalsCancellationToken);

            var getExperimentMetadataByOwnerInTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                         entityOwnerId: null,
                                                                                                         entityParentId: null,
                                                                                                         entityType: "experiment",
                                                                                                         entityName: experimentName,
                                                                                                         isTemplate: isTemplate,
                                                                                                         cancellationToken: SignalsCancellationToken);

            if (getExperimentMetadataByOwnerInSourceTenant.Outcome == OutcomeType.Successful && getExperimentMetadataByOwnerInTargetTenant.Outcome == OutcomeType.Successful)
            {
                JsonObject? journalAttributesInSourceTenant = null;
                JsonObject? journalAttributesInTargetTenant = null;

                JsonObject? experimentAttributesInSourceTenant = null;
                JsonObject? experimentAttributesInTargetTenant = null;

                JsonObject? experimentMetadataInSourceTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getExperimentMetadataByOwnerInSourceTenant.Result.Content.ReadAsStringAsync());
                JsonObject? experimentMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getExperimentMetadataByOwnerInTargetTenant.Result.Content.ReadAsStringAsync());

                if (experimentMetadataInSourceTenant != null)
                {
                    experimentAttributesInSourceTenant = await GetEntityAttributes(SourceTenantBaseAddress, SourceTenantBearerToken, "-- in source tenant -- experiment", experimentName, experimentMetadataInSourceTenant["eid"]!.ToString());

                    if (experimentAttributesInSourceTenant != null && experimentMetadataInSourceTenant.ContainsKey("notebookEid"))
                    {
                        SNBJournal? existingJournal = owner.Journals.Find(x => string.Compare(x.SourceTenantUniqueIdentifier, experimentMetadataInSourceTenant["notebookEid"]!.ToString(), true) == 0);

                        if (existingJournal != null)
                            journalAttributesInSourceTenant = existingJournal.SourceTenantAttributes;
                        else
                            journalAttributesInSourceTenant = await GetEntityAttributes(SourceTenantBaseAddress, SourceTenantBearerToken, "-- in source tenant -- journal", "", experimentMetadataInSourceTenant["notebookEid"]!.ToString());
                    }
                }

                if (experimentMetadataInTargetTenant != null)
                {
                    experimentAttributesInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- experiment", experimentName, experimentMetadataInTargetTenant["eid"]!.ToString());

                    if (experimentAttributesInTargetTenant != null && experimentMetadataInTargetTenant.ContainsKey("notebookEid"))
                    {
                        SNBJournal? existingJournal = owner.Journals.Find(x => string.Compare(x.TargetTenantUniqueIdentifier, experimentMetadataInTargetTenant["notebookEid"]!.ToString(), true) == 0);

                        if (existingJournal != null)
                            journalAttributesInTargetTenant = existingJournal.TargetTenantAttributes;
                        else
                            journalAttributesInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- journal", "", experimentMetadataInTargetTenant["notebookEid"]!.ToString());
                    }
                }

                // Special case: At this point, we know the target experiment does not exists, BUT the target journal MIGHT
                if (journalAttributesInSourceTenant != null && journalAttributesInTargetTenant == null)
                {
                    var getJournalMetadataByOwnerInTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                              resilientPolicies: signalsResilientPolicies,
                                                                                                              tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                              bearerToken: TargetTenantBearerToken!,
                                                                                                              entityOwnerId: owner.TargetTenantUniqueIdentifier,
                                                                                                              entityParentId: null,
                                                                                                              entityType: "journal",
                                                                                                              entityName: journalAttributesInSourceTenant["name"]!.ToString(),
                                                                                                              isTemplate: false,
                                                                                                              cancellationToken: SignalsCancellationToken);

                    if (getJournalMetadataByOwnerInTargetTenant.Outcome == OutcomeType.Successful)
                    {
                        JsonObject? journalMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getJournalMetadataByOwnerInTargetTenant.Result.Content.ReadAsStringAsync());

                        if (journalMetadataInTargetTenant != null)
                        { journalAttributesInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- journal", journalAttributesInSourceTenant["name"]!.ToString(), journalMetadataInTargetTenant["eid"]!.ToString()); }
                        else
                        {
                            getJournalMetadataByOwnerInTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                           resilientPolicies: signalsResilientPolicies,
                                                                                                           tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                           bearerToken: TargetTenantBearerToken!,
                                                                                                           entityOwnerId: null,//  owner.TargetTenantUniqueIdentifier,
                                                                                                           entityParentId: null,
                                                                                                           entityType: "journal",
                                                                                                           entityName: journalAttributesInSourceTenant["name"]!.ToString(),
                                                                                                           isTemplate: false,
                                                                                                           cancellationToken: SignalsCancellationToken);

                            if (getJournalMetadataByOwnerInTargetTenant.Outcome == OutcomeType.Successful)
                            {
                                journalMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getJournalMetadataByOwnerInTargetTenant.Result.Content.ReadAsStringAsync());

                                if (journalMetadataInTargetTenant != null)
                                    journalAttributesInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- journal", journalAttributesInSourceTenant["name"]!.ToString(), journalMetadataInTargetTenant["eid"]!.ToString());
                            }
                        }
                    }
                }

                if (experimentAttributesInSourceTenant != null)
                {
                    SNBExperiment? newExperiment = null;

                    if (journalAttributesInSourceTenant != null)
                    {
                        SNBJournal? existingJournal = owner.Journals.Find(x => string.Compare(x.SourceTenantUniqueIdentifier, journalAttributesInSourceTenant["eid"]!.ToString(), true) == 0);

                        if (existingJournal == null)
                        {
                            SNBJournal newJournal = SNBJournal.CreateJournal(owner, journalAttributesInSourceTenant, journalAttributesInTargetTenant);
                            Log.Information($"Fetched Journal '{newJournal.Name}'.");
                            newExperiment = SNBExperiment.CreateExperiment(newJournal, experimentAttributesInSourceTenant, experimentAttributesInTargetTenant);
                            Log.Information($"Fetched Experiment '{newExperiment.Name}' of Journal '{newJournal.Name}'.");
                        }
                        else
                        {
                            newExperiment = SNBExperiment.CreateExperiment(existingJournal, experimentAttributesInSourceTenant, experimentAttributesInTargetTenant);
                            Log.Information($"Fetched Experiment '{newExperiment.Name}' of Journal '{existingJournal.Name}'.");
                        }
                    }
                    else
                    {
                        newExperiment = SNBExperiment.CreateExperiment(owner, experimentAttributesInSourceTenant, experimentAttributesInTargetTenant);
                        Log.Information($"Fetched Experiment '{newExperiment.Name}'.");
                    }


                    if (newExperiment != null)
                    {
                        var getExperimentInternalReferences = await SignalsCommonHttpMethods.GetEntityReferences(client: signalsHttpClient!,
                                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                                 tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                                 bearerToken: SourceTenantBearerToken!,
                                                                                                                 entityId: newExperiment.SourceTenantUniqueIdentifier,
                                                                                                                 cancellationToken: SignalsCancellationToken);
                        if (getExperimentInternalReferences.Outcome == OutcomeType.Successful)
                        {
                            var internalReferences = System.Text.Json.JsonSerializer.Deserialize<List<SNBReference>>(
                                await getExperimentInternalReferences.Result.Content.ReadAsStringAsync(),
                                new JsonSerializerOptions
                                {
                                    PropertyNameCaseInsensitive = true
                                }
                            );

                            if (internalReferences != null)
                            {
                                newExperiment.SourceTenantInternalReferences = internalReferences;
                            }
                        }

                        var getExperimentContentsInSourceTenant = await SignalsCommonHttpMethods.GetEntityContents(client: signalsHttpClient!,
                                                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                                                   tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                                                   bearerToken: SourceTenantBearerToken!,
                                                                                                                   entityId: newExperiment.SourceTenantUniqueIdentifier,
                                                                                                                   cancellationToken: SignalsCancellationToken);
                        if (getExperimentContentsInSourceTenant.Outcome == OutcomeType.Successful)
                        {
                            JsonArray experimentFields = JsonNode.Parse(await getExperimentContentsInSourceTenant.Result.Content.ReadAsStringAsync())!.AsArray();
                            List<int> addedIndexes = new List<int>();

                            if (newExperiment.SourceTenantAttributes!.ContainsKey("layout"))
                            {
                                JsonObject experimentLayout = JsonNode.Parse(newExperiment.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();

                                JsonArray experimentPages = experimentLayout!["pages"]!.AsArray();

                                foreach (var currentPage in experimentPages)
                                {
                                    JsonArray elementsInPage = currentPage!.AsObject()["elements"]!.AsArray();
                                    foreach (var currentElement in elementsInPage)
                                    {
                                        string currentElementId = currentElement!.ToString();
                                        for (int currentFieldIndex = 0; currentFieldIndex < experimentFields.Count; currentFieldIndex++)
                                        {
                                            JsonObject currentFieldLayout = JsonNode.Parse(experimentFields[currentFieldIndex]!.AsObject()["layout"]!.ToString())!.AsObject();
                                            if (string.Compare(currentFieldLayout["id"]!.ToString(), currentElementId, true) == 0)
                                            {
                                                SNBContent.CreateContent(newExperiment, experimentFields[currentFieldIndex]!.AsObject(), null);
                                                addedIndexes.Add(currentFieldIndex);
                                                break;
                                            }
                                        }
                                    }
                                }
                            }
                            else
                            {
                                for (int currentFieldIndex = 0; currentFieldIndex < experimentFields.Count; currentFieldIndex++)
                                    SNBContent.CreateContent(newExperiment, experimentFields[currentFieldIndex]!.AsObject(), null);
                            }
                            //if a child was missed then add it back
                            if (newExperiment.Fields.Count < experimentFields.Count)
                            {
                                int max = experimentFields.Count;
                                List<int> missing = Enumerable.Range(0, max).Except(addedIndexes).ToList();
                                foreach (int currentFieldIndex in missing)
                                    SNBContent.CreateContent(newExperiment, experimentFields[currentFieldIndex]!.AsObject(), null);
                            }
                            return newExperiment;
                        }
                        else
                            throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while retrieving '{experimentName}' children (fields) from Source tenant", getExperimentContentsInSourceTenant));
                    }
                    else
                        return null;
                }
                else
                    return null;
            }
            else
            {
                StringBuilder errorMessage = new();

                if (getExperimentMetadataByOwnerInSourceTenant.Outcome == OutcomeType.Failure)
                    errorMessage.AppendLine(await ParseErrorMessage($"An error occurred while retrieving '{experimentName}' metadata", getExperimentMetadataByOwnerInSourceTenant));

                if (getExperimentMetadataByOwnerInTargetTenant.Outcome == OutcomeType.Failure)
                    errorMessage.AppendLine(await ParseErrorMessage($"An error occurred while retrieving '{experimentName}' metadata", getExperimentMetadataByOwnerInTargetTenant));
                Log.Error("SearchExperimentByName " + errorMessage.ToString());
                throw new InvalidOperationException(errorMessage.ToString());
            }
        }
        private async Task<string?> SearchMaterialByName(string entityName, string parentnametoLog)
        {
            string linkId = "";


            var getEntityInTargetTenant = await SignalsCommonHttpMethods.SearchEntityMaterials(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                         entityOwnerId: null,
                                                                                                         entityParentId: null,
                                                                                                         entityType: null,
                                                                                                         entityName: entityName,
                                                                                                         isTemplate: false,
                                                                                                         cancellationToken: SignalsCancellationToken);
            if (getEntityInTargetTenant.Outcome == OutcomeType.Successful)
            {

                JsonObject? journalAttributesInTargetTenant = null;

                JsonObject? experimentAttributesInTargetTenant = null;
                string strJson = await getEntityInTargetTenant.Result.Content.ReadAsStringAsync();
                JsonObject? experimentMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(strJson);


                if (getEntityInTargetTenant != null)
                {
                    Log.Information("SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog);
                    try
                    {
                        experimentMetadataInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- experiment", entityName, experimentMetadataInTargetTenant["eid"]!.ToString());
                    }
                    catch (Exception ex)
                    {
                        Log.Information("ERROR SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog + " exception " + ex.Message);
                        Log.Information(entityName + " ExperimentName: " + parentnametoLog + " SKIPPED ON STAGE");
                        File.AppendAllLines(@"C:\Temp\SignalsMigration\SearchMaterialByNameLog.txt", new List<string> { entityName + " ExperimentName: " + parentnametoLog });
                        //SKIPPED ONLY ON DEV
                        return "";
                        //throw new InvalidOperationException("ERROR SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog + " exception " + ex.Message);
                    }
                    if (experimentMetadataInTargetTenant != null && experimentMetadataInTargetTenant.ContainsKey("eid"))
                    {
                        linkId = experimentMetadataInTargetTenant["eid"]!.ToString();
                    }
                }

                return linkId;

            }
            else
            {
                StringBuilder errorMessage = new();


                if (getEntityInTargetTenant.Outcome == OutcomeType.Failure)
                    errorMessage.AppendLine(await ParseErrorMessage($"An error occurred while retrieving '{entityName}' metadata", getEntityInTargetTenant));
                Log.Error("SearchEntityByName " + errorMessage.ToString());
                throw new InvalidOperationException(errorMessage.ToString());
            }
        }

        private async Task<string?> SearchMaterialByBarcode(string barcode, string parentnametoLog)
        {
            string linkId = "";


            var getEntityInTargetTenant = await SignalsCommonHttpMethods.SearchEntityMaterialsByBarcode(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                         entityOwnerId: null,
                                                                                                         entityParentId: null,
                                                                                                         entityType: null,
                                                                                                         barcode: barcode,
                                                                                                         isTemplate: false,
                                                                                                         cancellationToken: SignalsCancellationToken);
            if (getEntityInTargetTenant.Outcome == OutcomeType.Successful)
            {
                JsonObject? journalAttributesInTargetTenant = null;
                JsonObject? experimentAttributesInTargetTenant = null;
                string strJson = await getEntityInTargetTenant.Result.Content.ReadAsStringAsync();
                JsonObject? experimentMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(strJson);
                if (experimentMetadataInTargetTenant == null)
                {
                    getEntityInTargetTenant = await SignalsCommonHttpMethods.SearchEntityMaterialsByBarcode(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                         entityOwnerId: null,
                                                                                                         entityParentId: null,
                                                                                                         entityType: null,
                                                                                                         barcode: barcode,
                                                                                                         isTemplate: false,
                                                                                                         cancellationToken: SignalsCancellationToken);
                }
                if (getEntityInTargetTenant != null)
                {
                    Log.Information("SearchEntityByName barcode " + barcode + " ExperimentName: " + parentnametoLog);
                    try
                    {
                        experimentMetadataInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- experiment", barcode, experimentMetadataInTargetTenant["eid"]!.ToString());
                    }
                    catch (Exception ex)
                    {
                        Log.Information("ERROR SearchEntityByName barcode " + barcode + " ExperimentName: " + parentnametoLog + " exception " + ex.Message);
                        Log.Information(barcode + " ExperimentName: " + parentnametoLog + " SKIPPED ON STAGE");
                        File.AppendAllLines(@"C:\Temp\SignalsMigration\SearchEntityMaterialsByBarcode.txt", new List<string> { barcode + " ExperimentName: " + parentnametoLog });
                        throw new InvalidOperationException("ERROR SearchEntityByName barcode " + barcode + " ExperimentName: " + parentnametoLog + " exception " + ex.Message);
                    }
                    if (experimentMetadataInTargetTenant != null && experimentMetadataInTargetTenant.ContainsKey("eid"))
                    {
                        linkId = experimentMetadataInTargetTenant["eid"]!.ToString();
                    }
                }

                return linkId;

            }
            else
            {
                StringBuilder errorMessage = new();


                if (getEntityInTargetTenant.Outcome == OutcomeType.Failure)
                    errorMessage.AppendLine(await ParseErrorMessage($"An error occurred while retrieving '{barcode}' metadata", getEntityInTargetTenant));
                Log.Error("SearchEntityByName " + errorMessage.ToString());
                throw new InvalidOperationException(errorMessage.ToString());
            }
        }
        private async Task<string?> SearchEntityByName(string entityName, string parentnametoLog)
        {
            string linkId = "";
            File.AppendAllLines(@"C:\temp\SignalsMigration\Links.txt", new string[] { entityName });
            var getEntityInTargetTenant = await SignalsCommonHttpMethods.SearchEntity(client: signalsHttpClient!,
                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                         entityOwnerId: null,
                                                                                                         entityParentId: null,
                                                                                                         entityType: null,
                                                                                                         entityName: entityName,
                                                                                                         isTemplate: false,
                                                                                                         cancellationToken: SignalsCancellationToken);

            if (getEntityInTargetTenant.Outcome == OutcomeType.Successful)
            {

                JsonObject? journalAttributesInTargetTenant = null;

                JsonObject? experimentAttributesInTargetTenant = null;
                string strJson = await getEntityInTargetTenant.Result.Content.ReadAsStringAsync();


                JObject paresedres = JObject.Parse(strJson);
                int count = paresedres["data"].Count();
                if (count == 0)
                {
                    File.AppendAllLines(@"C:\temp\SignalsMigration\SearchEntityLogs.txt", new string[] { " Failed Filling NON-EXISTGING " + entityName });
                    throw new InvalidOperationException(" Failed Filling NON-EXISTGING " + entityName);
                }

                JsonObject? experimentMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(strJson);


                if (getEntityInTargetTenant != null)
                {
                    Log.Information("SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog);
                    try
                    {
                        experimentMetadataInTargetTenant = await GetEntityAttributes(TargetTenantBaseAddress, TargetTenantBearerToken, "-- in target tenant -- experiment", entityName, experimentMetadataInTargetTenant["eid"]!.ToString());
                    }
                    catch (Exception ex)
                    {
                        File.AppendAllLines(@"C:\temp\SignalsMigration\SearchEntityLogs.txt", new string[] { "ERROR SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog + " exception " + ex.Message });
                        Log.Information("ERROR SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog + " exception " + ex.Message);
                        throw new InvalidOperationException("ERROR SearchEntityByName " + entityName + " ExperimentName: " + parentnametoLog + " exception " + ex.Message);
                    }
                    if (experimentMetadataInTargetTenant != null && experimentMetadataInTargetTenant.ContainsKey("eid"))
                    {
                        linkId = experimentMetadataInTargetTenant["eid"]!.ToString();
                    }
                }

                return linkId;

            }
            else
            {
                StringBuilder errorMessage = new();


                if (getEntityInTargetTenant.Outcome == OutcomeType.Failure)
                    errorMessage.AppendLine(await ParseErrorMessage($"An error occurred while retrieving '{entityName}' metadata", getEntityInTargetTenant));
                Log.Error("SearchEntityByName " + errorMessage.ToString());
                throw new InvalidOperationException(errorMessage.ToString());
            }
        }

        private async Task UpdateEntityLayout(LayoutOperations layoutOperation, ISNBEntity? entity, string targetPageName = "Contents")
        {
            if (entity != null)
            {
                if (layoutOperation == LayoutOperations.AddElement || layoutOperation == LayoutOperations.SaveElement)
                {
                    if (entity is SNBContent field)
                    {
                        SNBExperiment hostingExperiment = (SNBExperiment)field.ParentEntity!;

                        if (hostingExperiment != null)
                        {
                            if (hostingExperiment.TargetTenantAttributes!.ContainsKey("layout"))
                            {
                                JsonObject fieldLayout = JsonNode.Parse(field.TargetTenantAttributes!["layout"]!.ToString())!.AsObject();
                                JsonObject namedLayoutObject = new()
                                    {
                                        { "id", fieldLayout["id"]!.ToString() },
                                        { "fname", field.TargetTenantAttributes["name"]!.ToString() }
                                    };

                                JsonObject updatedLayout = JsonNode.Parse(hostingExperiment.TargetTenantAttributes!["layout"]!.ToString())!.AsObject();
                                JsonArray pages = updatedLayout!["pages"]!.AsArray();
                                JsonArray elements = updatedLayout!["elements"]!.AsArray();

                                //handle pages with same name
                                JsonObject sourceTenantLayout = JsonNode.Parse(hostingExperiment.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();
                                JsonArray pagesSrc = sourceTenantLayout!["pages"]!.AsArray();
                                if (layoutOperation == LayoutOperations.AddElement)
                                {
                                    List<JsonNode> foundPages = null;
                                    string locationDetails = await GetLocationIndexAsync(SourceTenantBaseAddress, SourceTenantBearerToken, field.SourceTenantUniqueIdentifier.ToString());
                                    if (locationDetails.Contains("The SSL connection could not be established, see inner exception."))
                                    {
                                        Thread.Sleep(3000);
                                        locationDetails = await GetLocationIndexAsync(SourceTenantBaseAddress, SourceTenantBearerToken, field.SourceTenantUniqueIdentifier.ToString());
                                    }
                                    bool error = false;
                                    try { JsonObject.Parse(locationDetails); }
                                    catch (Exception ex)
                                    {
                                        error = true;
                                        //for debug
                                        //if page location is not reacheable try to get it by name from the source pages
                                        foundPages = pagesSrc.Where(x => x["name"].ToString() == targetPageName).ToList();
                                    }
                                    List<JsonNode> pageMatchesInTrg = null; string pageid = "";
                                    if (foundPages != null && foundPages.Count > 0)
                                    {
                                        pageMatchesInTrg = foundPages;
                                        pageid = foundPages[0]["id"].ToString();
                                    }
                                    else if (error == false)
                                    {
                                        JsonNode fieldLocationDetails = JsonObject.Parse(locationDetails);
                                        pageid = fieldLocationDetails["data"]["attributes"]["pageId"].ToString();
                                        pageMatchesInTrg = pages.AsArray().Where(y => y["name"].ToString() == targetPageName && y["id"].ToString() == pageid).ToList();
                                    }


                                    //check if the page has other pages with the same name
                                    var pageMatchesInSrc = pagesSrc.AsArray().Where(y => y["name"].ToString() == targetPageName).ToList();
                                    //check if pages with the same name exist 
                                    if (pageMatchesInTrg != null && pageMatchesInTrg.Count > 0 && pageMatchesInSrc.Count > 1 && pageMatchesInTrg.Count < pageMatchesInSrc.Count)
                                    {

                                        var srcChilds = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/" + SignalsExternalEndPoints.Entities + "/" + field.ParentEntity.SourceTenantUniqueIdentifier + "/layout/pages/" + pageid, SourceTenantBearerToken);
                                        JsonNode srcChildsJson = JsonObject.Parse(srcChilds);
                                        var srcChild = srcChildsJson["data"]["attributes"]["entities"].AsArray().Where(x => x["entityName"].ToString() == field.Name).ToList();
                                        if (srcChild.Count > 0)
                                        {
                                            JsonObject newPage = null;
                                            if (pageMatchesInTrg.Count == 0)
                                            {
                                                //create a new page with the same name
                                                newPage = new JsonObject()
                                        {
                                            { "id",pageid },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };

                                                //add the new page to the pages array
                                                pages.Add(newPage);

                                            }
                                            else
                                            {
                                                newPage = pageMatchesInTrg[0].AsObject();
                                            }
                                            //add the field to the new page
                                            newPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());

                                            elements.Add(namedLayoutObject);
                                        }
                                    }
                                    else if (pageMatchesInTrg != null && pageMatchesInTrg.Count > 0 && pageMatchesInSrc.Count > 1 && pageMatchesInTrg.Count == pageMatchesInSrc.Count)
                                    {
                                        var srcChilds = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/" + SignalsExternalEndPoints.Entities + "/" + field.ParentEntity.SourceTenantUniqueIdentifier + "/layout/pages/" + pageid, SourceTenantBearerToken);
                                        if (srcChilds.Contains("RequestValidationFailed"))
                                        {
                                            //error in the source UI so use the count of the page as index
                                            JsonObject? targetPage = pages.Select(x => x!.AsObject()).ToList().Find(p => string.Compare(p["name"]!.ToString(), targetPageName, true) == 0);

                                            //get id of the next page on source and use it as the page guid for mapping later
                                            string guid = pageid;// Guid.NewGuid().ToString();
                                            if (pageMatchesInTrg.Count > 0)
                                            {
                                                targetPage = pageMatchesInTrg[0].AsObject();
                                                guid = pageMatchesInTrg[0]["id"].ToString();
                                            }
                                            if (targetPage == null)
                                            {
                                                targetPage = new JsonObject()
                                        {
                                            { "id",guid },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };
                                                pages.Add(targetPage);
                                            }

                                            targetPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());
                                            elements.Add(namedLayoutObject);
                                        }
                                        else
                                        {
                                            JsonNode srcChildsJson = JsonObject.Parse(srcChilds);
                                            var srcChild = srcChildsJson["data"]["attributes"]["entities"].AsArray().Where(x => x["entityName"].ToString() == field.Name).ToList();
                                            if (srcChild.Count > 0)
                                            {
                                                JsonObject newPage = null;
                                                if (pageMatchesInTrg.Count == 0)
                                                {
                                                    //create a new page with the same name
                                                    newPage = new JsonObject()
                                        {
                                            { "id",pageid },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };

                                                    //add the new page to the pages array
                                                    pages.Add(newPage);

                                                }
                                                else
                                                {
                                                    newPage = pageMatchesInTrg[0].AsObject();
                                                }
                                                //add the field to the new page
                                                newPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());

                                                elements.Add(namedLayoutObject);
                                            }
                                        }
                                    }
                                    else if (pageMatchesInTrg != null && pageMatchesInTrg.Count == 0 && pageMatchesInSrc.Count > 1)
                                    {
                                        var srcChilds = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/" + SignalsExternalEndPoints.Entities + "/" + field.ParentEntity.SourceTenantUniqueIdentifier + "/layout/pages/" + pageid, SourceTenantBearerToken);
                                        if (srcChilds.Contains("RequestValidationFailed"))
                                        {
                                            //error in the source UI so use the count of the page as index
                                            JsonObject? targetPage = pages.Select(x => x!.AsObject()).ToList().Find(p => string.Compare(p["name"]!.ToString(), targetPageName, true) == 0);

                                            //get id of the next page on source and use it as the page guid for mapping later
                                            string guid = pageid;// Guid.NewGuid().ToString();
                                            if (pageMatchesInTrg.Count > 0)
                                            {
                                                targetPage = pageMatchesInTrg[0].AsObject();
                                                guid = pageMatchesInTrg[0]["id"].ToString();
                                            }
                                            if (targetPage == null)
                                            {
                                                targetPage = new JsonObject()
                                        {
                                            { "id",guid },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };
                                                pages.Add(targetPage);
                                            }

                                            targetPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());
                                            elements.Add(namedLayoutObject);
                                        }
                                        else
                                        {
                                            JsonNode srcChildsJson = JsonObject.Parse(srcChilds);
                                            var srcChild = srcChildsJson["data"]["attributes"]["entities"].AsArray().Where(x => x["entityName"].ToString() == field.Name).ToList();
                                            if (srcChild.Count > 0)
                                            {
                                                JsonObject newPage = null;
                                                if (pageMatchesInTrg.Count == 0)
                                                {
                                                    //create a new page with the same name
                                                    newPage = new JsonObject()
                                        {
                                            { "id",pageid },// Guid.NewGuid().ToString() },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };

                                                    //add the new page to the pages array
                                                    pages.Add(newPage);

                                                }
                                                else
                                                {
                                                    newPage = pageMatchesInTrg[0].AsObject();
                                                }
                                                //add the field to the new page
                                                newPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());
                                                //remove the field from the last page                                           
                                                elements.Add(namedLayoutObject);
                                            }
                                        }
                                    }
                                    else if (pageMatchesInTrg == null)
                                    {
                                        var plist = pages.Select(x => x!.AsObject()).ToList();
                                        int index = plist.Count - 1;
                                        if (plist[index]["name"].ToString() == "Legacy Files")
                                        {
                                            index = index - 1;
                                        }
                                        JsonObject? targetPage = plist[index];

                                        //get id of the next page on source and use it as the page guid for mapping later
                                        string guid = pageid;// Guid.NewGuid().ToString();
                                        if (pageMatchesInTrg != null && pageMatchesInTrg.Count > 0)
                                        {
                                            targetPage = pageMatchesInTrg[0].AsObject();
                                            guid = pageMatchesInTrg[0]["id"].ToString();
                                        }
                                        if (targetPage == null)
                                        {
                                            targetPage = new JsonObject()
                                        {
                                            { "id",guid },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };
                                            pages.Add(targetPage);
                                        }

                                        targetPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());
                                        elements.Add(namedLayoutObject);
                                    }
                                    else
                                    {

                                        JsonObject? targetPage = pages.Select(x => x!.AsObject()).ToList().Find(p => string.Compare(p["name"]!.ToString(), targetPageName, true) == 0);

                                        //get id of the next page on source and use it as the page guid for mapping later
                                        string guid = pageid;// Guid.NewGuid().ToString();
                                        if (pageMatchesInTrg != null && pageMatchesInTrg.Count > 0)
                                        {
                                            targetPage = pageMatchesInTrg[0].AsObject();
                                            guid = pageMatchesInTrg[0]["id"].ToString();
                                        }
                                        if (targetPage == null)
                                        {
                                            targetPage = new JsonObject()
                                        {
                                            { "id",guid },
                                            { "name", targetPageName },
                                            { "elements", new JsonArray() }
                                        };
                                            pages.Add(targetPage);
                                        }

                                        targetPage["elements"]!.AsArray().Add(fieldLayout["id"]!.ToString());
                                        elements.Add(namedLayoutObject);
                                    }

                                }
                                else
                                    elements.Remove(namedLayoutObject);


                                hostingExperiment.TargetTenantAttributes.Add("newLayout", updatedLayout.ToJsonString());

                                var patchExperimentLayout = await SignalsCommonHttpMethods.UpdateExperimentLayout(client: signalsHttpClient!,
                                                                                                                  resilientPolicies: signalsResilientPolicies,
                                                                                                                  tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                  bearerToken: TargetTenantBearerToken!,
                                                                                                                  hostingExperiment,
                                                                                                                  cancellationToken: SignalsCancellationToken);
                                if (patchExperimentLayout.Outcome == OutcomeType.Successful)
                                    hostingExperiment.TargetTenantAttributes = JsonNode.Parse(await patchExperimentLayout.Result.Content.ReadAsStringAsync())!.AsObject();
                            }
                        }
                    }
                }

                if (layoutOperation == LayoutOperations.ClearLayout)
                {
                    if (entity is SNBExperiment experiment)
                    {
                        JsonObject sourceTenantLayout = JsonNode.Parse(experiment.SourceTenantAttributes!["layout"]!.ToString())!.AsObject();
                        JsonArray sourceTenantPages = sourceTenantLayout!["pages"]!.AsArray();

                        JsonObject targetTenantLayout = JsonNode.Parse(experiment.TargetTenantAttributes!["layout"]!.ToString())!.AsObject();
                        JsonArray targetTenantPages = targetTenantLayout!["pages"]!.AsArray();
                        JsonArray targetTenantElements = targetTenantLayout!["elements"]!.AsArray();

                        int targetPagesCount = targetTenantPages.Count;

                        for (int currentPageIndex = targetPagesCount - 1; currentPageIndex > 0; currentPageIndex--)
                            targetTenantPages.RemoveAt(currentPageIndex);

                        // Make sure the only page left has the same name as the first page in source experiment.
                        targetTenantPages[0]!.AsObject()["name"] = sourceTenantPages[0]!.AsObject()["name"]!.ToString();

                        experiment.TargetTenantAttributes.Add("newLayout", targetTenantLayout.ToJsonString());

                        var patchExperimentLayout = await SignalsCommonHttpMethods.UpdateExperimentLayout(client: signalsHttpClient!,
                                                                                                          resilientPolicies: signalsResilientPolicies,
                                                                                                          tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                          bearerToken: TargetTenantBearerToken!,
                                                                                                          experiment,
                                                                                                          cancellationToken: SignalsCancellationToken);
                        if (patchExperimentLayout.Outcome == OutcomeType.Successful)
                            experiment.TargetTenantAttributes = JsonNode.Parse(await patchExperimentLayout.Result.Content.ReadAsStringAsync())!.AsObject();
                    }
                }
            }
        }
        public async Task<string> UploadFieldContents(string? fieldType, string? fieldName, string? contentsLocation, string? contentType, string entityName, string pageid, string childindex, bool skipLinks)
        {
            if (!string.IsNullOrEmpty(fieldType) && !string.IsNullOrEmpty(fieldName) && !string.IsNullOrEmpty(contentsLocation))
            {
                string mediaTypeFile = fieldType switch
                {
                    SignalsFieldTypes.Text => "text/html",
                    SignalsFieldTypes.ViewOnly => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    SignalsFieldTypes.Pdf => "application/pdf",
                    SignalsFieldTypes.Csv => "text/csv",
                    SignalsFieldTypes.Presentation => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    SignalsFieldTypes.ImageResource => "image/jpeg",
                    SignalsFieldTypes.Excel => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    SignalsFieldTypes.ChemicalDrawing => "application/vnd.chemdraw+xml",
                    SignalsFieldTypes.Spotfire => "application/vnd.spotfire.dxp",
                    SignalsFieldTypes.UploadedResource => "application/octet-stream",
                    _ => "*/*",
                };

                if (contentType != "")
                {
                    mediaTypeFile = contentType;
                }

                //modify the link inside text objects if any
                if (mediaTypeFile.startswith("text/plain") || mediaTypeFile.startswith("text/htm"))
                {
                    string temppath = System.IO.Path.GetTempPath() + System.IO.Path.GetFileName(contentsLocation);

                    string text = "";
                    using (var stream = new StreamReader(contentsLocation))
                    {
                        text = stream.ReadToEnd();
                    }
                    if (text.Contains(SourceTenantBaseAddress))
                    {
                        if (!skipLinks)
                        {
                            string pattern = @"href\s*=\s*""([^""]+)""";
                            MatchCollection matches = Regex.Matches(text, pattern, RegexOptions.Multiline);
                            //Match match = Regex.Match(text, pattern);
                            foreach (Match match in matches)
                            {
                                if (match.Success)
                                {

                                    string linkUrl = match.Value.replace("href=\"", "").TrimEnd('"');
                                    if (linkUrl.Contains("focus"))
                                    {
                                        int index = linkUrl.IndexOf("focus=");
                                        if (index != -1)
                                        {
                                            string objectid = linkUrl.Substring(index + "focus=".Length);
                                            int startIndex = linkUrl.IndexOf("entity/");
                                            int endIndex = linkUrl.IndexOf("?focus", startIndex);
                                            if (startIndex != -1 && endIndex != -1)
                                            {
                                                string expId = linkUrl.Substring(startIndex + "entity.".Length, endIndex - (startIndex + "entity.".Length));
                                                string linkJson = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/entities/" + expId, SourceTenantBearerToken);
                                                if (linkJson.Contains("NotFound"))
                                                {
                                                    continue;
                                                }
                                                JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                                string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();
                                                //check if it is a page
                                                bool asciiChar = false;
                                                if (!objectid.Contains(":") && objectid.Contains("%3A"))
                                                {
                                                    asciiChar = true;
                                                    objectid = objectid.replace("%3A", ":");
                                                }
                                                if (objectid.Contains(":") && !objectid.Contains("experiment"))
                                                {
                                                    string srcChildsStr = await GetEntityChildren(SourceTenantBaseAddress, SourceTenantBearerToken, linkEntityName, expId);
                                                    JsonNode srcChilds = JsonObject.Parse(srcChildsStr);
                                                    string objSrcName = "";
                                                    foreach (JsonObject obj in srcChilds.AsArray())
                                                    {
                                                        if (obj["eid"].ToString() == objectid)
                                                        {
                                                            //get the child name from the source
                                                            objSrcName = obj["name"].ToString();
                                                            break;
                                                        }
                                                    }
                                                    //get experiment at target
                                                    string trgEId = await GetEntityByNameAsync(linkEntityName, entityName);
                                                    string trgLinkChildsStr = await GetEntityChildren(TargetTenantBaseAddress, TargetTenantBearerToken, linkEntityName, trgEId);
                                                    JsonNode trgLinkChilds = JsonObject.Parse(trgLinkChildsStr);
                                                    foreach (JsonObject obj in trgLinkChilds.AsArray())
                                                    {
                                                        //get the child name from the target
                                                        if (obj["name"].ToString() == objSrcName)
                                                        {
                                                            //get the new link
                                                            string newLinkid = obj["eid"].ToString();
                                                            if (asciiChar)
                                                            {
                                                                newLinkid = newLinkid.replace(":", "%3A");
                                                            }
                                                            string newlinkstr = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + trgEId + "?focus=" + newLinkid; string newtextlink = text.Replace(linkUrl, newlinkstr);
                                                            newtextlink = text.Replace(linkUrl, newlinkstr);
                                                            File.WriteAllText(temppath, newtextlink);
                                                            contentsLocation = temppath;
                                                            break;
                                                        }
                                                    }
                                                }
                                                else
                                                {  //get experiment at target
                                                    string trgEId = await GetEntityByNameAsync(linkEntityName, entityName);
                                                    var srcLinkPages = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, expId);
                                                    JsonObject linkJsonPages = JsonNode.Parse(srcLinkPages)!.AsObject();
                                                    var listSrcPageFound = linkJsonPages["data"].AsArray().Where(x => x["id"].ToString() == objectid).ToList();
                                                    if (listSrcPageFound.Count > 0)
                                                    {
                                                        string pagename = listSrcPageFound[0]["attributes"]["name"].ToString();
                                                        var trgLinkPages = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, trgEId);
                                                        JsonObject linkJsonTrgPages = JsonNode.Parse(trgLinkPages)!.AsObject();
                                                        var listTrgPageFound = linkJsonTrgPages["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == pagename).ToList();
                                                        if (listTrgPageFound.Count > 0)
                                                        {
                                                            //get the new link
                                                            string newLinkId = listTrgPageFound[0]["id"].ToString();
                                                            string newLinkTrg = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + trgEId + "?focus=" + newLinkId;
                                                            string newtextlink = text.Replace(linkUrl, newLinkTrg);

                                                            File.WriteAllText(temppath, newtextlink);
                                                            contentsLocation = temppath;

                                                        }
                                                    }
                                                }

                                            }
                                        }
                                    }
                                    else if (linkUrl.Substring(linkUrl.LastIndexOf("/")).Contains("experiment:"))
                                    {
                                        string sourceEid = linkUrl.Substring(linkUrl.LastIndexOf("/")).TrimStart('/');
                                        string url = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + sourceEid;
                                        string linkJson = await FetchEntityAsync(url, SourceTenantBearerToken);
                                        JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                        string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();
                                        string targetNewLinkId = await SearchEntityByName(linkEntityName, entityName);
                                        string newLinkUrl = "";
                                        string urlTrg = TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetNewLinkId;
                                        string linkTrgJson = await FetchEntityAsync(urlTrg, TargetTenantBearerToken);
                                        JsonObject linkTrgJsonObj = JsonNode.Parse(linkTrgJson)!.AsObject();
                                        string linkTrgEntityNewLink = linkTrgJsonObj["links"]["self"].ToString();
                                        linkTrgEntityNewLink = linkTrgEntityNewLink.Replace("api/rest/v1.0/entities", "elements/entity");
                                        string newtext = text.Replace(linkUrl, linkTrgEntityNewLink);
                                        File.WriteAllText(temppath, newtext);
                                        contentsLocation = temppath;
                                    }
                                    else if (linkUrl.Contains("sharepoint") || !linkUrl.Contains("pesto.srpe3"))
                                    {
                                        File.AppendAllLines(@"C:\temp\signalsmigration\LinksNotFound.txt", new string[] { linkUrl });
                                    }
                                    else
                                    {
                                        string sourceEid = linkUrl.Substring(linkUrl.LastIndexOf("/")).TrimStart('/');
                                        string url = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + sourceEid;
                                        string linkJson = await FetchEntityAsync(url, SourceTenantBearerToken);
                                        JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                        if (linkJsonObj.ToString().Contains("NotFound"))
                                        {
                                            File.AppendAllLines(@"C:\temp\signalsmigration\LinksNotFound.txt", new string[] { linkUrl });
                                        }
                                        else
                                        {
                                            string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();

                                            string parentSourceEid = linkJsonObj["included"][0]["id"].ToString();
                                            if (!parentSourceEid.startswith("experiment:"))
                                            {
                                                if (linkJsonObj["included"][1]["id"].ToString().startswith("experiment:"))
                                                {
                                                    parentSourceEid = linkJsonObj["included"][1]["id"].ToString();
                                                }
                                                else
                                                {
                                                    parentSourceEid = linkJsonObj["included"][2]["id"].ToString();
                                                }

                                            }
                                            string urlParent = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + parentSourceEid;
                                            string parentJson = await FetchEntityAsync(urlParent, SourceTenantBearerToken);
                                            JsonObject parentJsonObj = JsonNode.Parse(parentJson)!.AsObject();
                                            string parentEntityName = parentJsonObj["data"]["attributes"]["name"]!.ToString();
                                            string parentTargetId = await SearchEntityByName(parentEntityName, entityName);
                                            string urlParentTarget = TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + parentTargetId;// + "/children";
                                            string parentTargetJson = await FetchEntityAsync(urlParentTarget, TargetTenantBearerToken);
                                            JsonObject parentTargetJsonObj = JsonNode.Parse(parentTargetJson)!.AsObject();
                                            //var listMatchTargetObject = parentTargetJsonObj["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == linkEntityName).ToList();
                                            bool found = false;
                                            foreach (var obj in parentTargetJsonObj["included"].AsArray())
                                            {
                                                if (obj["attributes"]?["name"]?.ToString() == linkEntityName)
                                                {
                                                    string targetNewLinkId = obj["id"].ToString();
                                                    string newLinkUrl = linkUrl.replace(sourceEid, targetNewLinkId);
                                                    newLinkUrl = newLinkUrl.Replace("api/rest/v1.0/entities", "elements/entity");
                                                    string newtext = text.Replace(linkUrl, newLinkUrl);
                                                    File.WriteAllText(temppath, newtext);
                                                    contentsLocation = temppath;
                                                    found = true;
                                                    break;
                                                }

                                            }
                                            if (!found)
                                            {
                                                Log.Error("The link " + linkUrl + " from content text object " + fieldName + " does not exist in the target tenant.");
                                                throw new InvalidOperationException("The link " + linkUrl + " from content text object " + fieldName + " does not exist in the target tenant.");
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                bool rename = false;
                string fname = entityName;
                if (entityName.Contains("#") || entityName.Contains("/"))
                {
                    fname = entityName.Replace("#", "").Replace("/", "");
                    rename = true;
                }

                var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress! + "/api/rest/v1.0/entities/" + fieldName + "/children/" + fname + "?pageId=" + pageid + "&pageOffset=" + childindex + "&force=true", contentsLocation, TargetTenantBearerToken!, mediaTypeFile);
                if (uploadFileToTenant.Contains("Error"))
                {
                    uploadFileToTenant = await SignalsCommonHttpMethods.UploadFile(TargetTenantBaseAddress! + "/api/rest/v1.0/entities/" + fieldName + "/children/" + fname + "?pageId=" + pageid + "&pageOffset=" + childindex + "&force=true", contentsLocation, TargetTenantBearerToken!, mediaTypeFile);

                }
                //string sssss = await uploadFileToTenant1.Result.Content.ReadAsStringAsync(); }
                if (rename)
                {
                    Dictionary<string, string> dctHeaders11 = new()
{
    { "content-type", "application/vnd.api+json" }
                    };
                    string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + entityName + "\"       }     }       ] }";
                    string results = ServiceCalls.ServiceCalls.PatchProp(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + uploadFileToTenant + "/properties?force=true", dctHeaders11, jsoninput, null, TargetTenantBearerToken);
                }
                //(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + entity.TargetTenantUniqueIdentifier + "/children/" + currentField.Name + "?pageId=" + trgpageid + "&pageOffset=" + newChildIndex + "&force=true", localContentsFilePath, TargetTenantBearerToken, contentType);
                //var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFile(client: signalsHttpClient!,
                //                                                                   resilientPolicies: signalsResilientPolicies,
                //                                                                   tenantBaseAddress: TargetTenantBaseAddress!,
                //                                                                   bearerToken: TargetTenantBearerToken!,
                //                                                                   fileName: fieldName!,
                //                                                                   mediaType: mediaTypeFile,
                //                                                                   filePath: contentsLocation,
                //                                                                   cancellationToken: SignalsCancellationToken);
                return uploadFileToTenant;
                //if (uploadFileToTenant.Outcome == OutcomeType.Successful)
                //    return JsonNode.Parse(await uploadFileToTenant.Result.Content.ReadAsStringAsync())!.AsObject()["uuid"]!.ToString();
                //else
                //{
                //    string errrr = await uploadFileToTenant.Result.Content.ReadAsStringAsync();
                //    throw new InvalidOperationException(await ParseErrorMessage("An error occurred while uploading content to target tenant", uploadFileToTenant));
                //}
            }
            else
                return string.Empty;
        }

        private async Task<string> UploadFieldContentsChildren(string? fieldType, string? fieldName, string? contentsLocation, string? contentType, string entityName, bool skipLinks)
        {
            if (!string.IsNullOrEmpty(fieldType) && !string.IsNullOrEmpty(fieldName) && !string.IsNullOrEmpty(contentsLocation))
            {
                string mediaTypeFile = fieldType switch
                {
                    SignalsFieldTypes.Text => "text/html",
                    SignalsFieldTypes.ViewOnly => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    SignalsFieldTypes.Pdf => "application/pdf",
                    SignalsFieldTypes.Csv => "text/csv",
                    SignalsFieldTypes.Presentation => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    SignalsFieldTypes.ImageResource => "image/jpeg",
                    SignalsFieldTypes.Excel => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    SignalsFieldTypes.ChemicalDrawing => "application/vnd.chemdraw+xml",
                    SignalsFieldTypes.Spotfire => "application/vnd.spotfire.dxp",
                    SignalsFieldTypes.UploadedResource => "application/octet-stream",
                    _ => "*/*",
                };

                if (contentType != "")
                {
                    mediaTypeFile = contentType;
                }

                //modify the link inside text objects if any
                if (mediaTypeFile.startswith("text/plain") || mediaTypeFile.startswith("text/htm"))
                {
                    string temppath = System.IO.Path.GetTempPath() + System.IO.Path.GetFileName(contentsLocation);

                    string text = "";
                    using (var stream = new StreamReader(contentsLocation))
                    {
                        text = stream.ReadToEnd();
                    }
                    if (text.Contains(SourceTenantBaseAddress))
                    {
                        if (!skipLinks)
                        {
                            string pattern = @"href\s*=\s*""([^""]+)""";
                            MatchCollection matches = Regex.Matches(text, pattern, RegexOptions.Multiline);
                            //Match match = Regex.Match(text, pattern);
                            foreach (Match match in matches)
                            {
                                if (match.Success)
                                {

                                    string linkUrl = match.Value.replace("href=\"", "").TrimEnd('"');
                                    if (linkUrl.Contains("focus"))
                                    {
                                        int index = linkUrl.IndexOf("focus=");
                                        if (index != -1)
                                        {
                                            string objectid = linkUrl.Substring(index + "focus=".Length);
                                            int startIndex = linkUrl.IndexOf("entity/");
                                            int endIndex = linkUrl.IndexOf("?focus", startIndex);
                                            if (startIndex != -1 && endIndex != -1)
                                            {
                                                string expId = linkUrl.Substring(startIndex + "entity.".Length, endIndex - (startIndex + "entity.".Length));
                                                string linkJson = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/entities/" + expId, SourceTenantBearerToken);
                                                if (linkJson.Contains("NotFound"))
                                                {
                                                    continue;
                                                }
                                                JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                                string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();
                                                //check if it is a page
                                                bool asciiChar = false;
                                                if (!objectid.Contains(":") && objectid.Contains("%3A"))
                                                {
                                                    asciiChar = true;
                                                    objectid = objectid.replace("%3A", ":");
                                                }
                                                if (objectid.Contains(":") && !objectid.Contains("experiment"))
                                                {
                                                    string srcChildsStr = await GetEntityChildren(SourceTenantBaseAddress, SourceTenantBearerToken, linkEntityName, expId);
                                                    JsonNode srcChilds = JsonObject.Parse(srcChildsStr);
                                                    string objSrcName = "";
                                                    foreach (JsonObject obj in srcChilds.AsArray())
                                                    {
                                                        if (obj["eid"].ToString() == objectid)
                                                        {
                                                            //get the child name from the source
                                                            objSrcName = obj["name"].ToString();
                                                            break;
                                                        }
                                                    }
                                                    //get experiment at target
                                                    string trgEId = await GetEntityByNameAsync(linkEntityName, entityName);
                                                    string trgLinkChildsStr = await GetEntityChildren(TargetTenantBaseAddress, TargetTenantBearerToken, linkEntityName, trgEId);
                                                    JsonNode trgLinkChilds = JsonObject.Parse(trgLinkChildsStr);
                                                    foreach (JsonObject obj in trgLinkChilds.AsArray())
                                                    {
                                                        //get the child name from the target
                                                        if (obj["name"].ToString() == objSrcName)
                                                        {
                                                            //get the new link
                                                            string newLinkid = obj["eid"].ToString();
                                                            if (asciiChar)
                                                            {
                                                                newLinkid = newLinkid.replace(":", "%3A");
                                                            }
                                                            string newlinkstr = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + trgEId + "?focus=" + newLinkid; string newtextlink = text.Replace(linkUrl, newlinkstr);
                                                            newtextlink = text.Replace(linkUrl, newlinkstr);
                                                            File.WriteAllText(temppath, newtextlink);
                                                            contentsLocation = temppath;
                                                            break;
                                                        }
                                                    }
                                                }
                                                else
                                                {  //get experiment at target
                                                    string trgEId = await GetEntityByNameAsync(linkEntityName, entityName);
                                                    var srcLinkPages = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, expId);
                                                    JsonObject linkJsonPages = JsonNode.Parse(srcLinkPages)!.AsObject();
                                                    var listSrcPageFound = linkJsonPages["data"].AsArray().Where(x => x["id"].ToString() == objectid).ToList();
                                                    if (listSrcPageFound.Count > 0)
                                                    {
                                                        string pagename = listSrcPageFound[0]["attributes"]["name"].ToString();
                                                        var trgLinkPages = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, trgEId);
                                                        JsonObject linkJsonTrgPages = JsonNode.Parse(trgLinkPages)!.AsObject();
                                                        var listTrgPageFound = linkJsonTrgPages["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == pagename).ToList();
                                                        if (listTrgPageFound.Count > 0)
                                                        {
                                                            //get the new link
                                                            string newLinkId = listTrgPageFound[0]["id"].ToString();
                                                            string newLinkTrg = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + trgEId + "?focus=" + newLinkId;
                                                            string newtextlink = text.Replace(linkUrl, newLinkTrg);

                                                            File.WriteAllText(temppath, newtextlink);
                                                            contentsLocation = temppath;

                                                        }
                                                    }
                                                }

                                            }
                                        }
                                    }
                                    else if (linkUrl.Substring(linkUrl.LastIndexOf("/")).Contains("experiment:"))
                                    {
                                        string sourceEid = linkUrl.Substring(linkUrl.LastIndexOf("/")).TrimStart('/');
                                        string url = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + sourceEid;
                                        string linkJson = await FetchEntityAsync(url, SourceTenantBearerToken);
                                        JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                        string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();
                                        string targetNewLinkId = await SearchEntityByName(linkEntityName, entityName);
                                        string newLinkUrl = "";
                                        string urlTrg = TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetNewLinkId;
                                        string linkTrgJson = await FetchEntityAsync(urlTrg, TargetTenantBearerToken);
                                        JsonObject linkTrgJsonObj = JsonNode.Parse(linkTrgJson)!.AsObject();
                                        string linkTrgEntityNewLink = linkTrgJsonObj["links"]["self"].ToString();
                                        linkTrgEntityNewLink = linkTrgEntityNewLink.Replace("api/rest/v1.0/entities", "elements/entity");
                                        string newtext = text.Replace(linkUrl, linkTrgEntityNewLink);
                                        File.WriteAllText(temppath, newtext);
                                        contentsLocation = temppath;
                                    }
                                    else if (linkUrl.Contains("sharepoint") || !linkUrl.Contains("pesto.srpe3"))
                                    {
                                        File.AppendAllLines(@"C:\temp\signalsmigration\LinksNotFound.txt", new string[] { linkUrl });
                                    }
                                    else
                                    {
                                        string sourceEid = linkUrl.Substring(linkUrl.LastIndexOf("/")).TrimStart('/');
                                        string url = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + sourceEid;
                                        string linkJson = await FetchEntityAsync(url, SourceTenantBearerToken);
                                        JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                        if (linkJsonObj.ToString().Contains("NotFound"))
                                        {
                                            File.AppendAllLines(@"C:\temp\signalsmigration\LinksNotFound.txt", new string[] { linkUrl });
                                        }
                                        else
                                        {
                                            string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();

                                            string parentSourceEid = linkJsonObj["included"][0]["id"].ToString();
                                            if (!parentSourceEid.startswith("experiment:"))
                                            {
                                                if (linkJsonObj["included"][1]["id"].ToString().startswith("experiment:"))
                                                {
                                                    parentSourceEid = linkJsonObj["included"][1]["id"].ToString();
                                                }
                                                else
                                                {
                                                    parentSourceEid = linkJsonObj["included"][2]["id"].ToString();
                                                }

                                            }
                                            string urlParent = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + parentSourceEid;
                                            string parentJson = await FetchEntityAsync(urlParent, SourceTenantBearerToken);
                                            JsonObject parentJsonObj = JsonNode.Parse(parentJson)!.AsObject();
                                            string parentEntityName = parentJsonObj["data"]["attributes"]["name"]!.ToString();
                                            string parentTargetId = await SearchEntityByName(parentEntityName, entityName);
                                            string urlParentTarget = TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + parentTargetId;// + "/children";
                                            string parentTargetJson = await FetchEntityAsync(urlParentTarget, TargetTenantBearerToken);
                                            JsonObject parentTargetJsonObj = JsonNode.Parse(parentTargetJson)!.AsObject();
                                            //var listMatchTargetObject = parentTargetJsonObj["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == linkEntityName).ToList();
                                            bool found = false;
                                            foreach (var obj in parentTargetJsonObj["included"].AsArray())
                                            {
                                                if (obj["attributes"]?["name"]?.ToString() == linkEntityName)
                                                {
                                                    string targetNewLinkId = obj["id"].ToString();
                                                    string newLinkUrl = linkUrl.replace(sourceEid, targetNewLinkId);
                                                    newLinkUrl = newLinkUrl.Replace("api/rest/v1.0/entities", "elements/entity");
                                                    string newtext = text.Replace(linkUrl, newLinkUrl);
                                                    File.WriteAllText(temppath, newtext);
                                                    contentsLocation = temppath;
                                                    found = true;
                                                    break;
                                                }

                                            }
                                            if (!found)
                                            {
                                                Log.Error("The link " + linkUrl + " from content text object " + fieldName + " does not exist in the target tenant.");
                                                throw new InvalidOperationException("The link " + linkUrl + " from content text object " + fieldName + " does not exist in the target tenant.");
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                //var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFile(client: signalsHttpClient!,
                //                                                                   resilientPolicies: signalsResilientPolicies,
                //                                                                   tenantBaseAddress: TargetTenantBaseAddress!,
                //                                                                   bearerToken: TargetTenantBearerToken!,
                //                                                                   fileName: fieldName!,
                //                                                                   mediaType: mediaTypeFile,
                //                                                                   filePath: contentsLocation,
                //                                                                   cancellationToken: SignalsCancellationToken);
                var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFileChildren(client: signalsHttpClient!,
                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                   tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                   bearerToken: TargetTenantBearerToken!,
                                                                                   expeid: fieldName!,
                                                                                   fileName: entityName!,
                                                                                   mediaType: mediaTypeFile,
                                                                                   filePath: contentsLocation,
                                                                                   cancellationToken: SignalsCancellationToken);
                if (uploadFileToTenant.Outcome == OutcomeType.Successful)
                    return JsonNode.Parse(await uploadFileToTenant.Result.Content.ReadAsStringAsync())!.AsObject()["data"]["id"]!.ToString(); //JsonNode.Parse(await uploadFileToTenant.Result.Content.ReadAsStringAsync())!.AsObject()["uuid"]!.ToString();
                else
                {
                    string errrr = await uploadFileToTenant.Result.Content.ReadAsStringAsync();
                    throw new InvalidOperationException(await ParseErrorMessage("An error occurred while uploading content to target tenant", uploadFileToTenant));
                }
            }
            else
                return string.Empty;
        }
        private async Task<string> UploadFieldContentsApiKey(string? fieldType, string? fieldName, string? contentsLocation, string? contentType, string entityName, string apikey)
        {
            if (!string.IsNullOrEmpty(fieldType) && !string.IsNullOrEmpty(fieldName) && !string.IsNullOrEmpty(contentsLocation))
            {
                string mediaTypeFile = fieldType switch
                {
                    SignalsFieldTypes.Text => "text/html",
                    SignalsFieldTypes.ViewOnly => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    SignalsFieldTypes.Pdf => "application/pdf",
                    SignalsFieldTypes.Csv => "text/csv",
                    SignalsFieldTypes.Presentation => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    SignalsFieldTypes.ImageResource => "image/jpeg",
                    SignalsFieldTypes.Excel => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    SignalsFieldTypes.ChemicalDrawing => "application/vnd.chemdraw+xml",
                    SignalsFieldTypes.Spotfire => "application/vnd.spotfire.dxp",
                    SignalsFieldTypes.UploadedResource => "application/octet-stream",
                    _ => "*/*",
                };

                if (contentType != "")
                {
                    mediaTypeFile = contentType;
                }

                //modify the link inside text objects if any
                if (mediaTypeFile.startswith("text/plain") || mediaTypeFile.startswith("text/htm"))
                {
                    string temppath = System.IO.Path.GetTempPath() + System.IO.Path.GetFileName(contentsLocation);

                    string text = "";
                    using (var stream = new StreamReader(contentsLocation))
                    {
                        text = stream.ReadToEnd();
                    }
                    if (text.Contains(SourceTenantBaseAddress))
                    {

                        string pattern = @"href\s*=\s*""([^""]+)""";
                        MatchCollection matches = Regex.Matches(text, pattern, RegexOptions.Multiline);
                        //Match match = Regex.Match(text, pattern);
                        foreach (Match match in matches)
                        {
                            if (match.Success)
                            {

                                string linkUrl = match.Value.replace("href=\"", "").TrimEnd('"');
                                if (linkUrl.Contains("focus"))
                                {
                                    int index = linkUrl.IndexOf("focus=");
                                    if (index != -1)
                                    {
                                        string objectid = linkUrl.Substring(index + "focus=".Length);
                                        int startIndex = linkUrl.IndexOf("entity/");
                                        int endIndex = linkUrl.IndexOf("?focus", startIndex);
                                        if (startIndex != -1 && endIndex != -1)
                                        {
                                            string expId = linkUrl.Substring(startIndex + "entity.".Length, endIndex - (startIndex + "entity.".Length));
                                            string linkJson = await FetchEntityAsync(SourceTenantBaseAddress.TrimEnd('/') + "/api/rest/v1.0/entities/" + expId, SourceTenantBearerToken);
                                            JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                            string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();
                                            //check if it is a page
                                            bool asciiChar = false;
                                            if (!objectid.Contains(":") && objectid.Contains("%3A"))
                                            {
                                                asciiChar = true;
                                                objectid = objectid.replace("%3A", ":");
                                            }
                                            if (objectid.Contains(":") && !objectid.Contains("experiment"))
                                            {
                                                string srcChildsStr = await GetEntityChildren(SourceTenantBaseAddress, SourceTenantBearerToken, linkEntityName, expId);
                                                JsonNode srcChilds = JsonObject.Parse(srcChildsStr);
                                                string objSrcName = "";
                                                foreach (JsonObject obj in srcChilds.AsArray())
                                                {
                                                    if (obj["eid"].ToString() == objectid)
                                                    {
                                                        //get the child name from the source
                                                        objSrcName = obj["name"].ToString();
                                                        break;
                                                    }
                                                }
                                                //get experiment at target
                                                string trgEId = await GetEntityByNameAsync(linkEntityName, entityName);
                                                string trgLinkChildsStr = await GetEntityChildren(TargetTenantBaseAddress, TargetTenantBearerToken, linkEntityName, trgEId);
                                                JsonNode trgLinkChilds = JsonObject.Parse(trgLinkChildsStr);
                                                foreach (JsonObject obj in trgLinkChilds.AsArray())
                                                {
                                                    //get the child name from the target
                                                    if (obj["name"].ToString() == objSrcName)
                                                    {
                                                        //get the new link
                                                        string newLinkid = obj["eid"].ToString();
                                                        if (asciiChar)
                                                        {
                                                            newLinkid = newLinkid.replace(":", "%3A");
                                                        }
                                                        string newlinkstr = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + trgEId + "?focus=" + newLinkid; string newtextlink = text.Replace(linkUrl, newlinkstr);
                                                        newtextlink = text.Replace(linkUrl, newlinkstr);
                                                        File.WriteAllText(temppath, newtextlink);
                                                        contentsLocation = temppath;
                                                        break;
                                                    }
                                                }
                                            }
                                            else
                                            {  //get experiment at target
                                                string trgEId = await GetEntityByNameAsync(linkEntityName, entityName);
                                                var srcLinkPages = await GetPageAsync(SourceTenantBaseAddress, SourceTenantBearerToken, expId);
                                                JsonObject linkJsonPages = JsonNode.Parse(srcLinkPages)!.AsObject();
                                                var listSrcPageFound = linkJsonPages["data"].AsArray().Where(x => x["id"].ToString() == objectid).ToList();
                                                if (listSrcPageFound.Count > 0)
                                                {
                                                    string pagename = listSrcPageFound[0]["attributes"]["name"].ToString();
                                                    var trgLinkPages = await GetPageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, trgEId);
                                                    JsonObject linkJsonTrgPages = JsonNode.Parse(trgLinkPages)!.AsObject();
                                                    var listTrgPageFound = linkJsonTrgPages["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == pagename).ToList();
                                                    if (listTrgPageFound.Count > 0)
                                                    {
                                                        //get the new link
                                                        string newLinkId = listTrgPageFound[0]["id"].ToString();
                                                        string newLinkTrg = TargetTenantBaseAddress.TrimEnd('/') + "/elements/entity/" + trgEId + "?focus=" + newLinkId;
                                                        string newtextlink = text.Replace(linkUrl, newLinkTrg);

                                                        File.WriteAllText(temppath, newtextlink);
                                                        contentsLocation = temppath;

                                                    }
                                                }
                                            }

                                        }
                                    }
                                }
                                else if (linkUrl.Substring(linkUrl.LastIndexOf("/")).Contains("experiment:"))
                                {
                                    string sourceEid = linkUrl.Substring(linkUrl.LastIndexOf("/")).TrimStart('/');
                                    string url = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + sourceEid;
                                    string linkJson = await FetchEntityAsync(url, SourceTenantBearerToken);
                                    JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                    string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();
                                    string targetNewLinkId = await SearchEntityByName(linkEntityName, entityName);
                                    string newLinkUrl = "";
                                    string urlTrg = TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetNewLinkId;
                                    string linkTrgJson = await FetchEntityAsync(urlTrg, TargetTenantBearerToken);
                                    JsonObject linkTrgJsonObj = JsonNode.Parse(linkTrgJson)!.AsObject();
                                    string linkTrgEntityNewLink = linkTrgJsonObj["links"]["self"].ToString();
                                    linkTrgEntityNewLink = linkTrgEntityNewLink.Replace("api/rest/v1.0/entities", "elements/entity");
                                    string newtext = text.Replace(linkUrl, linkTrgEntityNewLink);
                                    File.WriteAllText(temppath, newtext);
                                    contentsLocation = temppath;
                                }
                                else
                                {
                                    string sourceEid = linkUrl.Substring(linkUrl.LastIndexOf("/")).TrimStart('/');
                                    string url = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + sourceEid;
                                    string linkJson = await FetchEntityAsync(url, SourceTenantBearerToken);
                                    JsonObject linkJsonObj = JsonNode.Parse(linkJson)!.AsObject();
                                    string linkEntityName = linkJsonObj["data"]["attributes"]["name"]!.ToString();

                                    string parentSourceEid = linkJsonObj["included"][0]["id"].ToString();
                                    if (!parentSourceEid.startswith("experiment:"))
                                    {
                                        if (linkJsonObj["included"][1]["id"].ToString().startswith("experiment:"))
                                        {
                                            parentSourceEid = linkJsonObj["included"][1]["id"].ToString();
                                        }
                                        else
                                        {
                                            parentSourceEid = linkJsonObj["included"][2]["id"].ToString();
                                        }

                                    }
                                    string urlParent = SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + parentSourceEid;
                                    string parentJson = await FetchEntityAsync(urlParent, SourceTenantBearerToken);
                                    JsonObject parentJsonObj = JsonNode.Parse(parentJson)!.AsObject();
                                    string parentEntityName = parentJsonObj["data"]["attributes"]["name"]!.ToString();
                                    string parentTargetId = await SearchEntityByName(parentEntityName, entityName);
                                    string urlParentTarget = TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + parentTargetId;// + "/children";
                                    string parentTargetJson = await FetchEntityAsync(urlParentTarget, TargetTenantBearerToken);
                                    JsonObject parentTargetJsonObj = JsonNode.Parse(parentTargetJson)!.AsObject();
                                    //var listMatchTargetObject = parentTargetJsonObj["data"].AsArray().Where(x => x["attributes"]["name"].ToString() == linkEntityName).ToList();
                                    bool found = false;
                                    foreach (var obj in parentTargetJsonObj["included"].AsArray())
                                    {
                                        if (obj["attributes"]?["name"]?.ToString() == linkEntityName)
                                        {
                                            string targetNewLinkId = obj["id"].ToString();
                                            string newLinkUrl = linkUrl.replace(sourceEid, targetNewLinkId);
                                            newLinkUrl = newLinkUrl.Replace("api/rest/v1.0/entities", "elements/entity");
                                            string newtext = text.Replace(linkUrl, newLinkUrl);
                                            File.WriteAllText(temppath, newtext);
                                            contentsLocation = temppath;
                                            found = true;
                                            break;
                                        }

                                    }
                                    if (!found)
                                    {
                                        Log.Error("The link " + linkUrl + " from content text object " + fieldName + " does not exist in the target tenant.");
                                        throw new InvalidOperationException("The link " + linkUrl + " from content text object " + fieldName + " does not exist in the target tenant.");
                                    }
                                }
                            }
                        }
                    }
                }

                var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFileApiKey(client: signalsHttpClient!,
                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                   tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                   apikey: apikey!,
                                                                                   fileName: fieldName!,
                                                                                   mediaType: mediaTypeFile,
                                                                                   filePath: contentsLocation,
                                                                                   cancellationToken: SignalsCancellationToken);

                if (uploadFileToTenant.Outcome == OutcomeType.Successful)
                {
                    var content = await uploadFileToTenant.Result.Content.ReadAsStringAsync();
                    return JsonNode.Parse(content)!.AsObject()["data"]["id"]!.ToString(); //JsonNode.Parse(content)!.AsObject()["uuid"]!.ToString(); 
                }
                else
                    throw new InvalidOperationException(await ParseErrorMessage("An error occurred while uploading content to target tenant", uploadFileToTenant));
            }
            else
                return string.Empty;
        }

        private async Task ShareExperimentOrJournalWithUser(ISNBEntity? entity)
        {
            Dictionary<string, string> dctHeaders = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
            if (entity != null && entity is SNBExperiment experiment)
            {
                //new code
                string trgEid = "";
                string statetrg = "";
                try
                {


                    string name = entity.Name;
                    string id = entity.SourceTenantUniqueIdentifier;


                    //get target exp by name search
                    string query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$match\":{\"field\":\"name\",\"as\":\"text\",\"value\":\"" + name + "\",\"mode\":\"keyword\"}}]},\"options\":{\"sort\":{\"modifiedAt\":\"asc\"}}}";
                    //  query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"journal\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}}]},\"options\":{\"sort\":{\"modifiedAt\":\"asc\"}}}";
                    //  query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}}]},\"options\":{\"sort\":{\"modifiedAt\":\"asc\"}}}";
                    string dataTrg = SignalsCommonHttpMethods.PostContentToServiceQuery(TargetTenantBaseAddress + "/api/rest/v1.0/entities/search/" + "?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=modifiedAt&source=SN", dctHeaders, query, null, TargetTenantBearerToken);


                    if (dataTrg == null || dataTrg.Contains("The SSL connection could not be established, see inner exception"))
                    {
                        Thread.Sleep(3000);
                        dataTrg = SignalsCommonHttpMethods.PostContentToServiceQuery(TargetTenantBaseAddress + "/api/rest/v1.0/entities/search/" + "?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=modifiedAt&source=SN", dctHeaders, query, null, TargetTenantBearerToken);
                    }


                    JObject responseObjTrg = JObject.Parse(dataTrg);
                    int totalTrg = 0;

                    totalTrg = Int32.Parse(responseObjTrg["meta"]["total"].ToString());
                    if (totalTrg == 1)
                    {
                        string eid = responseObjTrg["data"][0]["id"].ToString();
                        trgEid = eid;
                        //statetrg = responseObjTrg["data"][0]["attributes"]["state"].ToString();
                        //if (statetrg == "closed")
                        //{
                        //    string res = await SignalsCommonHttpMethods.ReopenEntity(TargetTenantBaseAddress, TargetTenantBearerToken, eid);
                        //}
                        //string r = await ReopenEntity(destinationTenantUrl, destinationbearer, eid);
                        // string res = await DeleteEntity(destinationTenantUrl, eid, destinationbearer);
                    }
                    if (trgEid == "")
                    {
                        Console.WriteLine("No target exp found for " + name);

                    }
                    //get journal of the exp on source
                    var resp = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + id + "/ancestors", dctHeaders, SourceTenantBearerToken, "token");
                    if (resp == null || resp.Contains("The SSL connection could not be established, see inner exception"))
                    {
                        Thread.Sleep(3000);
                        resp = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + id + "/ancestors", dctHeaders, SourceTenantBearerToken, "token");
                    }
                    var respObj = JObject.Parse(resp);
                    string ownerid = ""; string createdByid = "";
                    string dataSrc = respObj["data"].ToString();
                    if (dataSrc == "[]")
                    {
                        //if (!usersNotOnStage.Contains(usermail))
                        //{ usersNotOnStage.Add(usermail); }
                        var respexpsrc = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + id, dctHeaders, SourceTenantBearerToken, "token");
                        var respObjexpsrc = JObject.Parse(respexpsrc);
                        ownerid = respObjexpsrc["data"]["relationships"]["owner"]["data"]["id"].ToString();
                        createdByid = respObjexpsrc["data"]["relationships"]["createdBy"]["data"]["id"].ToString();
                        respObj = respObjexpsrc;
                    }
                    else
                    {
                        ownerid = respObj["data"][0]["relationships"]["owner"]["data"]["id"].ToString();
                        createdByid = respObj["data"][0]["relationships"]["createdBy"]["data"]["id"].ToString();
                    }
                    var respUserOnSrc = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/users/" + ownerid, dctHeaders, SourceTenantBearerToken, "token");
                    if (respUserOnSrc == null || respUserOnSrc.Contains("The SSL connection could not be established, see inner exception"))
                    {
                        Thread.Sleep(3000);
                        respUserOnSrc = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/users/" + ownerid, dctHeaders, SourceTenantBearerToken, "token");
                    }
                    var respObjUserSrc = JObject.Parse(respUserOnSrc);
                    string usermail = respObjUserSrc["data"]["attributes"]["email"].ToString();
                    var respUserOnTrg = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users?q=" + usermail + "&enabled=true&page[offset]=0&page[limit]=20", dctHeaders, TargetTenantBearerToken, "token");
                    var respObjUserTrg = JObject.Parse(respUserOnTrg);
                    string data = respObjUserTrg["data"].ToString();
                    if (data == "[]")
                    {
                        //if (!usersNotOnStage.Contains(usermail))
                        //{ usersNotOnStage.Add(usermail); }

                    }
                    else
                    {
                        string userIdTrg = respObjUserTrg["data"][0]["id"].ToString();
                        string payloadowner = "{\"data\": {\"attributes\": {\"canWrite\": true,\"canRead\":true,\"hasFullControl\":true,\"user\": {\"userId\": \"" + userIdTrg + "\"  } }  }  } ";
                        string shareowneronTrg = SignalsCommonHttpMethods.PostContentToService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + trgEid + "/shares", new Dictionary<string, string>(), payloadowner, TargetTenantBearerToken);
                    }
                    if (ownerid != createdByid)
                    {
                        var respUserOnSrc2 = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/users/" + createdByid, dctHeaders, SourceTenantBearerToken, "token");
                        var respObjUserSrc2 = JObject.Parse(respUserOnSrc2);

                        string usermail2 = respObjUserSrc2["data"]["attributes"]["email"].ToString();
                        var respUserOnTrg2 = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users?q=" + usermail2 + "&enabled=true&page[offset]=0&page[limit]=20", dctHeaders, TargetTenantBearerToken, "token");
                        var respObjUserTrg2 = JObject.Parse(respUserOnTrg2);
                        string data2 = respObjUserTrg2["data"].ToString();
                        if (data2 == "[]")
                        {
                            //if (!usersNotOnStage.Contains(usermail2))
                            //{ usersNotOnStage.Add(usermail2); }

                        }
                        else
                        {
                            string userIdTrg2 = respObjUserTrg2["data"][0]["id"].ToString();
                            string payloadowner2 = "{\"data\": {\"attributes\": {\"canWrite\": true,\"canRead\":true,\"hasFullControl\":true,\"user\": {\"userId\": \"" + userIdTrg2 + "\"  } }  }  } ";
                            string shareowneronTrg2 = SignalsCommonHttpMethods.PostContentToService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + trgEid + "/shares", new Dictionary<string, string>(), payloadowner2, TargetTenantBearerToken);
                        }
                    }

                    //shares from exp source to target
                    var respshares = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + id + "/shares", dctHeaders, SourceTenantBearerToken, "token");
                    var respObjshares = JObject.Parse(respshares);
                    foreach (var node in respObjshares["data"])
                    {
                        if (node["relationships"]["user"] != null)
                        {
                            string shareid = node["relationships"]["user"]["data"]["id"].ToString();
                            string canRead = node["attributes"]["canRead"].ToString().ToLower();
                            var canWrite = node["attributes"]["canWrite"].ToString().ToLower();
                            var isAdmin = node["attributes"]["isAdmin"].ToString().ToLower();
                            var hasFullControl = node["attributes"]["hasFullControl"].ToString().ToLower();
                            //apply journal shares on trg exp child

                            var respUserOnSrc3 = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/users/" + shareid, dctHeaders, SourceTenantBearerToken, "token");
                            var respObjUserSrc3 = JObject.Parse(respUserOnSrc3);
                            string usermail3 = respObjUserSrc3["data"]["attributes"]["email"].ToString();
                            var respUserOnTrg3 = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users?q=" + usermail3 + "&enabled=true&page[offset]=0&page[limit]=20", dctHeaders, TargetTenantBearerToken, "token");
                            var respObjUserTrg3 = JObject.Parse(respUserOnTrg3);
                            string data3 = respObjUserTrg3["data"].ToString();
                            if (data3 == "[]")
                            {
                                //if (!usersNotOnStage.Contains(usermail3))
                                //{ usersNotOnStage.Add(usermail3); }
                                continue;
                            }
                            string userIdTrg3 = respObjUserTrg3["data"][0]["id"].ToString();
                            string payload = "{\"data\": {\"attributes\": {\"canWrite\": " + canWrite + ",\"canRead\":" + canRead + ",\"hasFullControl\":" + hasFullControl + ",\"user\": {\"userId\": \"" + userIdTrg3 + "\"  } }  }  } ";
                            string shareonTrg = SignalsCommonHttpMethods.PostContentToService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + trgEid + "/shares", new Dictionary<string, string>(), payload, TargetTenantBearerToken);
                        }
                        else if (node["relationships"]["group"] != null)
                        {
                            string shareid = node["relationships"]["group"]["data"]["id"].ToString();
                            string canRead = node["attributes"]["canRead"].ToString().ToLower();
                            var canWrite = node["attributes"]["canWrite"].ToString().ToLower();
                            var isAdmin = node["attributes"]["isAdmin"].ToString().ToLower();
                            var hasFullControl = node["attributes"]["hasFullControl"].ToString().ToLower();
                            //apply journal shares on trg exp child

                            var respUserOnSrc3 = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/groups/" + shareid, dctHeaders, SourceTenantBearerToken, "token");
                            var respObjUserSrc3 = JObject.Parse(respUserOnSrc3);
                            string usermail3 = respObjUserSrc3["data"]["attributes"]["name"].ToString();
                            var respUserOnTrg3 = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/groups?q=" + usermail3 + "&enabled=true&page[offset]=0&page[limit]=20", dctHeaders, TargetTenantBearerToken, "token");
                            var respObjUserTrg3 = JObject.Parse(respUserOnTrg3);
                            string data3 = respObjUserTrg3["data"].ToString();
                            if (data3 == "[]")
                            {
                                //if (!usersNotOnStage.Contains(usermail3))
                                //{ usersNotOnStage.Add(usermail3); }
                                continue;
                            }
                            string userIdTrg3 = respObjUserTrg3["data"][0]["id"].ToString();
                            string payload = "{\"data\": {\"attributes\": {\"canWrite\": " + canWrite + ",\"canRead\":" + canRead + ",\"hasFullControl\":" + hasFullControl + ",\"group\": {\"groupId\": \"" + userIdTrg3 + "\"  } }  }  } ";
                            string shareonTrg = SignalsCommonHttpMethods.PostContentToService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + trgEid + "/shares", new Dictionary<string, string>(), payload, TargetTenantBearerToken);
                        }
                    }




                    string type = "";
                    if (dataSrc == "[]")
                    {//close exp on target if it was closed before
                        //if (statetrg == "closed")
                        //{
                        //    string res = await SignalsCommonHttpMethods.CloseEntity(TargetTenantBaseAddress, TargetTenantBearerToken, trgEid);
                        //}
                        ////if (!processedExps.Contains(name))
                        ////{ processedExps.Add(name); }
                        //continue;
                    }
                    else
                    {
                        type = respObj["data"][0]["attributes"]["type"].ToString();

                    }
                    if (type == "journal")
                    {
                        string parentid = "";
                        if (dataSrc == "[]")
                        {
                            parentid = respObj["data"]["attributes"]["id"].ToString();
                        }
                        else
                        {
                            parentid = respObj["data"][0]["attributes"]["id"].ToString();

                        }

                        var respjrnlshares = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/entities/" + parentid + "/shares", dctHeaders, SourceTenantBearerToken, "token");
                        var respObjjrnlshares = JObject.Parse(respjrnlshares);
                        foreach (var node in respObjjrnlshares["data"])
                        {
                            string shareid = node["relationships"]["user"]["data"]["id"].ToString(); //node["id"].ToString();
                            string canRead = node["attributes"]["canRead"].ToString().ToLower();
                            var canWrite = node["attributes"]["canWrite"].ToString().ToLower();
                            var isAdmin = node["attributes"]["isAdmin"].ToString().ToLower();
                            var hasFullControl = node["attributes"]["hasFullControl"].ToString().ToLower();
                            //apply journal shares on trg exp child

                            var respUserOnSrc3 = SignalsCommonHttpMethods.GetContentFromService(SourceTenantBaseAddress + "/api/rest/v1.0/users/" + shareid, dctHeaders, SourceTenantBearerToken, "token");
                            var respObjUserSrc3 = JObject.Parse(respUserOnSrc3);
                            string usermail3 = respObjUserSrc3["data"]["attributes"]["email"].ToString();
                            var respUserOnTrg3 = SignalsCommonHttpMethods.GetContentFromService(TargetTenantBaseAddress + "/api/rest/v1.0/users?q=" + usermail3 + "&enabled=true&page[offset]=0&page[limit]=20", dctHeaders, TargetTenantBearerToken, "token");
                            var respObjUserTrg3 = JObject.Parse(respUserOnTrg3);
                            string data3 = respObjUserTrg3["data"].ToString();
                            if (data3 == "[]")
                            {
                                //if (!usersNotOnStage.Contains(usermail3))
                                //{ usersNotOnStage.Add(usermail3); }
                                continue;
                            }
                            string userIdTrg3 = respObjUserTrg3["data"][0]["id"].ToString();
                            string payload = "{\"data\": {\"attributes\": {\"canWrite\": " + canWrite + ",\"canRead\":" + canRead + ",\"hasFullControl\":" + hasFullControl + ",\"user\": {\"userId\": \"" + userIdTrg3 + "\"  } }  }  } ";
                            string shareonTrg = SignalsCommonHttpMethods.PostContentToService(TargetTenantBaseAddress + "/api/rest/v1.0/entities/" + trgEid + "/shares", new Dictionary<string, string>(), payload, TargetTenantBearerToken);

                        }
                    }

                    ////close exp on target if it was closed before
                    //if (statetrg == "closed")
                    //{
                    //    string res = await CloseEntity(TargetTenantBaseAddress, TargetTenantBearerToken, trgEid);
                    //}
                    //if (!processedExps.Contains(name))
                    //{ processedExps.Add(name); }
                }
                catch (Exception ex)
                {//close exp on target if it was closed before
                    //if (statetrg == "closed")
                    //{
                    //    string res = await CloseEntity(TargetTenantBaseAddress, TargetTenantBearerToken, trgEid);
                    //}
                    string s = ex.Message;
                    //Console.WriteLine("Error on sharing exp " + exp + " " + s);
                }

                //end new code




                var getSharedInfo = await SignalsCommonHttpMethods.GetEntitySharedInfo(client: signalsHttpClient!,
                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                       experiment.SourceTenantUniqueIdentifier!,
                                                                                       cancellationToken: SignalsCancellationToken);
                if (getSharedInfo.Outcome == OutcomeType.Successful)
                {
                    var sharedInfo = await getSharedInfo.Result.Content.ReadAsStringAsync();
                    JsonArray sharedInfoArray = JsonNode.Parse(sharedInfo)!.AsArray();
                    if (sharedInfoArray.Count > 0)
                    {
                        JsonObject firstSharedInfo = sharedInfoArray[0]!.AsObject();
                        if (firstSharedInfo["user"] != null)
                        {
                            JsonObject user = firstSharedInfo["user"]!.AsObject();
                            string email = user["email"]!.ToString();
                            string sharedUserName = user["firstName"]!.ToString() + " " + user["lastName"]!.ToString();

                            //verify if the owner and shared user are the same
                            var fields = entity.TargetTenantAttributes["fields"];
                            if (fields is JsonObject fieldsObject && fieldsObject.TryGetPropertyValue("Legacy Creator", out var legacyCreatorNode) && legacyCreatorNode != null)
                            {
                                string legacyCreator = legacyCreatorNode.ToString();

                                if (sharedUserName != legacyCreator)
                                {
                                    var getUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                              resilientPolicies: signalsResilientPolicies,
                                                                                                              tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                              bearerToken: TargetTenantBearerToken!,
                                                                                                              email: email,
                                                                                                              enabled: true,
                                                                                                              cancellationToken: SignalsCancellationToken);
                                    if (getUserDataInTargetTenant.Outcome == OutcomeType.Successful)
                                    {
                                        // Create a JsonNode DOM from a JSON string.
                                        JsonObject? userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInTargetTenant.Result.Content.ReadAsStringAsync());

                                        if (userAttributesInTargetTenant != null)
                                        {
                                            string userId = userAttributesInTargetTenant["userId"]!.ToString();
                                            var sharingEntity = await SignalsCommonHttpMethods.SharingEntity(client: signalsHttpClient!,
                                                                                            resilientPolicies: signalsResilientPolicies,
                                                                                            tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                            bearerToken: TargetTenantBearerToken!,
                                                                                            experiment.TargetTenantUniqueIdentifier!,
                                                                                            userId,
                                                                                            cancellationToken: SignalsCancellationToken);
                                            if (sharingEntity.Outcome == OutcomeType.Failure)
                                                throw new InvalidOperationException(await ParseErrorMessage("An error occurred trying to share the experiment in target tenant", sharingEntity));
                                            else
                                                Log.Information($"Experiment '{experiment.Name}' shared with user '{email}' in target tenant.");
                                        }
                                        else
                                        {
                                            Log.Information($"ERROR SHARING EXPERIMENT - Stopped for STAGE - ReUse for PROD - Experiment '{experiment.Name}' share with user '{email}' Failed cause The user with whom want to share this experiment does not exist in target tenant.");
                                            return;
                                            throw new InvalidOperationException("The user with whom want to share this experiment does not exist.");
                                        }
                                    }
                                    else
                                    {
                                        Log.Information($"Stopped for STAGE - resuse for PROD - Experiment '{experiment.Name}' share with user '{email}' Failed cause The user with whom want to share this experiment does not exist in target tenant.");
                                        return;
                                        SignalsCancellationToken.ThrowIfCancellationRequested();

                                        StringBuilder errorMessage = new();
                                        errorMessage.Append("Error while retrieving user information. ");

                                        if (getUserDataInTargetTenant.Outcome == OutcomeType.Failure)
                                        {
                                            if (getUserDataInTargetTenant.FinalException != null)
                                                errorMessage.Append("Target Tenant returned '" + getUserDataInTargetTenant.FinalException.Message + "'.");
                                            if (getUserDataInTargetTenant.FinalHandledResult != null)
                                                errorMessage.Append("Target Tenant returned '" + getUserDataInTargetTenant.FinalHandledResult.ReasonPhrase + "'.");
                                        }
                                        Log.Error("ShareExperimentOrJournalWithUser " + errorMessage);
                                        throw new InvalidOperationException(errorMessage.ToString());
                                    }
                                }
                            }
                        }
                    }
                }
            }
            else if (entity != null && entity is SNBJournal jrnl)
            {
                string legCreator = "", mail = "";
                //Share to original User

                var jfields = entity.TargetTenantAttributes["fields"];
                if (jfields is JsonObject jfieldsObject && jfieldsObject.TryGetPropertyValue("Legacy Creator", out var jlegacyCreatorNode) && jlegacyCreatorNode != null)
                {
                    legCreator = jlegacyCreatorNode.ToString();
                    mail = entity.SourceTenantAttributes?["createdBy"]["email"].ToString();
                }
                else
                {
                    string tid = null;
                    if (entity.TargetTenantUniqueIdentifier == null)
                    {
                        if (entity.TargetTenantAttributes["data"] != null)
                            tid = entity.TargetTenantAttributes["data"]["id"].ToString();
                    }
                    else
                        tid = entity.TargetTenantUniqueIdentifier;

                    var refreshEntityAttributesFromTargetTenant = await SignalsCommonHttpMethods.GetEntityAttributes(client: signalsHttpClient!,
                                                                                                                         resilientPolicies: signalsResilientPolicies,
                                                                                                                         tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                         bearerToken: TargetTenantBearerToken!,
                                                                                                                         entityId: tid,
                                                                                                                         cancellationToken: SignalsCancellationToken);
                    if (refreshEntityAttributesFromTargetTenant.Outcome == OutcomeType.Successful)
                        entity.TargetTenantAttributes = JsonNode.Parse(await refreshEntityAttributesFromTargetTenant.Result.Content.ReadAsStringAsync())!.AsObject();


                }
                if (entity.TargetTenantAttributes?["fields"]["Legacy Creator"] != null)
                {
                    if (!legCreator.Equals(entity.TargetTenantAttributes?["fields"]["Legacy Creator"].ToString()))
                    {
                        var getjUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                                                 email: mail,
                                                                                                                 enabled: true,
                                                                                                                 cancellationToken: SignalsCancellationToken);
                        if (getjUserDataInTargetTenant.Outcome == OutcomeType.Successful)
                        {
                            // Create a JsonNode DOM from a JSON string.
                            JsonObject? userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getjUserDataInTargetTenant.Result.Content.ReadAsStringAsync());

                            if (userAttributesInTargetTenant != null)
                            {
                                string userId = userAttributesInTargetTenant["userId"]!.ToString();
                                var sharingEntity = await SignalsCommonHttpMethods.SharingEntity(client: signalsHttpClient!,
                                                                                resilientPolicies: signalsResilientPolicies,
                                                                                tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                bearerToken: TargetTenantBearerToken!,
                                                                                jrnl.TargetTenantUniqueIdentifier!,
                                                                                userId,
                                                                                cancellationToken: SignalsCancellationToken);
                                if (sharingEntity.Outcome == OutcomeType.Failure)
                                    throw new InvalidOperationException(await ParseErrorMessage("An error occurred trying to share the experiment in target tenant", sharingEntity));
                                else
                                    Log.Information($"Experiment '{jrnl.Name}' shared with user '{mail}' in target tenant.");
                            }
                            else
                            {
                                Log.Error("ShareExperimentOrJournalWithUser The user with whom want to share this experiment does not exist. ");
                                throw new InvalidOperationException("The user with whom want to share this experiment does not exist.");
                            }
                        }
                        else
                        {
                            SignalsCancellationToken.ThrowIfCancellationRequested();

                            StringBuilder errorMessage = new();
                            errorMessage.Append("Error while retrieving user information. ");

                            if (getjUserDataInTargetTenant.Outcome == OutcomeType.Failure)
                            {
                                if (getjUserDataInTargetTenant.FinalException != null)
                                    errorMessage.Append("Target Tenant returned '" + getjUserDataInTargetTenant.FinalException.Message + "'.");
                                if (getjUserDataInTargetTenant.FinalHandledResult != null)
                                    errorMessage.Append("Target Tenant returned '" + getjUserDataInTargetTenant.FinalHandledResult.ReasonPhrase + "'.");
                            }
                            Log.Error("ShareExperimentOrJournalWithUser " + errorMessage);
                            throw new InvalidOperationException(errorMessage.ToString());
                        }
                    }
                }
                //Share to users if its already shared
                var getSharedInfo = await SignalsCommonHttpMethods.GetEntitySharedInfo(client: signalsHttpClient!,
                                                                                       resilientPolicies: signalsResilientPolicies,
                                                                                       tenantBaseAddress: SourceTenantBaseAddress!,
                                                                                       bearerToken: SourceTenantBearerToken!,
                                                                                       jrnl.SourceTenantUniqueIdentifier!,
                                                                                       cancellationToken: SignalsCancellationToken);
                if (getSharedInfo.Outcome == OutcomeType.Successful)
                {
                    var sharedInfo = await getSharedInfo.Result.Content.ReadAsStringAsync();
                    JsonArray sharedInfoArray = JsonNode.Parse(sharedInfo)!.AsArray();
                    if (sharedInfoArray.Count > 0)
                    {
                        JsonObject firstSharedInfo = sharedInfoArray[0]!.AsObject();
                        JsonObject user = firstSharedInfo["user"]!.AsObject();
                        string email = user["email"]!.ToString();
                        string sharedUserName = user["firstName"]!.ToString() + " " + user["lastName"]!.ToString();

                        //verify if the owner and shared user are the same
                        var fields = entity.TargetTenantAttributes["fields"];
                        if (fields is JsonObject fieldsObject && fieldsObject.TryGetPropertyValue("Legacy Creator", out var legacyCreatorNode) && legacyCreatorNode != null)
                        {
                            string legacyCreator = legacyCreatorNode.ToString();

                            if (sharedUserName != legacyCreator)
                            {
                                var getUserDataInTargetTenant = await SignalsCommonHttpMethods.GetUserInformation(client: signalsHttpClient!,
                                                                                                          resilientPolicies: signalsResilientPolicies,
                                                                                                          tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                          bearerToken: TargetTenantBearerToken!,
                                                                                                          email: email,
                                                                                                          enabled: true,
                                                                                                          cancellationToken: SignalsCancellationToken);
                                if (getUserDataInTargetTenant.Outcome == OutcomeType.Successful)
                                {
                                    // Create a JsonNode DOM from a JSON string.
                                    JsonObject? userAttributesInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getUserDataInTargetTenant.Result.Content.ReadAsStringAsync());

                                    if (userAttributesInTargetTenant != null)
                                    {
                                        string userId = userAttributesInTargetTenant["userId"]!.ToString();
                                        var sharingEntity = await SignalsCommonHttpMethods.SharingEntity(client: signalsHttpClient!,
                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                        tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                        bearerToken: TargetTenantBearerToken!,
                                                                                        jrnl.TargetTenantUniqueIdentifier!,
                                                                                        userId,
                                                                                        cancellationToken: SignalsCancellationToken);
                                        if (sharingEntity.Outcome == OutcomeType.Failure)
                                            throw new InvalidOperationException(await ParseErrorMessage("An error occurred trying to share the experiment in target tenant", sharingEntity));
                                        else
                                            Log.Information($"Experiment '{jrnl.Name}' shared with user '{email}' in target tenant.");
                                    }
                                    else
                                    {
                                        Log.Error("ShareExperimentOrJournalWithUser The user with whom want to share this experiment does not exist.");
                                        throw new InvalidOperationException("The user with whom want to share this experiment does not exist.");
                                    }
                                }
                                else
                                {
                                    SignalsCancellationToken.ThrowIfCancellationRequested();

                                    StringBuilder errorMessage = new();
                                    errorMessage.Append("Error while retrieving user information. ");

                                    if (getUserDataInTargetTenant.Outcome == OutcomeType.Failure)
                                    {
                                        if (getUserDataInTargetTenant.FinalException != null)
                                            errorMessage.Append("Target Tenant returned '" + getUserDataInTargetTenant.FinalException.Message + "'.");
                                        if (getUserDataInTargetTenant.FinalHandledResult != null)
                                            errorMessage.Append("Target Tenant returned '" + getUserDataInTargetTenant.FinalHandledResult.ReasonPhrase + "'.");
                                    }
                                    Log.Error("ShareExperimentOrJournalWithUser " + errorMessage);
                                    throw new InvalidOperationException(errorMessage.ToString());
                                }
                            }
                        }
                    }
                }
            }
        }

        private async Task<string> AttachFileToEntity(string parentId, string? fieldType, string? fieldName, string? contentsLocation, string tenantBaseAddress, string tenantBearerToken)
        {
            if (!string.IsNullOrEmpty(fieldType) && !string.IsNullOrEmpty(fieldName) && !string.IsNullOrEmpty(contentsLocation))
            {
                string mediaTypeFile = fieldType switch
                {
                    SignalsFieldTypes.Text => "text/html",
                    SignalsFieldTypes.ViewOnly => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    SignalsFieldTypes.Pdf => "application/pdf",
                    SignalsFieldTypes.Csv => "text/csv",
                    SignalsFieldTypes.Presentation => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    SignalsFieldTypes.ImageResource => "image/jpeg",
                    SignalsFieldTypes.Excel => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    SignalsFieldTypes.ChemicalDrawing => "application/vnd.chemdraw+xml",
                    SignalsFieldTypes.Spotfire => "application/vnd.spotfire.dxp",
                    SignalsFieldTypes.UploadedResource => "application/octet-stream",
                    _ => "*/*",
                };



                var uploadFileToTenant = await SignalsCommonHttpMethods.UploadFileExternalAsync(client: signalsHttpClient!,
                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                   tenantBaseAddress: tenantBaseAddress!,
                                                                                   bearerToken: tenantBearerToken!,
                                                                                   parentId: parentId,
                                                                                   fileName: fieldName!,
                                                                                   mediaType: mediaTypeFile,
                                                                                   filePath: contentsLocation,
                                                                                   cancellationToken: SignalsCancellationToken);

                if (uploadFileToTenant.Outcome == OutcomeType.Successful)
                    return JsonNode.Parse(await uploadFileToTenant.Result.Content.ReadAsStringAsync())!.AsObject()["data"]["id"]!.ToString();
                else
                {
                    if (uploadFileToTenant.FinalException.InnerException.Message.Contains("Cannot access a disposed object."))
                    {
                        File.Copy(contentsLocation, contentsLocation.Replace(".xlsx", "Copy.xlsx"));
                        uploadFileToTenant = await SignalsCommonHttpMethods.UploadFileExternalAsync(client: signalsHttpClient!,
                                                                                   resilientPolicies: signalsResilientPolicies,
                                                                                   tenantBaseAddress: tenantBaseAddress!,
                                                                                   bearerToken: tenantBearerToken!,
                                                                                   parentId: parentId,
                                                                                   fileName: fieldName!,
                                                                                   mediaType: mediaTypeFile,
                                                                                   filePath: contentsLocation.Replace(".xlsx", "Copy.xlsx"),
                                                                                   cancellationToken: SignalsCancellationToken);
                        if (uploadFileToTenant.Outcome == OutcomeType.Successful)
                        { return JsonNode.Parse(await uploadFileToTenant.Result.Content.ReadAsStringAsync())!.AsObject()["data"]["id"]!.ToString(); }
                        else
                        {
                            throw new InvalidOperationException(await ParseErrorMessage("An error occurred while uploading content to target tenant", uploadFileToTenant));
                        }
                    }
                    else
                    {
                        throw new InvalidOperationException(await ParseErrorMessage("An error occurred while uploading content to target tenant", uploadFileToTenant));
                    }
                }

            }
            else
                return string.Empty;
        }

        public async Task GetNotebookHistory(ISNBEntity? entity)
        {
            if (entity != null && entity is SNBJournal journal)
            {

                string sourceJournalID = journal.SourceTenantUniqueIdentifier ?? throw new ArgumentNullException(nameof(journal));
                if (sourceJournalID == null)
                    return;

                int pageOffset = 0;
                int pageLimit = 100;
                int pageNumber = 1;
                int depth = 0;
                int searchResultsCount = 0;

                List<JsonObject> journalHistory = new List<JsonObject>();

                while (true)
                {
                    var getJournalHistory = await SignalsCommonHttpMethods.GetEntityHistoryInternal(client: signalsHttpClient,
                                                                                resilientPolicies: signalsResilientPolicies,
                                                                                tenantBaseAddress: SourceTenantBaseAddress,
                                                                                bearerToken: SourceTenantBearerToken,
                                                                                entityId: sourceJournalID,
                                                                                pageOffSet: pageOffset,
                                                                                pagelimit: pageLimit,
                                                                                depth: depth,
                                                                                cancellationToken: null);
                    if (getJournalHistory.Outcome == OutcomeType.Successful)
                    {
                        string historyResults = await getJournalHistory.Result.Content.ReadAsStringAsync();

                        JsonArray? historyResultsData = SignalsJSONParsing.ExtractDataArray(historyResults);

                        string? hasMore = JsonNode.Parse(historyResults!)["meta"]["hasMore"]!.ToString();

                        if (historyResultsData != null && historyResultsData.Count > 0)
                        {
                            foreach (JsonObject currentItem in historyResultsData)

                                if (SignalsJSONParsing.IsSelfJournalHistory(currentItem))
                                {
                                    journalHistory.Add(currentItem);
                                }

                        }
                        else
                        {
                            Log.Warning($"{sourceJournalID} has no history.");
                            break;
                        }

                        if (hasMore == "true")
                        {
                            pageOffset = pageLimit * pageNumber;
                            pageNumber++;
                        }
                        else
                            break; // Avoid Infinite Loop

                    }
                    else
                        throw new InvalidOperationException(await ParseErrorMessage($"An error occurred while getting journal history", getJournalHistory));
                }
                //Write history to csv
                string outpath = await WriteHistoryToCSV(journalHistory, sourceJournalID);
                //Upload history to notebook
                await AttachFileToEntity(journal.TargetTenantUniqueIdentifier, SignalsFieldTypes.Csv, $"{journal.Name}_history", outpath, TargetTenantBaseAddress, TargetTenantBearerToken);
            }
        }

        private async Task<string> WriteHistoryToCSV(List<JsonObject> journalHistory, string identifier)
        {
            string temporaryFolder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "SNBTransferTool", InstanceId.ToString(), "History");

            if (!Directory.Exists(temporaryFolder))
                Directory.CreateDirectory(temporaryFolder);

            string outputPath = System.IO.Path.Combine(temporaryFolder,
                                                string.Join("_", identifier.Split(System.IO.Path.GetInvalidFileNameChars()))) + "_history.csv";

            using (var writer = new StreamWriter(outputPath))
            {
                // Write CSV header
                writer.WriteLine("Date,User,Action,Modification");

                foreach (JsonObject historyItem in journalHistory)
                {
                    //Get item info
                    string date = historyItem["createdAt"].ToString();
                    string action = historyItem["action"].ToString();

                    //Get user info
                    string username = $"{historyItem["createdBy"]["firstName"].ToString()} {historyItem["createdBy"]["lastName"].ToString()}";

                    //get mofification made
                    string modification = "";

                    if (historyItem.ContainsKey("data"))
                    {
                        if (historyItem["data"] != null)
                        {
                            JsonObject data = historyItem["data"]!.AsObject();
                            if (data.ContainsKey("fields"))
                            {
                                JsonObject fields = data["fields"]!.AsObject();
                                if (fields != null)
                                {
                                    foreach (KeyValuePair<string, JsonNode?> field in fields)
                                    {
                                        modification += $"{field.Key}: {field.Value} | ";
                                    }

                                    // Trim trailing comma and space
                                    modification = modification.TrimEnd('|', ' ');
                                }
                            }
                            else if (data.ContainsKey("source"))
                            {
                                modification = $"Created Notebook from {data["source"]["name"]}";
                            }
                        }
                    }

                    writer.WriteLine($"{date},{username},{action},{modification}");
                }
            }
            return outputPath;
        }

        private async Task<string> getUsernameById(string userId, string tenantBaseAddress, string bearerToken)
        {
            string username = "";
            JsonObject userinfo = await GetUserById(userId, tenantBaseAddress, bearerToken);
            if (userinfo != null)
            {
                if (userinfo.ContainsKey("firstName") & userinfo.ContainsKey("firstName"))
                {
                    username = $"{userinfo["firstName"]} {userinfo["lastName"]}";
                }
                else
                {
                    username = userId;
                }
            }
            return username;
        }

        internal async Task<bool> VerifyEntityByNameAsync(string? entityName)
        {
            var getJournalMetadataByNameInTargetTenant = await SignalsCommonHttpMethods.SearchJournalByName(client: signalsHttpClient!,
                                                                                                                 resilientPolicies: signalsResilientPolicies,
                                                                                                                 tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                                                 bearerToken: TargetTenantBearerToken!,
                                                                                                                 entityOwnerId: null,
                                                                                                                 entityParentId: null,
                                                                                                                 entityType: "experiment",
                                                                                                                 entityName: entityName,
                                                                                                                 isTemplate: false,
                                                                                                                 cancellationToken: SignalsCancellationToken);
            if (getJournalMetadataByNameInTargetTenant.Outcome == OutcomeType.Successful)
            {
                JsonObject? journalMetadataInTargetTenant = SignalsJSONParsing.ExtractAttributesFromArray(await getJournalMetadataByNameInTargetTenant.Result.Content.ReadAsStringAsync());

                if (journalMetadataInTargetTenant != null)
                    return true;
            }
            return false;
        }
        public static async Task<string> HeadServiceCall(string url, Dictionary<string, string> headers, string authValue)
        {
            string result = string.Empty;
            Console.Write("HEAD" + "\t| " + url + "\t");
            try
            {
                using (HttpClient client = new HttpClient())
                {

                    HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(url);

                    webRequest.Headers.Add("Authorization", $"Bearer {authValue}");

                    webRequest.ContentType = "application/vnd.api+json";

                    webRequest.Method = "HEAD";

                    foreach (string headerName in headers.Keys)
                    {
                        if (headerName.ToLower() != "content-type")
                        {
                            webRequest.Headers.Add(headerName, headers[headerName]);
                        }
                    }
                    HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse();

                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
                        string contentDisposition = response.Headers["Content-Disposition"] ?? "";
                        string contentLength = response.Headers["Content-Length"] ?? "0";
                        string contentType = response.Headers["Content-Type"] ?? "";
                        result = contentType;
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
        public async Task ProcessUpdateLinks(string eid, string targetEid, CancellationToken ct)
        {
            List<SNBUser> usersInvolvedInTransferOperation = [];
            List<List<string>> errors_log = new List<List<string>>();

            try
            {
                string payload = "{   \"data\": [     {       \"attributes\": {         \"name\":\"Internal Experiment Reference\", \"value\": \"{\\\"value\\\":\\\"" + targetEid + "\\\"}\"              }     }   ] }";
                var updated = await SignalsCommonHttpMethods.PatchProperty(client: httpClient,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: TargetTenantBaseAddress,
                                                                                                        bearerToken: TargetTenantBearerToken,
                                                                                                        eid,
                                                                                                        payload,
                                                                                                        cancellationToken: ct);
                if (updated.Outcome == OutcomeType.Successful)
                {
                    Log.Information("Success Updating Internal Experiment Reference " + eid + " link id " + targetEid);
                }
                else if (updated.FinalHandledResult.StatusCode.ToString() == "Forbidden")
                {
                    string r = await SignalsCommonHttpMethods.ReopenEntity(TargetTenantBaseAddress, TargetTenantBearerToken, eid);
                    updated = await SignalsCommonHttpMethods.PatchProperty(client: httpClient,
                                                                                                        resilientPolicies: signalsResilientPolicies,
                                                                                                        tenantBaseAddress: TargetTenantBaseAddress,
                                                                                                        bearerToken: TargetTenantBearerToken,
                                                                                                        eid,
                                                                                                        payload,
                                                                                                        cancellationToken: ct);
                    if (updated.Outcome == OutcomeType.Successful)
                    {
                        var closeEntity = await SignalsCommonHttpMethods.CloseEntity(client: signalsHttpClient!,
                                                                                  resilientPolicies: signalsResilientPolicies,
                                                                                  tenantBaseAddress: TargetTenantBaseAddress!,
                                                                                  bearerToken: TargetTenantBearerToken!,
                                                                                 eid,
                                                                                  "Selective Import/Export",
                                                                                  cancellationToken: SignalsCancellationToken);
                        if (closeEntity.Outcome == OutcomeType.Failure)
                            throw new InvalidOperationException(await ParseErrorMessage("An error occurred while closing entity in target tenant", closeEntity));
                        Log.Information("Success Updating Internal Experiment Reference " + eid + " link id " + targetEid);
                    }
                    else
                    {
                        string msg = updated.FinalHandledResult.ToString();
                        throw new InvalidOperationException("Error Updating Internal Experiment Reference " + msg);
                    }
                }
                else
                {
                    string msg = updated.FinalHandledResult.ToString();
                    throw new InvalidOperationException("Error Updating Internal Experiment Reference " + msg);
                }
            }
            catch (Exception ex)
            {

            }
        }
        #endregion



        public async Task Delete(string task, string taskcontainer, string state, string digest)
        {
            try
            {
                var assign_task = await SignalsCommonHttpMethods.AssignStatus(resilientPolicies: signalsResilientPolicies,
                     TargetTenantBaseAddress, TargetTenantBearerToken, state, task, taskcontainer,
                     signalsHttpClient, cancellationToken: SignalsCancellationToken);
            }
            catch (Exception ex)
            {

            }

        }
        public async Task DeleteToDo(string task, string taskcontainer, string state, string digest)
        {
            try
            {
                var assign_task = await SignalsCommonHttpMethods.release_task(resilientPolicies: signalsResilientPolicies,
                                                 TargetTenantBaseAddress, TargetTenantBearerToken, state, task, taskcontainer,
                                                 signalsHttpClient, cancellationToken: SignalsCancellationToken);

            }
            catch (Exception ex)
            {

            }
        }
    }
}