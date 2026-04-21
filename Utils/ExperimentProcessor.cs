using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Threading.Tasks;
using Newtonsoft.Json;
//using SNBTransferTool.Services;
using SNBTransferTool.Models;
using NLog;

namespace SNBTransferTool.Utils
{
    public class ExperimentProcessor
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        public static async Task ProcessExperimentsAsync(
            List<SNBExperiment> destinationExperiments,
            string sourceBaseUrl,
            string sourceApiKey,
            string destinationBaseUrl,
            string destinationApiKey)
        {
            var propertyMapping = LoadPropertyMapping();
            var experimentCount = 0;
            var sampleCount = 0;

            var sampleTypeCount = new Dictionary<string, int>
            {
                { "Sample", 0 },
                { "Chemical Sample", 0 }
            };

            foreach (var destinationExperiment in destinationExperiments)
            {
                var experimentId = destinationExperiment.Id;
                var experimentName = destinationExperiment.Name;
                var experimentState = destinationExperiment.State;

                var sourceExperimentName = experimentName.StartsWith("C-") ? experimentName.Substring(2) : experimentName;

                Logger.Info($"****** Starting processing for experiment: {experimentName} ******");
                var sourceExperimentData = await SearchSNBEntityAsync(sourceBaseUrl, sourceApiKey, sourceExperimentName);
                var dataList = sourceExperimentData.Data;

                if (dataList == null || !dataList.Any())
                {
                    Logger.Warn($"No matching source experiment found for {experimentName}");
                    continue;
                }

                var sourceExperimentEid = dataList[0].Attributes.Eid;

                if (string.IsNullOrEmpty(sourceExperimentEid))
                {
                    Logger.Warn($"No matching source experiment found for {experimentName}");
                    continue;
                }

                Logger.Info($"Found source experiment EID: {sourceExperimentEid}");

                var pagesResult = await GetAllPagesAsync(sourceBaseUrl, sourceApiKey, sourceExperimentEid);
                var sourceChildren = await FetchEntityChildrenAsync(sourceBaseUrl, sourceApiKey, sourceExperimentEid);

                var sourceSampleContainerIds = sourceChildren
                    .Where(child => child.Id.Contains("samplesContainer"))
                    .Select(child => child.Id)
                    .ToList();

                var sourceSampleData = new Dictionary<string, List<Sample>>();

                foreach (var sampleContainerId in sourceSampleContainerIds)
                {
                    if (experimentState == "closed" && await ReopenEntityAsync(destinationBaseUrl, destinationApiKey, experimentId))
                    {
                        Logger.Info($"Reopened experiment: {experimentName}");
                    }

                    var samplesData = await FetchEntityChildrenAsync(sourceBaseUrl, sourceApiKey, sampleContainerId);
                    foreach (var sample in samplesData)
                    {
                        var sampleId = sample.Id;
                        if (!string.IsNullOrEmpty(sampleId))
                        {
                            if (!sourceSampleData.ContainsKey(sampleContainerId))
                            {
                                sourceSampleData[sampleContainerId] = new List<Sample>();
                            }

                            sourceSampleData[sampleContainerId].Add(new Sample
                            {
                                SampleId = sampleId,
                                DestinationExperimentId = experimentId
                            });

                            sampleCount++; // Increment sample count
                        }
                    }
                }

                foreach (var (sampleContainerId, samples) in sourceSampleData)
                {
                    var itemsWithDetails = new List<Item>();

                    foreach (var sourceSample in samples)
                    {
                        var sourceSingleSample = sourceSample.SampleId;
                        var destinationExperimentId = sourceSample.DestinationExperimentId;

                        var sampleProperties = await FetchEntityPropertiesAsync(sourceBaseUrl, sourceApiKey, sourceSingleSample);
                        string templateName = null;

                        foreach (var item in sampleProperties.Data)
                        {
                            var attributes = item.Attributes;
                            if (attributes.Name == "Template")
                            {
                                templateName = attributes.Content.Value;
                                break;
                            }
                        }

                        if (string.IsNullOrEmpty(templateName))
                        {
                            Logger.Warn($"No template found for sample {sourceSingleSample}.");
                            continue;
                        }

                        sampleTypeCount[templateName]++;

                        Logger.Info($"Processing sample {sourceSingleSample} with template: {templateName}");

                        if (templateName == "Sample")
                        {
                            foreach (var item in sampleProperties.Data)
                            {
                                var meta = item.Meta.Definition;
                                var attributes = item.Attributes;
                                var key = meta.Key;
                                var title = meta.Title;
                                var value = attributes.Content.Value;
                                var readOnly = meta.ReadOnly;

                                if (!string.IsNullOrEmpty(key) && !string.IsNullOrEmpty(title) && !string.IsNullOrEmpty(value))
                                {
                                    var mappedTitle = MapProperties(title, propertyMapping, sampleProperties);
                                    itemsWithDetails.Add(new Item
                                    {
                                        Key = key,
                                        Title = mappedTitle,
                                        Value = value,
                                        ReadOnly = readOnly
                                    });
                                }
                            }

                            var destinationTemplates = await FetchEntityTemplatesAsync(destinationBaseUrl, destinationApiKey, "sample");
                            string templateId = null;

                            foreach (var template in destinationTemplates)
                            {
                                var attributes = template.Attributes;
                                if (attributes.Name == templateName)
                                {
                                    templateId = attributes.Eid;
                                    break;
                                }
                            }

                            if (!string.IsNullOrEmpty(templateId))
                            {
                                Logger.Info($"Template ID for container {sampleContainerId}: {templateId}");
                            }
                            else
                            {
                                Logger.Warn($"No matching template found for {templateName}.");
                                continue;
                            }

                            var payloads = ConstructPayload(itemsWithDetails, destinationExperimentId, templateId, sampleProperties, destinationBaseUrl, destinationApiKey);
                            var pageInfo = await GetPageInfoAsync(sourceBaseUrl, sourceApiKey, sourceExperimentEid, destinationBaseUrl, destinationApiKey, destinationExperimentId);

                            var result = await CreateEntityAsync(destinationBaseUrl, destinationApiKey, payloads);
                            if (result != null)
                            {
                                var destinationSamplesContainerId = result.Included
                                    .FirstOrDefault(item => item.Attributes.Type == "samplesContainer")?.Attributes.Eid;

                                if (!string.IsNullOrEmpty(destinationSamplesContainerId))
                                {
                                    var pageId = pageInfo.PageId;
                                    var index = pageInfo.Index;
                                    await UpdateEntityLocationAsync(destinationBaseUrl, destinationApiKey, destinationSamplesContainerId, pageId, index);
                                }
                            }

                            if (experimentState == "closed")
                            {
                                await CloseEntityAsync(destinationBaseUrl, destinationApiKey, experimentId);
                                Logger.Info($"Entity with ID {experimentId} created and closed successfully.");
                            }
                        }
                        else if (templateName == "Chemical Sample")
                        {
                            Logger.Info($"'Chemical Sample' template found for sample {sourceSingleSample}. Placeholder logic here.");
                        }
                        else
                        {
                            Logger.Warn($"Unexpected template {templateName} for sample {sourceSingleSample}. Skipping.");
                            continue;
                        }
                    }
                }

                experimentCount++; // Increment experiment count
                Logger.Info($"****** Finished processing for experiment: {experimentName} ******");
            }

            Logger.Info($"Total Sample templates found: {sampleTypeCount["Sample"]}");
            Logger.Info($"Total Chemical Sample templates found: {sampleTypeCount["Chemical Sample"]}");
            Logger.Info($"Template counts: {string.Join(", ", sampleTypeCount.Select(kv => $"{kv.Key}: {kv.Value}"))}");
        }

        private static Dictionary<string, string> LoadPropertyMapping()
        {
            // Implement logic to load property mapping
            return new Dictionary<string, string>();
        }

        private static async Task<APIResponse> SearchSNBEntityAsync(string baseUrl, string apiKey, string experimentName)
        {
            // Implement API call logic
            return new APIResponse();
        }

        private static async Task<List<Page>> GetAllPagesAsync(string baseUrl, string apiKey, string experimentEid)
        {
            // Implement API call logic
            return new List<Page>();
        }

        private static async Task<List<Entity>> FetchEntityChildrenAsync(string baseUrl, string apiKey, string experimentEid)
        {
            // Implement API call logic
            return new List<Entity>();
        }

        private static async Task<SamplePropertiesResponse> FetchEntityPropertiesAsync(string baseUrl, string apiKey, string sampleId)
        {
            // Implement API call logic
            return new SamplePropertiesResponse();
        }

        private static async Task<List<Template>> FetchEntityTemplatesAsync(string baseUrl, string apiKey, string entityType)
        {
            // Implement API call logic
            return new List<Template>();
        }

        private static string MapProperties(string title, Dictionary<string, string> propertyMapping, SamplePropertiesResponse sampleProperties)
        {
            // Implement logic to map properties
            return title;
        }

        public static Dictionary<string, object> ConstructPayload(
        List<Dictionary<string, string>> itemsWithDetails,
        string destinationExperimentId,
        string templateId,
        Dictionary<string, object> sourceSampleProperties,
        string destinationBaseUrl,
        string destinationApiKey)
        {
            // Initialize variables for extracted values
            string legacyCreatedDateValue = null;
            string legacyIdValue = null;
            string legacyStatusValue = null;
            string destinationContainerId = null;
            string destinationContainerName = null;
            string sourceMaterialId = null;

            // Extract attributes from source sample properties
            if (sourceSampleProperties.ContainsKey("data"))
            {
                var data = sourceSampleProperties["data"] as List<Dictionary<string, object>>;
                foreach (var item in data)
                {
                    var attributes = item.ContainsKey("attributes") ? item["attributes"] as Dictionary<string, object> : null;
                    if (attributes != null)
                    {
                        // Fetch specific attributes by name
                        if (attributes.ContainsKey("name") && attributes["name"].ToString() == "Created Date")
                        {
                            legacyCreatedDateValue = attributes["content"] as Dictionary<string, object>?["value"] as string;
                        }
                        else if (attributes.ContainsKey("name") && attributes["name"].ToString() == "ID")
                        {
                            legacyIdValue = attributes["content"] as Dictionary<string, object>?["name"] as string;
                        }
                        else if (attributes.ContainsKey("name") && attributes["name"].ToString() == "Status")
                        {
                            legacyStatusValue = attributes["content"] as Dictionary<string, object>?["value"] as string;
                            if (!string.IsNullOrEmpty(legacyStatusValue) && legacyStatusValue.ToLower() != "active")
                            {
                                Logger.Info($"Legacy status '{legacyStatusValue}' will be updated to 'active' after sample creation.");
                            }
                        }
                        else if (attributes.ContainsKey("name") && attributes["name"].ToString() == "Containers")
                        {
                            try
                            {
                                ProcessContainers(attributes["content"] as Dictionary<string, object>?["value"] as string, destinationBaseUrl, destinationApiKey);
                            }
                            catch (Exception containerErr)
                            {
                                Logger.Error($"Error handling 'Containers': {containerErr.Message}");
                            }
                        }
                        else if (attributes.ContainsKey("name") && attributes["name"].ToString() == "Material ID")
                        {
                            sourceMaterialId = ProcessMaterials(attributes["content"] as Dictionary<string, object>?["value"] as string, destinationBaseUrl, destinationApiKey);
                        }
                    }
                }
            }

            // Construct the payload
            var payload = new Dictionary<string, object>
        {
            {
                "data", new Dictionary<string, object>
                {
                    {
                        "type", "sample"
                    },
                    {
                        "attributes", new Dictionary<string, object>
                        {
                            { "fields", new List<Dictionary<string, object>>() }
                        }
                    },
                    {
                        "relationships", new Dictionary<string, object>
                        {
                            {
                                "ancestors", new Dictionary<string, object>
                                {
                                    {
                                        "data", new List<Dictionary<string, string>>
                                        {
                                            new Dictionary<string, string>
                                            {
                                                { "type", "experiment" },
                                                { "id", destinationExperimentId }
                                            }
                                        }
                                    }
                                }
                            },
                            {
                                "template", new Dictionary<string, object>
                                {
                                    {
                                        "data", new Dictionary<string, string>
                                        {
                                            { "type", "sample" },
                                            { "id", templateId }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
        };

            // Add extracted fields to the payload
            if (!string.IsNullOrEmpty(sourceMaterialId))
            {
                (payload["data"] as Dictionary<string, object>)["attributes"] as Dictionary<string, object>["fields"] as List<Dictionary<string, object>>.Add(
                    new Dictionary<string, object>
                    {
                    { "id", "materialId" },
                    { "content", new Dictionary<string, string> { { "value", sourceMaterialId } } }
                    }
                );
            }

            // Add additional attributes excluding specific IDs
            var ignoreIds = new HashSet<string> { "1", "10", "sampleId", "sourceName", "Status", "sampleContainerKey" };
            foreach (var detail in itemsWithDetails)
            {
                if (!ignoreIds.Contains(detail["key"]) && !detail["key"].Contains("-"))
                {
                    (payload["data"] as Dictionary<string, object>)["attributes"] as Dictionary<string, object>["fields"] as List<Dictionary<string, object>>.Add(
                        new Dictionary<string, object>
                        {
                        { "id", detail["key"] },
                        { "content", new Dictionary<string, string> { { "value", detail["value"] } } }
                        }
                    );
                }
            }

            // Update legacy status if required
            if (!string.IsNullOrEmpty(legacyStatusValue) && legacyStatusValue.ToLower() != "active")
            {
                try
                {
                    UpdateSampleStatus(legacyStatusValue, destinationBaseUrl, destinationApiKey, payload["data"]);
                }
                catch (Exception statusErr)
                {
                    Logger.Error($"Error updating status to 'active': {statusErr.Message}");
                }
            }

            return payload;
        }

        private static async Task<AddPageResponse> GetPageInfoAsync(string sourceBaseUrl, string sourceApiKey, string sourceExperimentEid, string destinationBaseUrl, string destinationApiKey, string destinationExperimentId)
        {
            // Implement page info retrieval logic
            return new AddPageResponse();
        }

        private static async Task<CreateEntityResponse> CreateEntityAsync(string destinationBaseUrl, string destinationApiKey, object payload)
        {
            // Implement entity creation logic
            return new CreateEntityResponse();
        }

        private static async Task UpdateEntityLocationAsync(string destinationBaseUrl, string destinationApiKey, string entityId, string pageId, int index)
        {
            // Implement entity location update logic
        }

        private static async Task CloseEntityAsync(string destinationBaseUrl, string destinationApiKey, string experimentId)
        {
            // Implement close entity logic
        }

        private static async Task<bool> ReopenEntityAsync(string destinationBaseUrl, string destinationApiKey, string experimentId)
        {
            // Implement reopen entity logic
            return true;
        }
    }
}
