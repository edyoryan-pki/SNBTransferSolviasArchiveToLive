using SNBTransferTool.Models;
using System.Text.Json.Nodes;

namespace SNBTransferTool.Utils
{
    internal class SignalsJSONParsing
    {
        internal static JsonObject BuildCreateJournalBody(string jrId)
        {
            JsonObject requestBody = new JsonObject
            {
                ["data"] = new JsonObject
                {
                    ["type"] = "journal",
                    ["attributes"] = new JsonObject
                    {
                        ["name"] = jrId
                    }
                }
            };

            return requestBody;
        }

        internal static JsonArray? BuildAncestorsInformation(JsonObject? journalAttributes, JsonObject? experimentAttributes)
        {
            JsonArray ancestors = [];

            if (journalAttributes != null)
            {
                JsonObject parentEntityAttributes = new()
                {
                    { "type", journalAttributes["type"]!.ToString() },
                    { "eid", journalAttributes["eid"]?.ToString() },
                    { "name", journalAttributes["name"]!.ToString() },
                    { "digest", journalAttributes["digest"]!.ToString() }
                };

                ancestors.Add(parentEntityAttributes);
            }

            if (experimentAttributes != null)
            {
                JsonObject entityAttributes = new()
                {
                    { "type", experimentAttributes["type"]!.ToString() },
                    { "eid", experimentAttributes["eid"]?.ToString() },
                    { "name", experimentAttributes["name"]!.ToString() },
                    { "digest", experimentAttributes["digest"]!.ToString() }
                };

                ancestors.Add(entityAttributes);
            }

            return ancestors;
        }

        internal static JsonObject BuildCloseEntityRequestBody(string? reason)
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

        internal static JsonObject BuildAddCommentRequestBody(string? comment, string eid)
        {
            JsonObject requestBody = [];
            JsonObject dataObject = [];

            String[] a = Array.Empty<string>();

            JsonObject changesObject = [];
            changesObject.Add("added", null);
            changesObject.Add("removed", null);

            JsonObject mentionsObject = [];
            mentionsObject.Add("users", null);
            mentionsObject.Add("entities", null);

            mentionsObject.Add("changes", changesObject);
            dataObject.Add("mentions", mentionsObject);
            requestBody.Add("eid", eid);
            requestBody.Add("comment", comment);
            requestBody.Add("data", dataObject);
            return requestBody;
        }

        internal static JsonObject BuildCreateEntityRequestBody(ISNBEntity entity, ISNBEntity? template, Dictionary<string, string>? customFieldsValues)
        {
            JsonObject requestBody = [];

            if (entity != null)
            {
                requestBody.Add("type", entity.TargetTenantAttributes!["type"]!.ToString());
                requestBody.Add("name", entity.TargetTenantAttributes!["name"]!.ToString());
                requestBody.Add("flags",
                    new JsonObject
                    {
                            { "isTemplate", "false"},
                            { "isSystem", "false"}
                    });

                if (entity.TargetTenantAttributes!.ContainsKey("description"))
                    requestBody.Add("description", entity.TargetTenantAttributes!["description"]!.ToString());


                if (template != null && template.TargetTenantAttributes != null && template.TargetTenantAttributes.ContainsKey("fields"))
                {
                    JsonObject templateFields = template.TargetTenantAttributes["fields"]!.AsObject();
                    JsonObject entityFields = JsonNode.Parse(entity.TargetTenantAttributes!["fields"]!.ToJsonString())!.AsObject();
                    List<string> invalidFields = [];

                    // Step 1: Add missing fields from template into entity fields
                    foreach (var currentPropertyInTemplate in templateFields)
                    {
                        if (!entityFields.ContainsKey(currentPropertyInTemplate.Key.ToString()))
                            entityFields.Add(currentPropertyInTemplate.Key.ToString(), currentPropertyInTemplate.Value!.ToString());
                    }

                    // Step 2: Remove invalid properties
                    foreach (var currentProperty in entityFields)
                    {
                        if (!templateFields.ContainsKey(currentProperty.Key))
                            invalidFields.Add(currentProperty.Key);
                    }

                    foreach (string currentInvalidKey in invalidFields)
                        entityFields.Remove(currentInvalidKey);

                    // Step 3: Replace values
                    if (customFieldsValues != null)
                    {
                        Dictionary<string, string> customValues = [];

                        foreach (var currentField in entityFields)
                        {
                            if (customFieldsValues.ContainsKey(currentField.Key.ToString()))
                            {
                                string customValue = customFieldsValues[currentField.Key.ToString()];

                                if (customValue.StartsWith("%%") && customValue.EndsWith("%%"))
                                {
                                    int index = 0;
                                    ISNBEntity sourceEntity = entity;
                                    string sourceProperty = customValue.ToLower().Trim('%').Replace("source.", string.Empty);

                                    while ((index = sourceProperty.ToLower().IndexOf("parent.", index)) != -1)
                                    {
                                        sourceEntity = sourceEntity.ParentEntity ?? sourceEntity;
                                        index += "parent.".Length;
                                    }

                                    sourceProperty = sourceProperty.Replace("parent.", string.Empty);

                                    if (sourceEntity.SourceTenantAttributes != null)
                                    {
                                        switch (sourceProperty)
                                        {
                                            case "createat":
                                                customValue = sourceEntity.SourceTenantAttributes!["createdAt"]!.ToString();
                                                break;
                                            case "createdby":
                                                JsonObject createdBy = sourceEntity.SourceTenantAttributes!["createdBy"]!.AsObject();
                                                customValue = createdBy["firstName"]!.ToString() + " " + createdBy["lastName"]!.ToString();
                                                break;
                                            case "description":
                                                customValue = sourceEntity.SourceTenantAttributes!["description"]?.ToString() ?? "holis";
                                                break;
                                            case "editedby":
                                                JsonObject editedBy = sourceEntity.SourceTenantAttributes!["editedBy"]!.AsObject();
                                                customValue = editedBy["firstName"]!.ToString() + " " + editedBy["lastName"]!.ToString();
                                                break;
                                            case "modifiedat":
                                                customValue = sourceEntity.SourceTenantAttributes!["modifiedAt"]!.ToString();
                                                break;
                                            case "name":
                                                customValue = sourceEntity.SourceTenantAttributes!["name"]!.ToString();
                                                break;
                                            case "owner":
                                                JsonObject owner = sourceEntity.SourceTenantAttributes!["owner"]!.AsObject();
                                                JsonObject user = owner["user"]!.AsObject();
                                                customValue = user["firstName"]!.ToString() + " " + user["lastName"]!.ToString();
                                                break;
                                            case "type":
                                                customValue = sourceEntity.SourceTenantAttributes!["type"]!.ToString();
                                                break;

                                            default:
                                                if (sourceEntity.SourceTenantAttributes.ContainsKey("fields"))
                                                {
                                                    bool valueFound = false;
                                                    JsonObject fields = sourceEntity.SourceTenantAttributes["fields"]!.AsObject();
                                                    foreach (var currentAttribute in fields)
                                                    {
                                                        if (string.Compare(currentAttribute.Key, sourceProperty, true) == 0)
                                                        {
                                                            JsonNode? currentAttributeValue = currentAttribute.Value;
                                                            if (currentAttributeValue != null)
                                                            {
                                                                if (currentAttributeValue is JsonArray attributeValueAsArray)
                                                                {
                                                                    if (attributeValueAsArray.Count > 0)
                                                                    {
                                                                        customValue = attributeValueAsArray[0]!.ToString();
                                                                    }
                                                                    else
                                                                    {
                                                                        customValue = string.Empty;
                                                                    }
                                                                }
                                                                else if (currentAttributeValue is JsonObject currentAttributeValueObject && currentAttributeValueObject.ContainsKey("value"))
                                                                {
                                                                    customValue = currentAttributeValueObject["value"]!.ToString();
                                                                }
                                                                else
                                                                {
                                                                    customValue = currentAttributeValue.ToString();
                                                                }
                                                                valueFound = true;
                                                                break;
                                                            }
                                                        }
                                                    }

                                                    if (!valueFound)
                                                    {
                                                        customValue = string.Empty;
                                                    }
                                                }
                                                else
                                                {
                                                    customValue = string.Empty;
                                                }
                                                break;
                                        }
                                    }
                                    else
                                    {
                                        customValue = string.Empty;
                                    }
                                }

                                if (!customValues.ContainsKey(currentField.Key.ToString()))
                                    customValues.Add(currentField.Key.ToString(), customValue);
                                else
                                    customValues[currentField.Key.ToString()] = customValue;
                            }

                        }

                        foreach (var currentCustomValue in customValues)
                            entityFields[currentCustomValue.Key] = currentCustomValue.Value;
                    }

                    requestBody.Add("fields", entityFields);
                }

                if (entity is SNBContent)
                {
                    JsonObject dataObject = [];

                    if (entity.TargetTenantAttributes!.ContainsKey("contents_uuid"))
                        dataObject.Add("link", new JsonObject { { "uuid", entity.TargetTenantAttributes!["contents_uuid"]!.ToString() } });

                    if (entity.TargetTenantAttributes!.ContainsKey("drawingContent"))
                        dataObject.Add("drawingContent", entity.TargetTenantAttributes["drawingContent"]!.ToString());

                    if (entity.TargetTenantAttributes!.ContainsKey("drawingContentType"))
                        dataObject.Add("drawingContentType", entity.TargetTenantAttributes["drawingContentType"]!.ToString());

                    if (entity.TargetTenantAttributes!.ContainsKey("stoichiometry"))
                        dataObject.Add("stoichGridContent", entity.TargetTenantAttributes["stoichiometry"]!.ToString());

                    requestBody.Add("data", dataObject);
                    requestBody.Add("layout", entity.TargetTenantAttributes!["layout"]!.ToString());


                    requestBody.Add("ancestors", BuildAncestorsInformation((entity.ParentEntity!.ParentEntity is SNBJournal) ? entity.ParentEntity!.ParentEntity.TargetTenantAttributes : null,
                                                                           (entity.ParentEntity is SNBExperiment) ? entity.ParentEntity.TargetTenantAttributes : null));
                }else
                if (entity is SNBJournalContent)
                {
                    JsonObject dataObject = [];

                    if (entity.TargetTenantAttributes!.ContainsKey("contents_uuid"))
                        dataObject.Add("link", new JsonObject { { "uuid", entity.TargetTenantAttributes!["contents_uuid"]!.ToString() } });

                    if (entity.TargetTenantAttributes!.ContainsKey("drawingContent"))
                        dataObject.Add("drawingContent", entity.TargetTenantAttributes["drawingContent"]!.ToString());

                    if (entity.TargetTenantAttributes!.ContainsKey("drawingContentType"))
                        dataObject.Add("drawingContentType", entity.TargetTenantAttributes["drawingContentType"]!.ToString());

                    if (entity.TargetTenantAttributes!.ContainsKey("stoichiometry"))
                        dataObject.Add("stoichGridContent", entity.TargetTenantAttributes["stoichiometry"]!.ToString());

                    requestBody.Add("data", dataObject);
                    if(entity.TargetTenantAttributes!["layout"] !=null)
                        requestBody.Add("layout", entity.TargetTenantAttributes!["layout"]!.ToString());


                    requestBody.Add("ancestors", BuildAncestorsInformation((entity.ParentEntity is SNBJournal) ? entity.ParentEntity.TargetTenantAttributes : null,
                                                                           (entity.ParentEntity is SNBExperiment) ? entity.ParentEntity.TargetTenantAttributes : null));
                }
                else
                {

                    requestBody.Add("data", null);
                    requestBody.Add("ancestors", BuildAncestorsInformation((entity.ParentEntity is SNBJournal) ? entity.ParentEntity.TargetTenantAttributes : null, null));
                }
            }

            return requestBody;
        }
        internal static JsonObject BuildCreateEmptyEntityRequestBody(ISNBEntity entity, ISNBEntity? template, Dictionary<string, string>? customFieldsValues)
        {
            JsonObject _data = [];
            JsonObject requestBody = [];

            if (entity != null)
            {
                requestBody.Add("type", entity.TargetTenantAttributes!["type"]!.ToString());
                JsonObject Attributes = [];
               
                Attributes.Add("name", entity.TargetTenantAttributes!["name"]!.ToString());
                //requestBody.Add("flags",
                //    new JsonObject
                //    {
                //            { "isTemplate", "false"},
                //            { "isSystem", "false"}
                //    });

                if (entity.TargetTenantAttributes!.ContainsKey("description"))
                    Attributes.Add("description", entity.TargetTenantAttributes!["description"]!.ToString());


                //if (template != null && template.TargetTenantAttributes != null && template.TargetTenantAttributes.ContainsKey("fields"))
                //{
                    JsonObject templateFields = template.TargetTenantAttributes["fields"]!.AsObject();
                    JsonObject entityFields = JsonNode.Parse(entity.TargetTenantAttributes!["fields"]!.ToJsonString())!.AsObject();
                    List<string> invalidFields = [];
                foreach (var currentProperty in entityFields)
                {
                    //if (entityFields.ContainsKey(currentPropertyInTemplate.Key.ToString()))
                    //{if(Attributes.ContainsKey(currentPropertyInTemplate.Key))
                    //    { continue; }
                    //    Attributes.Add(currentPropertyInTemplate.Key.ToString(), entityFields[currentPropertyInTemplate.Key.ToString()]!.ToString());
                    //}
                    if (currentProperty.Key.ToLower() == "description" || currentProperty.Key.ToLower() == "name" || Attributes.ContainsKey(currentProperty.Key))
                    { continue; }

                    else
                    {
                        Attributes.Add(currentProperty.Key.ToString(), currentProperty.Value!.ToString());
                    }
                }
                foreach (var f in entity.SourceTenantAttributes["fields"].AsObject())
                {

                     
                    if (f.Key.ToLower() == "description" || f.Key.ToLower() == "name" || Attributes.ContainsKey(f.Key))
                    { continue; }
                   
                    else
                    {
                       
                            Attributes.Add(f.Key.ToString(), f.Value!.ToString());
                        
                    }
                }
              
                //    // Step 1: Add missing fields from template into entity fields
                foreach (var currentPropertyInTemplate in templateFields)
                {
                    //if (entityFields.ContainsKey(currentPropertyInTemplate.Key.ToString()))
                    //{if(Attributes.ContainsKey(currentPropertyInTemplate.Key))
                    //    { continue; }
                    //    Attributes.Add(currentPropertyInTemplate.Key.ToString(), entityFields[currentPropertyInTemplate.Key.ToString()]!.ToString());
                    //}
                    if (currentPropertyInTemplate.Key.ToLower() == "description" || currentPropertyInTemplate.Key.ToLower() == "name" || Attributes.ContainsKey(currentPropertyInTemplate.Key))
                    { continue; }
                   
                    else
                    {
                        Attributes.Add(currentPropertyInTemplate.Key.ToString(), currentPropertyInTemplate.Value!.ToString());
                    }
                }

                requestBody.Add("attributes", Attributes);
                JsonObject relationships = [];
                JsonObject _template = [];
                JsonObject data = [];
                data.Add("type", "experiment");
                data.Add("id", template.TargetTenantUniqueIdentifier);
                _template.Add("data", data);
                relationships.Add("template", _template);
                requestBody.Add("relationships", relationships);
            }
            _data.Add("data", requestBody);
            return _data;
        }

        internal static JsonObject BuildSharingEntityRequestBody(string userId)
        {
            JsonObject requestBody = new JsonObject
            {
                ["data"] = new JsonObject
                {
                    ["attributes"] = new JsonObject
                    {
                        ["hasFullControl"] = true,
                        ["user"] = new JsonObject
                        {
                            ["userId"] = userId
                        }
                    }
                }
            };

            return requestBody;
        }

        internal static JsonObject? BuildSearchRequestBody(string? entityOwnerId, string? entityParentId, string? entityType, string? entityName, bool? isTemplate = false)
        {
            JsonObject searchRequestBody = [];
            JsonObject queryElement = [];
            JsonArray andOperatorElement = [];

            if (!string.IsNullOrWhiteSpace(entityOwnerId))
            {
                string[] owners = entityOwnerId.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

                if (owners.Length > 1)
                {
                    JsonArray orOperatorElement = [];

                    foreach (string currentOwner in owners)
                    {
                        orOperatorElement.Add(new JsonObject
                        {
                            ["$match"] = new JsonObject
                            {
                                ["field"] = "createdBy",
                                ["value"] = currentOwner,
                                ["mode"] = "keyword"
                            }
                        });
                    }

                    andOperatorElement.Add(new JsonObject { ["$or"] = orOperatorElement });
                }
                else
                {
                    andOperatorElement.Add(new JsonObject
                    {
                        ["$match"] = new JsonObject
                        {
                            ["field"] = "createdBy",
                            ["value"] = entityOwnerId,
                            ["mode"] = "keyword"
                        }
                    });
                }
            }

            if (!string.IsNullOrWhiteSpace(entityParentId))
            {
                string[] parentEntities = entityParentId.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

                if (parentEntities.Length > 1)
                {
                    JsonArray orOperatorElement = [];

                    foreach (string currentParentId in parentEntities)
                    {
                        orOperatorElement.Add(new JsonObject
                        {
                            ["$match"] = new JsonObject
                            {
                                ["field"] = "_parent_eid",
                                ["value"] = currentParentId,
                                ["mode"] = "keyword"
                            }
                        });
                    }

                    andOperatorElement.Add(new JsonObject { ["$or"] = orOperatorElement });
                }
                else
                {
                    andOperatorElement.Add(new JsonObject
                    {
                        ["$match"] = new JsonObject
                        {
                            ["field"] = "_parent_eid",
                            ["value"] = entityParentId,
                            ["mode"] = "keyword"
                        }
                    });
                }
            }

            if (!string.IsNullOrWhiteSpace(entityType))
            {
                string[] types = entityType.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

                if (types.Length > 1)
                {
                    JsonArray orOperatorElement = [];
                    foreach (string currentType in types)
                    {
                        orOperatorElement.Add(new JsonObject
                        {
                            ["$match"] = new JsonObject
                            {
                                ["field"] = "type",
                                ["value"] = currentType,
                                ["mode"] = "keyword"
                            }
                        });
                    }
                    andOperatorElement.Add(new JsonObject { ["$or"] = orOperatorElement });
                }
                else
                {
                    andOperatorElement.Add(new JsonObject
                    {
                        ["$match"] = new JsonObject
                        {
                            ["field"] = "type",
                            ["value"] = entityType,
                            ["mode"] = "keyword"
                        }
                    });
                }
            }

            if (!string.IsNullOrWhiteSpace(entityName))
            {
                string[] names = null;
                    if (entityType != null && entityType.Equals("journal"))
                    {
                        names = new string[1];
                        names[0] = entityName;
                    }
                    else
                    {
                        names = entityName.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
                    }
                 
                if (names.Length > 1)
                {
                    JsonArray orOperatorElement = [];
                    foreach (string currentName in names)
                    {
                        orOperatorElement.Add(new JsonObject
                        {
                            ["$match"] = new JsonObject
                            {
                                ["field"] = "name",
                                ["value"] = currentName,
                                ["mode"] = "keyword"
                            }
                        });
                    }
                    andOperatorElement.Add(new JsonObject { ["$or"] = orOperatorElement });
                }
                else
                {
                    andOperatorElement.Add(new JsonObject
                    {
                        ["$match"] = new JsonObject
                        {
                            ["field"] = "name",
                            ["value"] = entityName,
                            ["mode"] = "keyword"
                        }
                    });
                }
            }

            andOperatorElement.Add(new JsonObject
            {
                ["$match"] = new JsonObject
                {
                    ["field"] = "isTemplate",
                    ["value"] = isTemplate.GetValueOrDefault()
                }
            });

            queryElement.Add("$and", andOperatorElement);
            searchRequestBody.Add("query", queryElement);
            return searchRequestBody;
        }

        internal static JsonObject? BuildUpdateLayoutRequestBody(ISNBEntity entity)
        {
            JsonObject requestBody = [];

            if (entity != null && entity is SNBExperiment experiment)
            {
                requestBody.Add("digest", experiment.TargetTenantAttributes!["digest"]!.ToString());
                requestBody.Add("ancestors", JsonNode.Parse(experiment.TargetTenantAttributes["ancestors"]!.ToJsonString())!.AsArray());
                requestBody.Add("layout", experiment.TargetTenantAttributes["newLayout"]!.ToString());
            }

            return requestBody;
        }

        internal static JsonObject? ExtractAttributesFromArray(string? jsonPayload, int itemIndex = 0)
        {
            JsonObject? result = null;
            JsonArray? dataArray = ExtractDataArray(jsonPayload);

            if (dataArray != null && dataArray.Count > 0 && itemIndex >= 0 && itemIndex < dataArray.Count)
            {
                JsonObject? selectedItem = dataArray[itemIndex]!.AsObject();

                if (selectedItem != null && selectedItem.ContainsKey("attributes"))
                    result = selectedItem["attributes"]!.AsObject();
            }

            return result;
        }

        internal static JsonArray? ExtractDataArray(string? jsonPayload)
        {
            JsonArray? result = null;
            if (!string.IsNullOrEmpty(jsonPayload))
            {
                JsonNode? signalsJSONPayload = JsonNode.Parse(jsonPayload!);
                result = signalsJSONPayload!["data"]!.AsArray();
            }

            return result;
        }

        internal static JsonObject? ExtractLinks(string? jsonPayload)
        {
            JsonObject? result = null;
            if (!string.IsNullOrEmpty(jsonPayload))
            {
                JsonNode? signalsJSONPayload = JsonNode.Parse(jsonPayload!);
                result = signalsJSONPayload!["links"]!.AsObject();
            }

            return result;
        }

        internal static Boolean IsSelfJournalHistory(JsonObject? currentItem)
        {
            JsonArray ancestorns = null;
            if (currentItem != null)
            {
                if (currentItem.ContainsKey("attributes"))
                {
                    JsonObject currentItemAttributes = currentItem["attributes"]!.AsObject();
                    if (currentItemAttributes != null && currentItemAttributes.ContainsKey("ancestors"))
                    {
                        ancestorns = currentItemAttributes["ancestors"]!.AsArray();

                    }
                }
                else if (currentItem.ContainsKey("ancestors"))
                {
                    ancestorns = currentItem["ancestors"]!.AsArray();
                }

                if (ancestorns == null || ancestorns.Count == 0)
                {
                    return true;
                }
            }
            return false;
        }

        internal static JsonObject? ExtractSearchMetadata(string? jsonPayload)
        {
            JsonObject? searchMetadata = null;

            if (!string.IsNullOrWhiteSpace(jsonPayload))
            {
                JsonNode? signalsJSONPayload = JsonNode.Parse(jsonPayload!);

                if (signalsJSONPayload!.AsObject().ContainsKey("meta"))
                    searchMetadata = signalsJSONPayload!["meta"]!.AsObject();
            }

            return searchMetadata;
        }

        internal static JsonObject? PatchImageFieldEntityRequestBodyInternalApi(ISNBEntity entity)
        {
            JsonObject requestBody = [];

            if (entity != null && entity is SNBContent field)
            {
                if (field.SourceTenantAttributes!["data"]!.AsObject().ContainsKey("annotations"))
                {
                    JsonObject annotations = [];

                    if (field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject().ContainsKey("objects"))
                        annotations.Add("objects", JsonNode.Parse(field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject()!["objects"]!.ToJsonString())!.AsArray());

                    if (field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject().ContainsKey("image"))
                        annotations.Add("image", JsonNode.Parse(field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject()!["image"]!.ToJsonString())!.AsObject());

                    if (field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject().ContainsKey("v1Map"))
                        annotations.Add("v1Map", JsonNode.Parse(field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject()!["v1Map"]!.ToJsonString())!.AsObject());

                    if (field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject().ContainsKey("tools"))
                        annotations.Add("tools", JsonNode.Parse(field.SourceTenantAttributes!["data"]!.AsObject()["annotations"]!.AsObject()!["tools"]!.ToJsonString())!.AsObject());
                    if (field.TargetTenantAttributes != null)
                    {
                        requestBody.Add("digest", field.TargetTenantAttributes!["digest"]?.ToString());
                        if(field.TargetTenantAttributes["ancestors"]==null)
                                {
                            return requestBody;
                        }
                        requestBody.Add("ancestors", JsonNode.Parse(field.TargetTenantAttributes["ancestors"]?.ToJsonString())?.AsArray());

                        requestBody.Add("data", new JsonObject{
                        { "notations", field.TargetTenantAttributes["data"]?.AsObject()["notations"]?.ToString() },
                        { "width", field.SourceTenantAttributes["data"]?.AsObject()["width"]?.GetValue<double>() },
                        { "link", field.TargetTenantAttributes["data"]?.AsObject()["link"]?.ToString() },
                        { "height", field.SourceTenantAttributes["data"]?.AsObject()["height"]?.GetValue<double>() },
                        { "annotations", annotations }
                    });
                    }
                }
            }

            return requestBody;
        }
    }
}
