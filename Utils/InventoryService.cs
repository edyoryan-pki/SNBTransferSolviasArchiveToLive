using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

public class InventoryService
{
    private readonly HttpClient _httpClient;
    private readonly string _apiKey;
    private readonly string _baseUrl;

    public InventoryService(string baseUrl, string apiKey)
    {
        _httpClient = new HttpClient();
        _apiKey = apiKey;
        _baseUrl = baseUrl;
        _httpClient.DefaultRequestHeaders.Add("x-api-key", _apiKey);
    }

    public async Task<Dictionary<string, object>> SearchCustomInventoryContainer(string materialId)
    {
        string endpoint = "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&source=IVT";
        string url = _baseUrl + endpoint;

        var payload = new
        {
            query = new
            {
                $and = new object[]
                {
                    new
                    {
                        $match = new
                        {
                            field = "container.Container Previous ID",
                            @in = "tags",
                            asText = "text",
                            value = materialId,
                            mode = "keyword"
                        }
                    },
                    new
                    {
                        $and = new object[]
                        {
                            new { $match = new { field = "isTemplate", value = false } },
                            new { $not = new object[] { new { $match = new { field = "type", value = "assetType" } } } },
                            new { $not = new object[] { new { $match = new { field = "system._isDisposed", @in = "tags", asBoolean = "boolean", value = true, mode = "keyword" } } } }
                        }
                    }
                }
            },
            options = new { offset = 0, limit = 20, stop_after_items = 1000000 },
            meta = new { reason = "Advanced Search" }
        };

        var jsonPayload = JsonSerializer.Serialize(payload);
        var content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");

        HttpResponseMessage response = await _httpClient.PostAsync(url, content);
        if (response.IsSuccessStatusCode)
        {
            string responseData = await response.Content.ReadAsStringAsync();
            var data = JsonSerializer.Deserialize<Dictionary<string, object>>(responseData);
            return data;
        }
        else
        {
            throw new Exception($"Request failed with status code {response.StatusCode}");
        }
    }

    public async Task<bool> ReopenEntity(string entityId)
    {
        string url = $"{_baseUrl}/api/rest/v1.0/entities/{entityId}/reviews/reopen";
        var payload = new { data = new { attributes = new { reason = "Reopen Entity due to Migration Reasons" } } };

        return await SendPostRequest(url, payload);
    }

    public async Task<bool> CloseEntity(string entityId)
    {
        string url = $"{_baseUrl}/api/rest/v1.0/entities/{entityId}/reviews/close";
        var payload = new { data = new { attributes = new { reason = "Closing Entity due to Migration Reasons" } } };

        return await SendPostRequest(url, payload);
    }

    public async Task<bool> UpdateSampleStatus(string sampleId, string status)
    {
        string url = $"{_baseUrl}/api/rest/v1.0/samples/{sampleId}/status?force=true";
        var payload = new { data = new { id = sampleId, type = "sample", attributes = new { status } } };
        return await SendPutRequest(url, payload);
    }

    private async Task<bool> SendPostRequest(string url, object payload)
    {
        var jsonPayload = JsonSerializer.Serialize(payload);
        var content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");
        HttpResponseMessage response = await _httpClient.PostAsync(url, content);
        return response.IsSuccessStatusCode;
    }

    private async Task<bool> SendPutRequest(string url, object payload)
    {
        var jsonPayload = JsonSerializer.Serialize(payload);
        var content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");
        HttpResponseMessage response = await _httpClient.PutAsync(url, content);
        return response.IsSuccessStatusCode;
    }
}
