
using Common.Models;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.AspNetCore.WebUtilities;
using Polly;
using Polly.Wrap;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Reflection.PortableExecutable;
using System.Security.Cryptography;
using System.Security.Policy;
using System.Text;
using System.Text.Json.Nodes;
using System.Threading.Tasks;


namespace ServiceCalls
{
    internal class ServiceCalls
    {

        #region ServiceCalls

        public static string PostContentToServiceJSON(string url, Dictionary<string, string> headers, string documentJSON, string apiKey)
        {

            Console.Write(HttpMethod.Post.ToString() + "\t| " + url + "\t");
            try
            {
                Dictionary<string, string> headers1 = new()
                    {
                        { "content-type", "application/json" }

                    };
                // headers1.Add( "accept", "*/*" );
                using (HttpClient client = new HttpClient())
                {
                    StringContent strContent = new StringContent(documentJSON);
                    //StringContent strContent = new StringContent(documentJSON.Replace("'", "\""));

                    if (apiKey != null)
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    }

                    //client.DefaultRequestHeaders.Add("Authorization", "x-api-key " + apiKey);
                    //if (destToken != null)
                    //{
                    //    client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                    //}
                    //else if (apiKey != null)
                    //{
                    //client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    //}
                    foreach (string headerName in headers1.Keys)
                    {
                        switch (headerName)
                        {
                            case "content-type":
                                strContent.Headers.ContentType = new MediaTypeHeaderValue(headers1[headerName]);
                                break;
                            case "accept":
                                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers1[headerName]));
                                break;
                            case "Cookie":
                                client.DefaultRequestHeaders.Add("Cookie", headers1[headerName]);
                                break;
                            default:
                                strContent.Headers.Add(headerName, headers1[headerName]);
                                break;
                        }
                    }

                    HttpResponseMessage postDocument = client.PostAsync(url, strContent).Result;
                    Stream receiveStream = postDocument.Content.ReadAsStream();
                    StreamReader readStream = new StreamReader(receiveStream, Encoding.UTF8);
                    return readStream.ReadToEnd();


                }
            }

            catch (TimeoutException timeEx)
            {
                return timeEx.Message;
                //throw timeEx;
            }
            catch (Exception ex)
            {
                return ex.Message;
                //throw ex;
            }
        }
        public static string PostContentToServiceQuery(string url, Dictionary<string, string> headers, string documentJSON, string apiKey, string destToken)
        {

            try
            {


                using (HttpClient client = new HttpClient())
                {
                    StringContent strContent = new StringContent(documentJSON);
                    //StringContent strContent = new StringContent(documentJSON.Replace("'", "\""));
                    client.DefaultRequestHeaders.Clear();
                    if (apiKey != null)
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    }
                    else if (destToken != null)
                    {
                        client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                    }
                    //if (destToken != null)
                    //{
                    //    client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                    //}
                    //else if (apiKey != null)
                    //{
                    //    client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    //}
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
            catch (Exception ex)
            {
                return null;
            }
        }
        public static string HeadServiceCallType(string url, Dictionary<string, string> headers, string apiKey, string token)

        {

            Console.Write("HEAD" + "\t| " + url + "\t");
            MessageResponse messageResponse = new MessageResponse(Common.Models.Constants.StatusFailed, string.Empty);

            try

            {

                using (HttpClient client = new HttpClient())

                {

                    HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(url);
                    if (token.Length > 0)
                    {
                        webRequest.Headers.Add("Authorization", "Bearer " + token);

                    }
                    else
                    if (apiKey.Length > 0)
                    {
                        webRequest.Headers.Add("x-api-key", apiKey);
                    }
                    webRequest.ContentType = "application/vnd.api+json";

                    webRequest.Method = "HEAD";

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

                        return response.Headers["content-type"];

                    }

                    else

                    {

                        throw new Exception(result);

                    }

                }

            }

            catch (TimeoutException timeEx)

            {

                throw timeEx;

            }

            catch (Exception ex)

            {
                //return ex.Message;
                throw ex;

            }

        }
        public static async Task<MessageResponse> GetCDXMLFromService(string url, Dictionary<string, string> headers, string apiKey, bool isText, string token)
        {
            MessageResponse messageResponse = new MessageResponse(Common.Models.Constants.StatusCompleted, string.Empty);
            try
            {
                using (HttpClient client = new HttpClient())
                {

                    HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, url);
                    if (token != null)
                    {
                        client.DefaultRequestHeaders.Add("Authorization", "Bearer " + token);
                    }
                    else if (apiKey != null)
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    }
                    client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers["content-type"]));
                    request.Content = new StringContent(string.Empty, Encoding.UTF8, headers["content-type"]);

                    foreach (string headerName in headers.Keys)
                    {
                        switch (headerName)
                        {
                            case "content-type":
                                request.Content.Headers.TryAddWithoutValidation(headerName, headers[headerName]);
                                break;
                            case "accept":
                                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers[headerName]));
                                break;
                            case "Cookie":
                                client.DefaultRequestHeaders.Add("Cookie", headers[headerName]);
                                break;
                            default:
                                request.Content.Headers.Add(headerName, headers[headerName]);
                                break;
                        }
                    }

                    HttpResponseMessage response = client.Send(request, HttpCompletionOption.ResponseHeadersRead);


                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
                        
                            var byts = await response.Content.ReadAsByteArrayAsync();
                            messageResponse.Data = Encoding.UTF8.GetString(byts);
                         
                    }
                    else
                    {
                        messageResponse.Status = "Failed";
                        messageResponse.Data = response.ToString();
                        Common.LogHelper.AddLineToLog(messageResponse.Data);
                    }
                }
            }
            catch (TimeoutException timeEx)
            {
                messageResponse.Data = timeEx.ToString();
                messageResponse.Status = "Failed";
                Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.ToString();
                messageResponse.Status = "Failed";
                Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
            return messageResponse;
        }
        public static async Task<Common.Models.MessageResponse> GetStreamFromService2(string url, Dictionary<string, string> headers, string apiKey, string id, string token)
        {
            Common.Models.MessageResponse messageResponse = new Common.Models.MessageResponse(Common.Models.Constants.StatusCompleted, string.Empty);
            try
            {
                using (HttpClient client = new HttpClient())
                {

                    HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, url);
                    if (token != null)
                    {
                        client.DefaultRequestHeaders.Add("Authorization", "Bearer " + token);
                    }
                    else if (apiKey != null)
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    }
                    client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers["content-type"]));
                    request.Content = new StringContent(string.Empty, Encoding.UTF8, headers["content-type"]);

                    foreach (string headerName in headers.Keys)
                    {
                        switch (headerName)
                        {
                            case "content-type":
                                request.Content.Headers.TryAddWithoutValidation(headerName, headers[headerName]);
                                break;
                            case "accept":
                                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers[headerName]));
                                break;
                            case "Cookie":
                                client.DefaultRequestHeaders.Add("Cookie", headers[headerName]);
                                break;
                            default:
                                request.Content.Headers.Add(headerName, headers[headerName]);
                                break;
                        }
                    }

                    HttpResponseMessage response = client.Send(request, HttpCompletionOption.ResponseHeadersRead);


                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
 
                            string tempFilePath = Path.Combine(Path.GetTempPath(), id);
                            
                            var byts = await response.Content.ReadAsByteArrayAsync();
                        System.IO.File.WriteAllBytes(tempFilePath, byts);
                            messageResponse.Data = tempFilePath;// Encoding.UTF8.GetString(byts);
                          
                    }
                    else
                    {
                        messageResponse.Status = "Failed";
                        messageResponse.Data = response.ToString();
                        Common.LogHelper.AddLineToLog(messageResponse.Data);
                    }
                }
            }
            catch (TimeoutException timeEx)
            {
                messageResponse.Data = timeEx.ToString();
                messageResponse.Status = "Failed";
                Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.ToString();
                messageResponse.Status = "Failed";
                Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
            return messageResponse;
        }

        public static async Task<Common.Models.MessageResponse> GetStreamFromService(string url, Dictionary<string, string> headers, string apiKey, bool isText, string token)
        {
            Common.Models.MessageResponse messageResponse = new Common.Models.MessageResponse(Common.Models.Constants.StatusCompleted, string.Empty);
            try
            {
                using (HttpClient client = new HttpClient())
                {

                    HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, url);
                    if (token != null)
                    {
                        client.DefaultRequestHeaders.Add("Authorization", "Bearer " + token);
                    }
                    else if (apiKey != null)
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    }
                    client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers["content-type"]));
                    request.Content = new StringContent(string.Empty, Encoding.UTF8, headers["content-type"]);

                    foreach (string headerName in headers.Keys)
                    {
                        switch (headerName)
                        {
                            case "content-type":
                                request.Content.Headers.TryAddWithoutValidation(headerName, headers[headerName]);
                                break;
                            case "accept":
                                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers[headerName]));
                                break;
                            case "Cookie":
                                client.DefaultRequestHeaders.Add("Cookie", headers[headerName]);
                                break;
                            default:
                                request.Content.Headers.Add(headerName, headers[headerName]);
                                break;
                        }
                    }

                    HttpResponseMessage response = client.Send(request, HttpCompletionOption.ResponseHeadersRead);


                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
                       
                        if (isText)
                        {
                            messageResponse.Data = response.Content.ReadAsStringAsync().Result;
                        }
                        else
                        {
                            //var array = response.Content.ReadAsByteArrayAsync();
                            //messageResponse.Data = Convert.ToBase64String(array.Result);
                            //if (messageResponse.Data == "")
                            //{
                                //var byt = response.Content.ReadAsByteArrayAsync();

                                using (var responseStream = response.Content.ReadAsStreamAsync())
                                using (var memoryStream = new MemoryStream())
                                using (var cryptoStream = new CryptoStream(memoryStream, new ToBase64Transform(), CryptoStreamMode.Write))
                                {
                                    responseStream.Result.CopyToAsync(cryptoStream);
                                    cryptoStream.FlushFinalBlock();

                                    messageResponse.Data = Encoding.ASCII.GetString(memoryStream.ToArray());

                                }

                        //    }
                            //using (var responseStream = response.Content.ReadAsStreamAsync())
                            //using (var memoryStream = new MemoryStream())
                            //using (var cryptoStream = new CryptoStream(memoryStream, new ToBase64Transform(), CryptoStreamMode.Write))
                            //{
                            //     responseStream.CopyToAsync(cryptoStream);
                            //    cryptoStream.FlushFinalBlock();
                            //    messageResponse.Data = Encoding.ASCII.GetString(memoryStream.ToArray());
                            //}

                        }
                    }
                    else
                    {
                        messageResponse.Status = "Failed";
                        messageResponse.Data = response.ToString();
                        Common.LogHelper.AddLineToLog(messageResponse.Data);
                    }
                }
            }
            catch (TimeoutException timeEx)
            {
                messageResponse.Data = timeEx.ToString();
                messageResponse.Status = "Failed";
                Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.ToString();
                messageResponse.Status = "Failed";
                Common.LogHelper.AddLineToLog("Error: '" + messageResponse.Data);
                return messageResponse;
            }
            return messageResponse;
        }

        public static RespMessage GetContentFromService(string url, Dictionary<string, string> headers, string authValue, string authMethod)
        {

            RespMessage resp = new RespMessage();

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
                    resp.statusCode = response.StatusCode;

                    string result = string.Empty;
                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {

                        using (var streamReader = new StreamReader(response.GetResponseStream()))
                        {
                            result = streamReader.ReadToEnd();

                        }
                        resp.response = result;
                        return resp;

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
                    resp.statusCode = HttpStatusCode.NotFound;
                    resp.response = null;
                    return resp;
                }

                else
                {
                    // Handle other HTTP errors
                    Console.WriteLine($"Error Code: {(int)errorResponse.StatusCode} - {errorResponse.StatusCode}");
                    return null;
                    //throw ex;
                }
            }
            catch (TimeoutException timeEx)
            {

                throw timeEx;
            }
            catch (Exception ex)
            {
                Thread.Sleep(8000);
                return GetContentFromService(url, headers, authValue, authMethod);
                //throw ex;
            }
        }
        public static RespMessage DeleteMaterialRow(string url, Dictionary<string, string> headers, string authValue, string authMethod)
        {

            RespMessage resp = new RespMessage();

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

                    webRequest.Method = "DELETE";

                    foreach (string headerName in headers.Keys)
                    {
                        if (headerName.ToLower() != "content-type")
                        {
                            webRequest.Headers.Add(headerName, headers[headerName]);
                        }
                    }
                    Console.Write(HttpMethod.Delete.ToString() + "\t| " + url + "\t");

                    HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse();
                    Console.Write((int)response.StatusCode + "\n");
                    resp.statusCode = response.StatusCode;

                    string result = string.Empty;
                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {

                        using (var streamReader = new StreamReader(response.GetResponseStream()))
                        {
                            result = streamReader.ReadToEnd();

                        }
                        resp.response = result;
                        return resp;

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
                    resp.statusCode = HttpStatusCode.NotFound;
                    resp.response = null;
                    return resp;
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
        //public static byte[] getFileFromService(string url, Dictionary<string, string> headers, string apiKey)
        //{
        //    MessageResponse messageResponse = new MessageResponse(Common.Models.Constants.StatusCompleted, string.Empty);
        //    byte[] data = null;
        //    Console.Write("Get" + "\t| " + url + "\t");
        //    try
        //    {
        //        using (HttpClient client = new HttpClient())
        //        {

        //            HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(url);
        //            webRequest.Headers.Add("x-api-key", apiKey);
        //            webRequest.ContentType = "application/vnd.api+json";

        //            webRequest.Method = "GET";

        //            foreach (string headerName in headers.Keys)
        //            {
        //                if (headerName.ToLower() != "content-type")
        //                {
        //                    webRequest.Headers.Add(headerName, headers[headerName]);
        //                }
        //            }

        //            HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse();
        //            Console.Write((int)response.StatusCode + "\n");

        //            if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
        //            {
        //                string result = string.Empty;
        //                //using (var streamReader = new StreamReader(response.GetResponseStream()))
        //                //{
        //                //    result = streamReader.ReadToEnd();

        //                //}
        //                Stream stream =  response.GetResponseStream();

        //                using (MemoryStream ms = new MemoryStream()) // Specify the desired file path to save the PDF
        //                {
        //                     stream.CopyTo(ms);
        //                     data = ms.ToArray();
        //                }

        //                return data;
        //            }
        //            else
        //            {
        //                messageResponse.Status = "Failed";
        //                messageResponse.Data = response.ToString();
        //                Common.LogHelper.AddLineToLog(messageResponse.Data);
        //                return data;
        //                //throw new Exception(messageResponse.Data);
        //            }
        //        }
        //    }
        //    catch (TimeoutException timeEx)
        //    {
        //        messageResponse.Data = timeEx.ToString();
        //        messageResponse.Status = "Failed";
        //        // Log("Error: '" + messageResponse.Data, "GetContentFromService");
        //        //return messageResponse;
        //        throw timeEx;
        //    }
        //    catch (Exception ex)
        //    {
        //        messageResponse.Data = ex.ToString();
        //        messageResponse.Status = "Failed";
        //        // Log("Error: '" + messageResponse.Data, "GetContentFromService");
        //        // return messageResponse;
        //        throw ex;
        //    }
        //}

        public static string PostContentToService(string url, Dictionary<string, string> headers, string documentJSON, string apiKey)
        {

            Console.Write(HttpMethod.Post.ToString() + "\t| " + url + "\t");
            try
            {
                using (HttpClient client = new HttpClient())
                {
                    StringContent strContent = new StringContent(documentJSON);
                    strContent.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.api+json");
                    client.DefaultRequestHeaders.Add("x-api-key", apiKey);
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
        public static string PostContentToServiceToken(string url, Dictionary<string, string> headers, string documentJSON, string token)
        {

            Console.Write(HttpMethod.Post.ToString() + "\t| " + url + "\t");
            try
            {
                using (HttpClient client = new HttpClient())
                {
                    StringContent strContent = new StringContent(documentJSON);
                    strContent.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.api+json");
                    client.DefaultRequestHeaders.Add("Authorization", $"Bearer {token}");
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
                        if (postDocument.StatusCode == System.Net.HttpStatusCode.PreconditionRequired)
                        {
                            postDocument = client.PostAsync(url, strContent).Result; if (postDocument.StatusCode == HttpStatusCode.OK || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Created || postDocument.StatusCode == HttpStatusCode.Accepted)
                            {
                                return postDocument.Content.ReadAsStringAsync().Result;

                            }
                            else
                            {
                                return postDocument.Content.ReadAsStringAsync().Result;
                                //throw new Exception(postDocument.Content.ReadAsStringAsync().Result);
                            }
                        }
                        else
                        {
                            throw new Exception(postDocument.Content.ReadAsStringAsync().Result);
                        }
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

        public static string makeWebApiCall(string action, HttpMethod httpMethod, string url, string apiKey, dynamic postData = null)
        {

            ServicePointManager.Expect100Continue = true;
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

            try
            {

                using (HttpClient client = new HttpClient())
                {
                    using (HttpRequestMessage request = new HttpRequestMessage(httpMethod, url))
                    {
                        Console.Write(httpMethod.ToString() + "\t| " + url + "\t");
                        request.Headers.Add("x-api-key", apiKey);
                        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                        if (postData != null)
                        {
                            request.Content = new StringContent(Newtonsoft.Json.JsonConvert.SerializeObject(postData), null, "application/vnd.api+json");
                        }

                        using (HttpResponseMessage response = client.SendAsync(request).Result)
                        {
                            Console.Write((int)response.StatusCode + "\n");

                            if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                            {
                                return response.Content.ReadAsStringAsync().Result;

                            }
                            else
                            {
                                throw new Exception(response.Content.ReadAsStringAsync().Result);
                            }
                        }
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



        //public static  FileHeaders  HeadServiceCall(string url, Dictionary<string, string> headers, string authValue , string authMethod)
        //{
        //    FileHeaders fileh = new FileHeaders();
        //    Console.Write("HEAD" + "\t| " + url + "\t");
        //    try
        //    {
        //        using (HttpClient client = new HttpClient())
        //        {

        //            HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(url);
        //            if (authMethod == "token")
        //                webRequest.Headers.Add("Authorization", $"Bearer {authValue}");
        //            else if (authMethod == "apikey")
        //                webRequest.Headers.Add("x-api-key", authValue);
        //            else if (authMethod == "cookie")
        //                webRequest.Headers.Add("Cookie", authValue);
        //            webRequest.ContentType = "application/vnd.api+json";

        //            webRequest.Method = "HEAD";

        //            foreach (string headerName in headers.Keys)
        //            {
        //                if (headerName.ToLower() != "content-type")
        //                {
        //                    webRequest.Headers.Add(headerName, headers[headerName]);
        //                }
        //            }
        //            Console.Write(HttpMethod.Get.ToString() + "\t| " + url + "\t");
        //            HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse();
        //            Console.Write((int)response.StatusCode + "\n");
        //            string result = string.Empty;
        //            if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
        //            {
        //                //return response.Headers["content-length"];
        //                string contentDisposition = response.Headers["Content-Disposition"] ?? "";
        //                string contentLength = response.Headers["Content-Length"] ?? "0";
        //                string contentType = response.Headers["Content-Type"] ?? "";

        //                string fileName = ExtractFileName(contentDisposition);
        //                fileh.contentLength = int.Parse(contentLength);
        //                fileh.contentType = contentType;
        //                fileh.fileName = fileName;
        //                return fileh;

        //            }
        //            else
        //            {

        //                throw new Exception(result);
        //            }
        //        }
        //    }
        //    catch (WebException ex) when (ex.Response is HttpWebResponse errorResponse)
        //    {
        //        if (errorResponse.StatusCode == HttpStatusCode.NotFound) // Special handling for 404
        //        {
        //            fileh.statusCode = HttpStatusCode.NotFound;
        //            return fileh;
        //        }
        //        else
        //        {
        //            throw ex;
        //        }
        //    }
        //    catch (TimeoutException timeEx)
        //    {

        //        throw timeEx;
        //    }
        //    catch (Exception ex)
        //    {

        //        throw ex;
        //    }
        //}

        public static byte[] getFileFromService(string url, Dictionary<string, string> headers, string apiKey)
        {

            byte[] data = null;
            Console.Write("Get" + "\t| " + url + "\t");
            try
            {
                using (HttpClient client = new HttpClient())
                {

                    HttpWebRequest webRequest = (HttpWebRequest)WebRequest.Create(url);
                    webRequest.Headers.Add("x-api-key", apiKey);
                    webRequest.ContentType = "application/vnd.api+json";

                    webRequest.Method = "GET";

                    foreach (string headerName in headers.Keys)
                    {
                        if (headerName.ToLower() != "content-type")
                        {
                            webRequest.Headers.Add(headerName, headers[headerName]);
                        }
                    }

                    HttpWebResponse response = (HttpWebResponse)webRequest.GetResponse();
                    Console.Write((int)response.StatusCode + "\n");

                    if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                    {
                        string result = string.Empty;

                        Stream stream = response.GetResponseStream();

                        using (MemoryStream ms = new MemoryStream()) // Specify the desired file path to save the PDF
                        {
                            stream.CopyTo(ms);
                            data = ms.ToArray();
                        }

                        return data;
                    }
                    else
                    {


                        throw new Exception("Error getting file from service");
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



        #endregion

        public static string makeWebApiCallToken(string action, HttpMethod httpMethod, string url, string token, dynamic postData = null)
        {

            ServicePointManager.Expect100Continue = true;
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

            try
            {

                using (HttpClient client = new HttpClient())
                {
                    using (HttpRequestMessage request = new HttpRequestMessage(httpMethod, url))
                    {
                        Console.Write(httpMethod.ToString() + "\t| " + url + "\t");
                        request.Headers.Add("Authorization", $"Bearer {token}");
                        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/vnd.api+json"));

                        if (postData != null)
                        {
                            request.Content = new StringContent(postData, null, "application/vnd.api+json");// new StringContent(Newtonsoft.Json.JsonConvert.SerializeObject(postData), null, "application/vnd.api+json");
                        }

                        using (HttpResponseMessage response = client.SendAsync(request).Result)
                        {
                            Console.Write((int)response.StatusCode + "\n");

                            if (response.StatusCode == HttpStatusCode.OK || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Created || response.StatusCode == HttpStatusCode.Accepted)
                            {
                                return response.Content.ReadAsStringAsync().Result;

                            }
                            else
                            {
                                return "error : " + response.Content.ReadAsStringAsync().Result;
                                throw new Exception(response.Content.ReadAsStringAsync().Result);
                            }
                        }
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

        static string ExtractFileName(string contentDisposition)
        {
            if (string.IsNullOrEmpty(contentDisposition))
                return null;

            string fileName = null;
            string fileNameStar = null;

            // Split by semicolon to process each part
            var parts = contentDisposition.Split(';');
            foreach (var part in parts)
            {
                var trimmedPart = part.Trim();

                // Check for filename
                if (trimmedPart.StartsWith("filename=", StringComparison.OrdinalIgnoreCase))
                {
                    fileName = trimmedPart.Substring("filename=".Length).Trim('"');
                }
                // Check for filename* (UTF-8 encoded)
                else if (trimmedPart.StartsWith("filename*=", StringComparison.OrdinalIgnoreCase))
                {
                    var encodedFileName = trimmedPart.Substring("filename*=".Length);
                    // Handle UTF-8 encoding
                    if (encodedFileName.StartsWith("utf-8''", StringComparison.OrdinalIgnoreCase))
                    {
                        fileNameStar = Uri.UnescapeDataString(encodedFileName.Substring("utf-8''".Length));
                    }
                }
            }

            // Prefer filename* if available, fallback to filename
            return fileNameStar ?? fileName;
        }

        internal static async Task<string> ReactivateUser(string? url, string? token, string userid)
        {
            try
            {
                Dictionary<string, string> headers1 = new()
                    {
                        { "content-type", "application/json" }

                    };
                // headers1.Add( "accept", "*/*" );
                using (HttpClient client = new HttpClient())
                {

                    client.DefaultRequestHeaders.Add("Authorization", "Bearer " + token);

                    foreach (string headerName in headers1.Keys)
                    {
                        switch (headerName)
                        {

                            case "accept":
                                client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue(headers1[headerName]));
                                break;
                            case "Cookie":
                                client.DefaultRequestHeaders.Add("Cookie", headers1[headerName]);
                                break;

                        }
                    }

                    HttpResponseMessage postDocument = client.PatchAsync(url + "/api/rest/v1.0/users/" + userid + "/reactivate", new StringContent(userid, null, "application/vnd.api+json")).Result;
                    Stream receiveStream = postDocument.Content.ReadAsStream();
                    StreamReader readStream = new StreamReader(receiveStream, Encoding.UTF8);
                    return readStream.ReadToEnd();


                }
            }

            catch (TimeoutException timeEx)
            {
                return timeEx.Message;
                //throw timeEx;
            }
            catch (Exception ex)
            {
                return ex.Message;
                //throw ex;
            }
        }


        public static Task<PolicyResult<HttpResponseMessage>> CloseEntity(HttpClient client,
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
                return client.PostAsync(BuildUrl(tenantBaseAddress, $"{SNBTransferTool.Utils.SignalsExternalEndPoints.Entities}/{entityId}/reviews/close", null), payload, ct);
            }, cancellationToken ?? CancellationToken.None);
        }
        public static string PatchProp(string url, Dictionary<string, string> headers, string documentJSON, string apiKey, string destToken)
        {

            try
            {


                using (HttpClient client = new HttpClient())
                {
                    StringContent strContent = new StringContent(documentJSON);
                    //StringContent strContent = new StringContent(documentJSON.Replace("'", "\""));
                    client.DefaultRequestHeaders.Clear();
                    if (apiKey != null)
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    }
                    else if (destToken != null)
                    {
                        client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                    }
                    //if (destToken != null)
                    //{
                    //    client.DefaultRequestHeaders.Add("Authorization", "Bearer " + destToken);
                    //}
                    //else if (apiKey != null)
                    //{
                    //    client.DefaultRequestHeaders.Add("x-api-key", apiKey);
                    //}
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

                    HttpResponseMessage postDocument = client.PatchAsync(url, strContent).Result;
                    Stream receiveStream = postDocument.Content.ReadAsStream();
                    StreamReader readStream = new StreamReader(receiveStream, Encoding.UTF8);
                    return readStream.ReadToEnd();


                }
            }
            catch (Exception ex)
            {
                return null;
            }
        }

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
        public static async Task<string> ReopenEntity(string tenant, string token, string apikey, string idTrg)
        {
            // string url = tenant + "api/rest/v1.0/entities/" + idTrg + "?force=true";
            string url = tenant + $"/{SNBTransferTool.Utils.SignalsExternalEndPoints.Entities}/{idTrg}/reviews/reopen";
            try
            {


                using (HttpClient client = new HttpClient())
                {
                    StringContent payload = new(BuildCloseEntityRequestBody("delete")!.ToJsonString(), Encoding.UTF8, SNBTransferTool.Utils.SignalsContentTypes.JSONAPI);
                    if (apikey == "")
                    {
                        client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    }
                    else
                    {
                        client.DefaultRequestHeaders.Add("x-api-key", apikey);

                    }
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
    }





    internal class RespMessage
    {
        public HttpStatusCode statusCode { get; set; }

        public string response { get; set; }
    }
}
