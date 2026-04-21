using ClosedXML.Excel;
using Common.Models;
using Common.Models.SQlite;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Office2010.Excel;
using DocumentFormat.OpenXml.Office2016.Drawing.Command;
using DocumentFormat.OpenXml.Vml.Office;
using HtmlAgilityPack;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Polly;
using Polly.Wrap;
using Serilog;
using Serilog.Sinks.RichTextBoxForms.Themes;
using ServiceCalls;
using SNBTransferTool.Models;
using SNBTransferTool.Utils;
using System;
using System.Data;
using System.Data.Entity.Core.Metadata.Edm;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection.Metadata.Ecma335;
using System.Security.Policy;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using static IronPython.Modules.PythonIterTools;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;

namespace SNBTransferTool.UI
{
    public partial class MainForm : Form
    {
        #region Constants

        private const int controlFileEmailColumnIndex = 1;
        private const int controlFileTransferOptionColumnIndex = 2;
        private const int controlFileSpecificJournalColumnIndex = 3;
        private const int controlFileSpecificExperimentColumnIndex = 4;
        private const int controlFileSpecificUserApiKeyColumnIndex = 5;

        private const string defaultDateFormat = "MMM-dd-yyyy";
        private const int ExperimentFieldsDataGridViewNameColumnIndex = 0;
        private const int ExperimentFieldsDataGridViewValueColumnIndex = 1;

        public static Dictionary<string, string?>? lstApiKeys = new Dictionary<string, string?>();

        #endregion

        #region Fields

        private readonly Guid instanceId;

        /// <summary>
        /// The instance of this task will control the execution of the async jobs.
        /// </summary>
        private Task? mainTask;

        /// <summary>
        /// .NET Cancellation token source instance. It is used to cancel .NET task running.
        /// The instance will be used by a multiple of lambda functions on the addin.
        /// </summary>
        private CancellationTokenSource? mainTaskCancellationSourceToken;

        #endregion

        #region Delegates

        private delegate object? GetControlValueCallBack(Control control);
        private delegate void SetControlTextCallBack(Control control, string text);
        private delegate void SetControlEnabledStateCallBack(Control control, bool isEnabled);

        #endregion

        #region Data Initialization

        public MainForm()
        {
            InitializeComponent();
            instanceId = Guid.NewGuid();
            this.Text = $"SNB Transfer Tool (Instance: {instanceId})";
        }

        #endregion

        #region Helper Methods


        private object? GetControlValue(Control control)
        {
            object? controlValue = null;

            if (control != null)
            {
                if (control.InvokeRequired)
                    controlValue = control.Invoke(new GetControlValueCallBack(GetControlValue), new object[] { control })!;
                else
                {
                    if (control is DateTimePicker picker)
                        controlValue = picker.Value.ToString(defaultDateFormat);
                    else if (control is ComboBox box)
                        controlValue = Convert.ToString(box.SelectedItem)!;
                    else if (control is CheckBox chk)
                        controlValue = chk.Checked;
                    else if (control is RadioButton radioButton)
                        controlValue = Convert.ToString(radioButton.Checked);
                    else if (control is TextBox && (control! as TextBox)!.Multiline)
                        controlValue = string.Join("','", (control as TextBox)!.Lines);
                    else if (control is DataGridView datagridView)
                    {
                        var fieldsDictionary = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        foreach (DataGridViewRow currentRow in datagridView.Rows)
                        {
                            string? currentFieldName = Convert.ToString(currentRow.Cells[ExperimentFieldsDataGridViewNameColumnIndex].Value);
                            string? currentFieldValue = Convert.ToString(currentRow.Cells[ExperimentFieldsDataGridViewValueColumnIndex].Value);

                            if (!string.IsNullOrEmpty(currentFieldName) && !string.IsNullOrEmpty(currentFieldValue))
                            {
                                if (fieldsDictionary.ContainsKey(currentFieldName))
                                    fieldsDictionary[currentFieldName] = currentFieldValue;
                                else
                                    fieldsDictionary.Add(currentFieldName, currentFieldValue);
                            }
                        }
                        controlValue = fieldsDictionary;
                    }
                    else
                        controlValue = control.Text;
                }
            }

            return controlValue;
        }





        private async Task ProcessTransferControlFile(CancellationToken ct)
        {
            Stopwatch stopwatchall = new Stopwatch();
            stopwatchall.Start();
            List<SNBUser> usersInvolvedInTransferOperation = [];
            List<List<string>> errors_log = new List<List<string>>();
            Dictionary<string, string> dctTemplatesTables = new Dictionary<string, string>();

            Dictionary<string, string> valuesTOReplace = new Dictionary<string, string>();

            Dictionary<string, string> dctTrackExpChildz = new Dictionary<string, string>();

            Dictionary<string, string> dctExpNameMap = new Dictionary<string, string>();
            Dictionary<string, string> dctExpDescMap = new Dictionary<string, string>();

            try
            {
                SetControlText(TransferProcessButton, "Stop Process");
                // Disable the settings controls while the transfer is running.
                SetControlEnabledState(BrowseControlFileButton, false);
                SetControlEnabledState(TemplateFieldsDataGridView, false);
                Dictionary<string, string> userzkeyz = new Dictionary<string, string>();
                bool skipCreateExisting = (bool)GetControlValue(chkSkipCreate);
                bool createEmptyExps = (bool)GetControlValue(chkCreateEmpty);
                string sourceTenantBaseAddress = GetControlValue(SourceTenantBaseUrlTextBox)!.ToString();
                string sourceTenantBearerToken = GetControlValue(SourceTenantBearerTokenTextBox)!.ToString();
                string targetTenantBaseAddress = GetControlValue(TargetTenantBaseUrlTextBox)!.ToString();
                string targetTenantBearerToken = GetControlValue(TargetTenantBearerTokenTextBox)!.ToString();
                bool addMissingObjects = (bool)GetControlValue(chkAddMissing);
                bool overwriteExperiments = (bool)GetControlValue(chkOverwrite);
                bool skipLinks = (bool)GetControlValue(chkSkipLinks);
                bool trashAndRecreate = (bool)GetControlValue(chkTrashRecreate);
                bool addHistory = (bool)GetControlValue(chkAddHistory);



                DataTable odtTablesReplace = new DataTable();

                DataTable odtListsReplace = new DataTable();
                string[] expnamesmap = File.ReadAllLines(@"C:\temp\solvias\expnamesmap.csv");
                string[] expdescsmap = File.ReadAllLines(@"C:\temp\solvias\expdescsmap.csv");
                string[] tablestoreplace = File.ReadAllLines(@"C:\temp\solvias\TableValuesToReplace.csv");
                string[] liststoreplace = File.ReadAllLines(@"C:\temp\solvias\ListValuesToReplace.csv");

                foreach(string s in expnamesmap)
                {
                    var split = s.Split(',');
                    dctExpNameMap.Add(split[1], split[0]);
                }
                foreach (string s in expdescsmap)
                {
                    var split = s.Split(',');
                    dctExpDescMap.Add(split[0], split[1]);
                }
                for (int i = 0; i < tablestoreplace.Count(); i++)
                {
                    var s = tablestoreplace[i].Split(',');
                    if (i == 0)
                    {
                        odtTablesReplace.Columns.Add(s[0]);
                        odtTablesReplace.Columns.Add(s[1]);
                        odtTablesReplace.Columns.Add(s[2]);
                        odtTablesReplace.Columns.Add(s[3]);
                        odtTablesReplace.Columns.Add(s[4]);
                    }
                    else
                    {
                        DataRow dr = odtTablesReplace.NewRow();
                        dr[0] = s[0];
                        dr[1] = s[1];
                        dr[2] = s[2];
                        dr[3] = s[3];
                        dr[4] = s[4];
                        odtTablesReplace.Rows.Add(dr);
                    }

                }
                for (int i = 0; i < liststoreplace.Count(); i++)
                {
                    var s = liststoreplace[i].Split(',');
                    if (i == 0)
                    {
                        odtListsReplace.Columns.Add(s[0]);
                        odtListsReplace.Columns.Add(s[1]);
                        odtListsReplace.Columns.Add(s[2]);
                        odtListsReplace.Columns.Add(s[3]); odtListsReplace.Columns.Add(s[4]);
                    }
                    else
                    {

                        try
                        {
                            if (s.Length < 4)
                            {
                                continue;
                            }
                            DataRow dr = odtListsReplace.NewRow();
                            dr[0] = s[0];
                            dr[1] = s[1];
                            dr[2] = s[2];
                            dr[3] = s[3];
                            dr[4] = s[4];
                            odtListsReplace.Rows.Add(dr);
                        }
                        catch (Exception ex)
                        {

                        }

                    }

                }


                string dbfilePath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ExperimentsMetadata.db");


                SignalsClientService signalsServiceProxy = SignalsClientService.GetInstance(instanceId: instanceId,
                                                                       sourceTenantBaseAddress: GetControlValue(SourceTenantBaseUrlTextBox)!.ToString(),
                                                                       sourceTenantBearerToken: GetControlValue(SourceTenantBearerTokenTextBox)!.ToString(),
                                                                       targetTenantBaseAddress: GetControlValue(TargetTenantBaseUrlTextBox)!.ToString(),
                                                                       targetTenantBearerToken: GetControlValue(TargetTenantBearerTokenTextBox)!.ToString(),
                                                                       cancellationTokenSource: ct);

                usersInvolvedInTransferOperation.Clear();

                Log.Information(new string('#', 100));
                Log.Information("Transfer Process Started!");
                string excelExperimentsFile = GetControlValue(ControlFileTextBox)!.ToString();
                var wb = new XLWorkbook(excelExperimentsFile);
                var ws = wb.Worksheet(1);
                // Look for the first row used
                var headerRowUsed = ws.FirstRowUsed();
                if (headerRowUsed == null)
                {
                    Log.Warning("Control file is empty");
                    return;
                }


                //in case of empty experiments creation gather apikeys of users
                //if (createEmptyExps)
                //{
                Dictionary<string, string> dctHeaders11 = new()
                {
                    { "content-type", "application/vnd.api+json" }
                                    };
                var responseUsersApikeys = ServiceCalls.ServiceCalls.GetContentFromService(signalsServiceProxy.TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", dctHeaders11, signalsServiceProxy.TargetTenantBearerToken, "token");

                responseUsersApikeys = await handleAPIErrors(null,responseUsersApikeys, signalsServiceProxy.TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", targetTenantBearerToken, null);

                //if (responseUsersApikeys == null || responseUsersApikeys.response.Contains("The SSL connection could not be established, see inner exception") || responseUsersApikeys.response.Contains("Gateway Timeout"))
                //{
                //    Thread.Sleep(3000);
                //    responseUsersApikeys = ServiceCalls.ServiceCalls.GetContentFromService(signalsServiceProxy.TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", dctHeaders11, signalsServiceProxy.TargetTenantBearerToken, "token");
                //}
                //var responseUsersApikeys = SignalsClientService.GetApiRequestAsync(signalsServiceProxy.TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", signalsServiceProxy.TargetTenantBearerToken);
                //var responseUsersApikeys = SignalsClientService.GetApiRequestApikeyAsync(signalsServiceProxy.TargetTenantBaseAddress + "/api/v1.0/settings/tenant/apikey", "4bXChCiQcZK+jE9OcT2IGjyUcvSar9obI6YAHGlfJctRCsak0cFdv2gx2CJGiCkwy2FfKg==");
                JArray jarrUsersApikeys = JArray.Parse(responseUsersApikeys.response);
                foreach (var userkey in jarrUsersApikeys)
                {
                    if (userkey["userName"].ToString() == "justa.user@merckgroup.com")
                    { continue; }
                    if (userzkeyz.ContainsKey(userkey["userName"].ToString()) == false)
                        userzkeyz.Add(userkey["userName"].ToString(), userkey["apikey"].ToString());

                }
                //}

                //get all table/grid templates from tenant to be used later
                string querytablestemplates = "{   \"query\": {     \"$and\": [       {         \"$match\": {           \"field\": \"type\",           \"value\": \"grid\",           \"mode\": \"keyword\"         }       },       {         \"$match\": {           \"field\": \"isTemplate\",           \"value\": true         }       }     ]   },   \"options\": {     \"sort\": {       \"modifiedAt\": \"desc\"     }   } }";
                var templatesTables = ServiceCalls.ServiceCalls.PostContentToServiceToken(sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=name&source=SN", new Dictionary<string, string>(), querytablestemplates, sourceTenantBearerToken);
                var respHandle = await handleAPIErrors(templatesTables, null, sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=name&source=SN", targetTenantBearerToken, querytablestemplates);
                querytablestemplates = respHandle.response;
                //if (templatesTables == null || templatesTables.Contains("The SSL connection could not be established, see inner exception") || templatesTables.Contains("Gateway Timeout"))
                //{
                //    Thread.Sleep(3000);
                //    templatesTables = ServiceCalls.ServiceCalls.PostContentToServiceToken(sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=name&source=SN", new Dictionary<string, string>(), querytablestemplates, sourceTenantBearerToken);
                //}
                JObject responsetemplatesTables = JObject.Parse(templatesTables);

                List<JToken> temps = responsetemplatesTables["data"].Children().ToList();
                foreach (var temp in temps)
                {
                    if (dctTemplatesTables.ContainsKey(temp["attributes"]["name"].ToString()))
                    {
                        continue;
                    }
                    dctTemplatesTables.Add(temp["attributes"]["name"].ToString(), temp["id"].ToString());
                }

                int experiment_count = 0;
                // Now we get the data.
                var dataRow = headerRowUsed.RowBelow();
                string currentTransferOption = string.Empty;
                string currentSpecificJournal = string.Empty;
                // Get all categories
                while (!dataRow.Cell(controlFileEmailColumnIndex).IsEmpty())
                {

                    string experiments_progress = $"({experiment_count})";
                    ct.ThrowIfCancellationRequested();
                    string currentUserEmail = dataRow.Cell(controlFileEmailColumnIndex).GetString();
                    currentTransferOption = dataRow.Cell(controlFileTransferOptionColumnIndex).GetString();
                    currentSpecificJournal = dataRow.Cell(controlFileSpecificJournalColumnIndex).GetString();
                    string currentSpecificExperiment = dataRow.Cell(controlFileSpecificExperimentColumnIndex).GetString();
                    string currentSpecificApiKey = dataRow.Cell(controlFileSpecificUserApiKeyColumnIndex) != null ? dataRow.Cell(controlFileSpecificUserApiKeyColumnIndex).GetString() : "";
                    bool isTemplate = dataRow.Cell("5").GetString() != null && dataRow.Cell("5").GetString() != "" ? Convert.ToBoolean(dataRow.Cell("5").GetString()) : false;
                    if (!string.IsNullOrEmpty(currentSpecificApiKey) && !lstApiKeys.ContainsKey(currentUserEmail))
                        lstApiKeys.Add(currentUserEmail, currentSpecificApiKey);
                    Log.Information("Started creating " + currentSpecificExperiment);
                    SNBUser currentUser = null;
                    SNBExperiment currentExperiment = null;
                    SNBUser? currentSignalsUser = usersInvolvedInTransferOperation.Find(x => string.Equals(x.Email, currentUserEmail, StringComparison.OrdinalIgnoreCase));
                    currentSignalsUser ??= await signalsServiceProxy.GetUserAsync(currentUserEmail);
                    //GetExperiment from archive
                    int total = 1;
                    string query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"name\",\"as\":\"text\",\"value\":\"" + currentSpecificExperiment + "\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}}]},\"options\":{\"offset\":0,\"limit\":20,\"stop-after-items\":1000000,\"sort\":{\"modifiedAt\":\"desc\"}}}";


                    var searchResponse = ServiceCalls.ServiceCalls.PostContentToServiceToken(sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&source=CONNECTED", new Dictionary<string, string>(), query, sourceTenantBearerToken);

                      respHandle = await handleAPIErrors(searchResponse, null, sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&source=CONNECTED", targetTenantBearerToken, query);
                    searchResponse = respHandle.response;

                    //if (searchResponse == null || searchResponse.Contains("The SSL connection could not be established, see inner exception") || searchResponse.Contains("Gateway Timeout"))
                    //{
                    //    Thread.Sleep(3000);
                    //    searchResponse = ServiceCalls.ServiceCalls.PostContentToServiceToken(sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&source=CONNECTED", new Dictionary<string, string>(), query, sourceTenantBearerToken);
                    //}
                    //if (searchResponse == null || searchResponse.Contains("The SSL connection could not be established, see inner exception") || searchResponse.Contains("Gateway Timeout"))
                    //{
                    //    Thread.Sleep(3000);
                    //    searchResponse = ServiceCalls.ServiceCalls.PostContentToServiceToken(sourceTenantBaseAddress + "/api/rest/v1.0/entities/search?page%5Boffset%5D=0&page%5Blimit%5D=100&source=CONNECTED", new Dictionary<string, string>(), query, sourceTenantBearerToken);
                    //}
                    JObject responseObj = JObject.Parse(searchResponse);

                    if (total == 1)
                    {
                        total = Int32.Parse(responseObj["meta"]["total"].ToString());
                    }
                    Dictionary<string, string> dctValues = new Dictionary<string, string>();
                    List<JToken> expTokens = responseObj["data"].Children().ToList();
                    if (expTokens.Count > 0)
                    {
                        var exp = expTokens[0];
                        string expId = exp["id"].ToString();
                        var expResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + expId, dctHeaders11, sourceTenantBearerToken, "token");


                        expResponse = await handleAPIErrors(null, expResponse, sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + expId, targetTenantBearerToken, null);



                        //if (expResponse == null || expResponse.response.Contains("The SSL connection could not be established, see inner exception") || expResponse.response.Contains("Gateway Timeout"))
                        //{
                        //    Thread.Sleep(3000);
                        //    expResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + expId, dctHeaders11, sourceTenantBearerToken, "token");
                        //}
                        JObject expResponseObj = JObject.Parse(expResponse.response);

                        var postResponseFields = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + expId, dctHeaders11, sourceTenantBearerToken, "token");
                        postResponseFields = await handleAPIErrors(null, postResponseFields, sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + expId, targetTenantBearerToken, null);


                        //if (postResponseFields == null || postResponseFields.response.Contains("The SSL connection could not be established, see inner exception") || postResponseFields.response.Contains("Gateway Timeout"))
                        //{
                        //    Thread.Sleep(3000);
                        //    postResponseFields = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + expId, dctHeaders11, sourceTenantBearerToken, "token");
                        //}
                        string fields = "";
                        JObject responseObjFields = JObject.Parse(postResponseFields.response);


                        using var doc = JsonDocument.Parse(responseObjFields["data"]["attributes"]["fields"].ToString());
                        var root = doc.RootElement;

                        var pairs = new List<string>();
                        string libraryId = "";
                        foreach (var property in root.EnumerateObject())
                        {
                            if (property.Value.TryGetProperty("value", out var valueProp))
                            {
                                string key = property.Name;
                                string value = valueProp.ToString();
                                if (key != "Project" && key.ToLower() != "classification")
                                { continue; }

                                //if(key.ToLower().Contains("library id"))
                                //{
                                //    libraryId = value;
                                //}
                                // Escape quotes if needed
                                value = value.Replace("\"", "\\\"");

                                pairs.Add($"\"{key}\":\"{value}\"");
                            }
                        }

                        fields = string.Join(",", pairs);

                        dctValues = new Dictionary<string, string>()
                            {
                                { "ID", expId },
                                { "Name", exp["attributes"]["name"] != null ? exp["attributes"]["name"].ToString() : "" },
                                { "Collection_type",((Newtonsoft.Json.Linq.JValue)(responseObjFields["data"]["attributes"]["fields"]["Collection Type"] as JObject).GetValue("value")).Value.ToString()},
                                { "Owner",((Newtonsoft.Json.Linq.JValue)(responseObjFields["data"]["attributes"]["fields"]["Created By"] as JObject).GetValue("value")).Value.ToString()},
                                { "Created", exp["attributes"]["createdAt"] != null ? exp["attributes"]["createdAt"].ToString() : "" },
                                { "Modified", exp["attributes"]["modifiedAt"] != null ? exp["attributes"]["modifiedAt"].ToString() : "" },
                             { "Ancestors",fields != null ? fields : "" },//   { "Ancestors",exp["attributes"]["tags"].ToString() != null ? exp["attributes"]["tags"].ToString() : "" },//
                                { "Moved", "0" },
                                { "Indexed", "0" },
                                { "Error", "" }
                            };

                     
                        //}


                        //var sqliteResponse = CommonNew.SqliteDataAccess.AddRow(dbfilePath, "Experiments", dctValues);
                        //if (sqliteResponse.Status == Constants.StatusCompleted)
                        //{
                        JsonObject SourceTenantAttributes = new JsonObject()
                        {
                            ["eid"] = dctValues["ID"],
                            ["type"] = dctValues["Collection_type"],
                            ["name"] = dctValues["Name"],
                            ["fields"] = dctValues["Ancestors"]
                        }; JsonObject TargetTenantAttributes = new JsonObject()
                        {
                            //["eid"] = targetEid,
                            ["type"] = dctValues["Collection_type"],
                            ["name"] = dctValues["Name"],
                            ["fields"] = dctValues["Ancestors"]
                        };
                        if(dctValues["Collection_type"].Contains("SOL Production"))
                        {
                            dataRow = dataRow.RowBelow();
                            continue;
                        }
                        var template = await signalsServiceProxy.GetTemplateMetadataByNameAsync(dctValues["Collection_type"] + "_template", "experiment");

                        int childTotal = 0; int childCount = 0; int addedExpsCount = 0; int count = 0;

                        try
                        {

                            SNBExperiment archiveSNBExp = SNBExperiment.CreateExperiment(currentSignalsUser, SourceTenantAttributes, TargetTenantAttributes);
                            string newname = dctExpNameMap[currentSpecificExperiment];
                            try
                            {
                                libraryId = dctExpDescMap[currentSpecificExperiment];
                            }
                            catch (Exception ex)
                            {

                            }
                            if (libraryId == "")
                            {
                                libraryId = dctValues["Name"];
                            }



                            // fields.Replace(fields.Substring(fields.IndexOf("\"Collection Type\":")).Split(',')[0] + ",", "").Replace("{\"value\":\"","").Replace("\"}","").Replace("\"]}","")
                            string jsonexp = "{   \"data\": {     \"type\": \"experiment\",     \"attributes\": {       \"name\": \"" + newname + "\",\"description\":\""+ libraryId + "\"  ," + fields + "       },     \"relationships\": {       \"ancestors\": {         \"data\": [           {             \"type\": \"journal\",             \"id\": \"journal:8e7c0b32-1065-4ad1-9b77-221b5e6b3324\"           }         ]       },       \"template\": {         \"data\": {           \"type\": \"experiment\",           \"id\": \"" + template.TargetTenantUniqueIdentifier + "\"         }       }     }   } }";
                            var createEntityInTargetTenant = ServiceCalls.ServiceCalls.PostContentToServiceToken(signalsServiceProxy.TargetTenantBaseAddress + "/api/rest/v1.0/entities?force=true", new Dictionary<string, string>(), jsonexp, signalsServiceProxy.TargetTenantBearerToken);
                            if (createEntityInTargetTenant.Contains("A cloned item cannot have the same name as an existing item of same type in same location"))
                            {
                                dataRow = dataRow.RowBelow();

                                Log.Information("Experiment already exists : " + currentSpecificExperiment);
                                continue;
                            }
                            respHandle = await handleAPIErrors(createEntityInTargetTenant, null, signalsServiceProxy.TargetTenantBaseAddress + "/api/rest/v1.0/entities?force=true", targetTenantBearerToken, jsonexp);
                            createEntityInTargetTenant = respHandle.response;

                            //if (createEntityInTargetTenant == null || createEntityInTargetTenant.Contains("The SSL connection could not be established"))
                            //{
                            //    createEntityInTargetTenant = ServiceCalls.ServiceCalls.PostContentToServiceToken(signalsServiceProxy.TargetTenantBaseAddress + "/api/rest/v1.0/entities?force=true", new Dictionary<string, string>(), jsonexp, signalsServiceProxy.TargetTenantBearerToken);
                            //}
                            JObject newExp = JObject.Parse(createEntityInTargetTenant);


                            addedExpsCount = addedExpsCount + 1;

                            string targetEid = newExp["data"]["attributes"]["eid"].ToString();


                            //cache target pages
                            List<string> dctSourcePagesAddedToTarget = new List<string>();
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
                            //name + source eid
                            Dictionary<string, string> childrenIndexes = new Dictionary<string, string>();
                            List<string> listPageChildzIndexes = new List<string>();
                            List<string> listSrcPages = new List<string>();

                            //add empty pages to keep the same structure
                            string pagesJsonStr = "";
                            try
                            {
                                pagesJsonStr = await signalsServiceProxy.GetPageAsync(sourceTenantBaseAddress, sourceTenantBearerToken, expId);
                                JsonNode jsonPages = JsonNode.Parse(pagesJsonStr);
                                string pagesTrgJson = await signalsServiceProxy.GetPageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid);
                                JsonNode jsonNodeTrgPages = JsonNode.Parse(pagesTrgJson);
                                var listTrgPages = jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["name"].ToString()).ToList();
                                targetPages = listTrgPages;
                                bool exist1 = false;
                                string maintargetpage = targetPages[0];
                                var lst = jsonPages["data"].AsArray().ToList().Where(x => x["attributes"]["name"].ToString() == listTrgPages[0]).ToList();
                                string pageslayout = "{\"pages\":[";//],\"elements\":[]}";
                                foreach (JsonObject srcpage in jsonPages["data"].AsArray())
                                {
                                    string pageName = srcpage["attributes"]["name"].ToString();
                                    if (maintargetpage == pageName)
                                    {
                                        exist1 = true;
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
                                            string newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageName, index);
                                            JObject trgpage = JObject.Parse(newPage);

                                            string trgPageId = trgpage["data"]["attributes"]["id"].ToString();

                                            dctTargetPageIdIndex.Add(trgPageId, index.ToString());
                                            dctTargetPageIdNames.Add(trgPageId, pageName);
                                            dctTargetPageNameIndexId.Add(pageName + "###" + index.ToString(), trgPageId);
                                            dctSourcePagesAddedToTarget.Add(id);
                                            //add this page then delete the next additional page
                                            if (!exist1)
                                            {
                                                Dictionary<string, string> dctHeaders = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
                                                try
                                                {
                                                    var del = ServiceCalls.ServiceCalls.DeleteMaterialRow(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/layout/pages/" + jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["id"].ToString()).ToList()[0] + "?force=true", dctHeaders, targetTenantBearerToken, "token");
                                                }
                                                catch { }
                                            }
                                        }
                                        //string newPage = await CreatePageAsync(TargetTenantBaseAddress, TargetTenantBearerToken, entity.TargetTenantAttributes["eid"].ToString(), pageName, index);
                                        //JObject trgpage = JObject.Parse(newPage);

                                        //string trgPageId = trgpage["data"]["attributes"]["id"].ToString();
                                        //pageslayout = pageslayout + ",{\"id\":\"" + trgPageId + "\",\"name\":\"" + pageName + "\",\"elements\":[]}";
                                        //{\"id\":\"experiment:d341d050-195f-4d6d-ae92-ef9e8c88c957\",\"name\":\"Header\",\"elements\":[]}
                                        //dctTargetPageIdIndex.Add(trgPageId, index.ToString());
                                        //dctTargetPageIdNames.Add(trgPageId, pageName);
                                        //dctTargetPageNameIndexId.Add(pageName + "###"+ index.ToString(), trgPageId);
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
                                        dctSourcePagesAddedToTarget.Add(id);
                                        pageslayout = pageslayout + "{\"id\":\"" + trgPageId + "\",\"name\":\"" + pageName + "\",\"elements\":[]}";
                                    }
                                }
                                if (!exist1)
                                {
                                    Dictionary<string, string> dctHeaders = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
                                    try
                                    {
                                        var del = ServiceCalls.ServiceCalls.DeleteMaterialRow(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/layout/pages/" + jsonNodeTrgPages["data"].AsArray().Select(x => x["attributes"]["id"].ToString()).ToList()[0] + "?force=true", dctHeaders, targetTenantBearerToken, "token");
                                    }
                                    catch { }
                                }


                                //end add empty pages



                                count++;
                                int childOffset = 0;
                                int childlimit = 100;
                                bool exitloop = false;

                                bool processContainerPage = false;

                                while (!exitloop)
                                {


                                    //Get exp Children

                                    var getResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + dctValues["ID"] + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString() + "&order=layout", dctHeaders11, sourceTenantBearerToken, "token");

                                    getResponse = await handleAPIErrors(null, getResponse, sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + dctValues["ID"] + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString() + "&order=layout", targetTenantBearerToken, null);


                                    //if (getResponse == null || getResponse.response.Contains("The SSL connection could not be established, see inner exception") || getResponse.response.Contains("Gateway Timeout"))
                                    //{
                                    //    Thread.Sleep(3000);
                                    //    getResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + dctValues["ID"] + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString() + "&order=layout", dctHeaders11, sourceTenantBearerToken, "token");
                                    //}
                                    JObject GetResponseObj = JObject.Parse(getResponse.response);
                                    childTotal += GetResponseObj["data"].Children().Count();
                                    var childrn = GetResponseObj["data"].Children().ToList<JToken>();
                                    if (childrn.Count() == 0)
                                    {
                                        exitloop = true;
                                    }
                                    foreach (var child in GetResponseObj["data"].Children())
                                    {
                                        Dictionary<string, string> dctChildValues = new Dictionary<string, string>()
                                                        {
                                                            { "ID", child["id"].ToString() },
                                                            { "JsonID", child["id"].ToString().Substring(0, child["id"].ToString().LastIndexOf(":")).Substring(child["id"].ToString().IndexOf(':') + 1) },
                                                            { "ExpID", dctValues["ID"] },
                                                            { "Name", child["attributes"]["name"].ToString() },
                                                            { "Data_Type", child["attributes"]["type"].ToString() },
                                                            { "Data", sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + child["id"].ToString() + "/export" },
                                                            { "Child_History", Endpoints.EntitiesSearchEndpoint + child["id"].ToString() + "/history?depth=-1&page%5Boffset%5D=0&page%5Blimit%5D=100" },
                                                            { "Active", child["attributes"]["state"].ToString() },
                                                            { "Moved", "0" },
                                                            { "Error", "" },
                                                        };


                                        int countofmatches = childrenIndexes.Where(x => x.Key.StartsWith(dctChildValues["Name"])).ToList().Count;
                                        if (countofmatches > 0)
                                        {
                                            string name = dctChildValues["Name"];
                                            dctChildValues["Name"] = name + "_" + countofmatches.ToString();
                                            int newSuffix = countofmatches;
                                            countofmatches = childrenIndexes.Where(x => x.Key.StartsWith(dctChildValues["Name"])).ToList().Count;
                                            while (countofmatches > 0)
                                            {
                                                newSuffix = newSuffix + 1;
                                                dctChildValues["Name"] = name + "_" + newSuffix;
                                                countofmatches = childrenIndexes.Where(x => x.Key.StartsWith(dctChildValues["Name"])).ToList().Count;
                                            }
                                        }
                                        Log.Information("Started creating child " + dctChildValues["Name"]);



                                        RespMessage childLocationData = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/layout/location", dctHeaders11, sourceTenantBearerToken, "token");

                                        childLocationData = await handleAPIErrors(null, childLocationData, sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/layout/location", targetTenantBearerToken, null);


                                        JObject jsonChildLocation = JObject.Parse(childLocationData.response);
                                        string pageidSrc = jsonChildLocation["data"]["attributes"]["pageId"].ToString();
                                        string pageNameSrc = jsonChildLocation["data"]["attributes"]["pageName"].ToString();
                                        string pageIndexSrc = jsonChildLocation["data"]["attributes"]["index"].ToString();
                                        dctSourcePageIdIndex.TryGetValue(pageidSrc, out pageIndexSrc);
                                        string trgPageId = "";

                                        var listControlPageIndex = dctTargetPageNameIndexId.Where(x => x.Key.EndsWith("###" + pageIndexSrc)).ToList();
                                        var listControlPageExist = dctTargetPageNameIndexId.Where(x => x.Value == pageidSrc).ToList();
                                        if (listControlPageIndex.Count > 0 && pageIndexSrc != "0" && !dctTargetPageNameIndexId.ContainsKey(pageNameSrc + "###" + pageIndexSrc) && !dctSourcePagesAddedToTarget.Contains(pageidSrc))
                                        {
                                            pageIndexSrc = (Convert.ToInt32(dctTargetPageNameIndexId.Last().Key.Split(new string[] { "###" }, StringSplitOptions.RemoveEmptyEntries)[1]) + 1).ToString();
                                        }
                                        if (dctSourcePagesAddedToTarget.Contains(pageidSrc))
                                        {
                                            pageIndexSrc = (Convert.ToInt32(dctTargetPageNameIndexId.Last().Key.Split(new string[] { "###" }, StringSplitOptions.RemoveEmptyEntries)[1])).ToString();

                                        }


                                        if (!dctTargetPageNameIndexId.ContainsKey(pageNameSrc + "###" + pageIndexSrc))
                                        {
                                            while (dctTargetPageNameIndexId.Count < Convert.ToInt32(pageIndexSrc))
                                            {
                                                string emptypageindex = dctTargetPageNameIndexId.Count.ToString();
                                                string emptypagename = dctSourcePageIdNames[dctSourcePageIdIndex.Keys.ToList()[Convert.ToInt32(emptypageindex)]];
                                                string emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
                                                if (emptyPage.Contains("error"))
                                                {
                                                    Thread.Sleep(3000);
                                                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
                                                }
                                                if (emptyPage.Contains("error"))
                                                {
                                                    Thread.Sleep(3000);
                                                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
                                                }
                                                if (emptyPage.Contains("error"))
                                                {
                                                    Thread.Sleep(3000);
                                                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
                                                }
                                                if (emptyPage.Contains("error"))
                                                {
                                                    Thread.Sleep(3000);
                                                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
                                                }
                                                if (emptyPage.Contains("error"))
                                                {
                                                    Thread.Sleep(3000);
                                                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
                                                }
                                                JObject trgpageempty = JObject.Parse(emptyPage);

                                                trgPageId = trgpageempty["data"]["attributes"]["id"].ToString();


                                                dctTargetPageIdIndex.Add(trgPageId, trgpageempty["data"]["attributes"]["index"].ToString());
                                                dctTargetPageIdNames.Add(trgPageId, emptypagename);
                                                dctTargetPageNameIndexId.Add(emptypagename + "###" + emptypageindex, trgPageId);
                                                dctSourcePagesAddedToTarget.Add(pageidSrc);
                                            }
                                            string newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
                                            if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                            {
                                                Thread.Sleep(3000);
                                                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
                                            }
                                            if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                            {
                                                Thread.Sleep(3000);
                                                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
                                            }
                                            if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                            {
                                                Thread.Sleep(3000);
                                                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
                                            }
                                            if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                            {
                                                Thread.Sleep(3000);
                                                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
                                            }
                                            if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                            {
                                                Thread.Sleep(3000);
                                                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
                                            }

                                            JObject trgpage = JObject.Parse(newPage);

                                            trgPageId = trgpage["data"]["attributes"]["id"].ToString();


                                            dctTargetPageIdIndex.Add(trgPageId, trgpage["data"]["attributes"]["index"].ToString());
                                            dctTargetPageIdNames.Add(trgPageId, pageNameSrc);
                                            dctTargetPageNameIndexId.Add(pageNameSrc + "###" + pageIndexSrc, trgPageId);
                                            dctSourcePagesAddedToTarget.Add(pageidSrc);

                                        }
                                        if (trgPageId == "")
                                        {
                                            dctTargetPageNameIndexId.TryGetValue(pageNameSrc + "###" + pageIndexSrc, out trgPageId);
                                        }

                                        string srcChildIndex = await signalsServiceProxy.GetLocationIndexAsync(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues["ID"]);
                                        if (srcChildIndex == null || srcChildIndex.Contains("The SSL connection could not be established") || srcChildIndex.Contains("Gateway Timeout"))
                                        {
                                            srcChildIndex = await signalsServiceProxy.GetLocationIndexAsync(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues["ID"]);
                                        }
                                        JsonNode jsonChildIndexNode = JsonNode.Parse(srcChildIndex);
                                        string childIndex = jsonChildIndexNode["data"]["attributes"]["index"].ToString();
                                        if (!childrenIndexes.ContainsKey(dctChildValues["Name"] + "_" + dctChildValues["ID"]))
                                        {
                                            childrenIndexes.Add(dctChildValues["Name"] + "_" + dctChildValues["ID"], childIndex);
                                        }
                                        if (!listPageChildzIndexes.Contains(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc))
                                        {
                                            listPageChildzIndexes.Add(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc);
                                        }
                                        if (!dctChildNameIndex.ContainsKey(dctChildValues["Name"] + "_" + dctChildValues["ID"]))
                                        {
                                            dctChildNameIndex.Add(dctChildValues["Name"] + "_" + dctChildValues["ID"], childIndex);
                                        }
                                        if (!dctChildNamePage.ContainsKey(dctChildValues["Name"] + "_" + dctChildValues["ID"]))
                                        {
                                            dctChildNamePage.Add(dctChildValues["Name"] + "_" + dctChildValues["ID"], trgPageId);
                                        }

                                        Dictionary<string, string> dctHeaders111 = new()
                {
                    {  "content-type", "application/octet-stream" }
                                    };

                                        //Export exp child

                                        string getURL = sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export";
                                        Common.Models.MessageResponse getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(getURL, dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                        //if (child["attributes"]["type"].ToString() == "chemicalDrawing")
                                        //{
                                        //    getURL = getURL + "?format=cdxml";
                                        //}
                                        if (getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                        {
                                            getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(getURL, dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                        }
                                        if (getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                        {
                                            getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(getURL, dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                        }
                                        if (getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                        {
                                            getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(getURL, dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                        }

                                        //getResponse = ServiceCalls.GetStreamFromService(sourceURL + "/api/rest/v1.0/entities/" + child.ID + "/export", dctHeaders, sourceKey, isText, null);
                                        string md5Hash = "";
                                        string data = "";
                                        string ext = "";
                                        //check if uploadrescource
                                        //special huge files require other fetching api url

                                        //in some cases we require to get the file from contents api
                                        if (getChildResponse.Status == Constants.StatusFailed)
                                        {
                                            string type = "";
                                            if (dctChildValues["ID"].StartsWith("uploadedResource:"))
                                            {
                                                type = "uploadedResource:";
                                            }
                                            else if (dctChildValues["ID"].StartsWith("imageResource:"))
                                            {
                                                type = "imageResource:";
                                            }
                                            if (type != "")
                                            {
                                                getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/v1.0/entities/contents/" + dctChildValues["ID"] + "/" + dctChildValues["ID"].Replace(type, "").Replace(":eln", "") + ":0/0/contents/" + pageNameSrc + "-" + dctChildValues["Name"], dctHeaders11, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                                                if (getChildResponse.Status == Constants.StatusFailed)
                                                {
                                                    string fname = Uri.EscapeDataString((pageNameSrc + "-" + dctChildValues["Name"]).Replace(" / ", "_"));

                                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/v1.0/entities/contents/" + dctChildValues["ID"] + "/" + dctChildValues["ID"].Replace(type, "").Replace(":eln", "") + ":0/0/contents/" + fname, dctHeaders11, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                                                }
                                            }
                                        }



                                        //If Failed, get from fix folder
                                        if (getChildResponse.Status == Constants.StatusFailed)
                                        {



                                        }
                                        //If child exported successfully
                                        else if (getChildResponse.Status == Constants.StatusCompleted)
                                        {
                                            string index = "";
                                            if (dctChildNamePage != null)
                                            {
                                                trgPageId = dctChildNamePage[dctChildValues["Name"] + "_" + dctChildValues["ID"]];
                                            }
                                            if (dctTargetPageIdNames != null)
                                            {
                                                index = dctChildNameIndex[dctChildValues["Name"] + "_" + dctChildValues["ID"]];
                                            }
                                            string tempFilePath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), dctChildValues["ID"].Replace(":", "").Replace("-", "") + ext);
                                            if (child["attributes"]["type"].ToString() == "viewonly" || child["attributes"]["type"].ToString() == "excel" || child["attributes"]["type"].ToString() == "pdf" || child["attributes"]["type"].ToString() == "imageResource" || child["attributes"]["type"].ToString() == "uploadedResource" || child["attributes"]["type"].ToString() == "presentation")
                                            {

                                                try
                                                {

                                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;


                                                    if (getChildResponse == null || getChildResponse.Data.Contains("The SSL connection could not be established, see inner exception") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;

                                                    }

                                                    if (getChildResponse == null || getChildResponse.Data.Contains("The SSL connection could not be established, see inner exception") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;

                                                    }

                                                    //get mime type
                                                    string contentType = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
                                                    string fname = dctChildValues["Name"].Replace(".", "").Replace("/", ""); // entity.Name.Replace("#","").Replace("/","");
                                                    bool rename = false;
                                                    tempFilePath = getChildResponse.Data;
                                                    // System.IO.File.WriteAllBytes(tempFilePath, Encoding.UTF8.GetBytes(getChildResponse.Data));// Convert.FromBase64String(getChildResponse.Data));

                                                    if (dctChildValues["Name"].Contains("#") || dctChildValues["Name"].Contains("/"))
                                                    {
                                                        fname = dctChildValues["Name"].Replace("#", "").Replace("/", "");
                                                        rename = true;
                                                    }
                                                    if (contentType == "application/msword")
                                                    {
                                                        //contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";// "application /vnd.openxmlformats-officedocument.wordprocessingml.document";
                                                        fname = fname + ".doc";
                                                    }
                                                    else
                                    if (contentType == "application/vnd.excel" || contentType == "application/vnd.ms-excel")
                                                    {
                                                        //contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";// "application /vnd.openxmlformats-officedocument.wordprocessingml.document";
                                                        fname = fname + ".xls";
                                                    }
                                                    else
                                    if (contentType.ToLower() == "application/vnd.ms-powerpoint")
                                                    {
                                                        fname = fname + ".ppt";
                                                    }
                                                    string res = "";
                                                    if (trgPageId == "")
                                                    {
                                                        res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                    }
                                                    else
                                                    {
                                                        if (index == "")
                                                        { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                                        else
                                                        {
                                                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                        }
                                                    }
                                                    if (res.Contains("Unexpected Error: Object reference not set to an instance of an object."))
                                                    {
                                                        res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                    }
                                                    string fileeid = "";
                                                    if (res == null || res.Contains("The SSL connection could not be established, see inner exception") || res.Contains("Gateway Timeout"))
                                                    {
                                                        if (trgPageId == "")
                                                        {
                                                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                        }
                                                        else
                                                        {
                                                            if (index == "")
                                                            { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                                            else
                                                            {
                                                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                            }
                                                        }

                                                    }


                                                    if (res != null)
                                                    {

                                                        if (res.Contains("Digest is mismatch"))
                                                        {
                                                            if (trgPageId == "")
                                                            {
                                                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                            }
                                                            else
                                                            {
                                                                if (index == "")
                                                                { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                                                else
                                                                {
                                                                    res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                                }
                                                            }



                                                        }
                                                        if (res == null || res.Contains("The SSL connection could not be established, see inner exception") || res.Contains("Digest is mismatch"))
                                                        {
                                                            if (trgPageId == "")
                                                            {
                                                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                            }
                                                            else
                                                            {
                                                                if (index == "")
                                                                { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                                                else
                                                                {
                                                                    res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                                }
                                                            }


                                                        }

                                                        bool isGuid = Guid.TryParse(res.Split(':')[1], out Guid checkIfGuid);
                                                        if (isGuid)
                                                        {
                                                            fileeid = res;
                                                        }
                                                        else
                                                        {
                                                            JObject jobj = JObject.Parse(res);
                                                            fileeid = jobj["data"]["id"]!.ToString();
                                                        }

                                                        if (rename)
                                                        {

                                                            string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + dctChildValues["Name"] + "\"       }     }       ] }";
                                                            string results = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + fileeid + "/properties?force=true", dctHeaders11, jsoninput, null, targetTenantBearerToken);
                                                        }
                                                    }
                                                }catch(Exception ex)
                                                {
                                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                                }
                                            }
                                            else if (child["attributes"]["type"].ToString() == "text")
                                            {
                                                ext = ".html";
                                                tempFilePath += ext;
                                                System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);

                                                string fname = dctChildValues["Name"];// entity.Name.Replace("#","").Replace("/","");
                                                bool rename = false;


                                                if (dctChildValues["Name"].Contains("#") || dctChildValues["Name"].Contains("/"))
                                                {
                                                    fname = dctChildValues["Name"].Replace("#", "").Replace("/", "");
                                                    rename = true;
                                                }
                                                string contentType = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);

                                                string fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, skipLinks);
                                                if (fId == null || fId.Contains("The SSL connection could not be established") || fId.Contains("Gateway Timeout"))
                                                {
                                                    fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, skipLinks);
                                                }
                                                if (fId == null || fId.Contains("The SSL connection could not be established") || fId.Contains("Gateway Timeout"))
                                                {
                                                    fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, skipLinks);
                                                }
                                                if (fId == null || fId.Contains("The SSL connection could not be established") || fId.Contains("Gateway Timeout"))
                                                {
                                                    fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, skipLinks);
                                                }
                                                if (fId == null || fId.Contains("The SSL connection could not be established") || fId.Contains("Gateway Timeout"))
                                                {
                                                    fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, skipLinks);
                                                }
                                                if (rename)
                                                {

                                                    string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + dctChildValues["Name"] + "\"       }     }       ] }";
                                                    string results = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + fId + "/properties?force=true", dctHeaders11, jsoninput, null, targetTenantBearerToken);
                                                }
                                            }
                                            else if (child["attributes"]["type"].ToString() == "table")
                                            {
                                                try
                                                {
                                                    bool updateJson = false;
                                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, true, sourceTenantBearerToken).Result;
                                                    //string datajson = Encoding.UTF8.GetString(Convert.FromBase64String(getChildResponse.Data));
                                                    //System.IO.File.WriteAllBytes(tempFilePath, Convert.FromBase64String(getChildResponse.Data));


                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, true, sourceTenantBearerToken).Result;
                                                    }
                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, true, sourceTenantBearerToken).Result;
                                                    }
                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, true, sourceTenantBearerToken).Result;
                                                    }
                                                    System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);
                                                    //Read the json created on the temp directory
                                                    string jsonString = File.ReadAllText(tempFilePath);



                                                    JsonNode json = JsonNode.Parse(jsonString);



                                                    List<string> listTargetValue = new List<string>();
                                                    List<string> listLinkColId = new List<string>();
                                                    // Find GUID where editor is "link"
                                                    //JsonNode? configNode = json["config"]?["col"];
                                                    //var configNode = json["columns"];
                                                    string linkGuid = "";


                                                    //overwrite the json file
                                                    if (updateJson)
                                                    { File.WriteAllText(tempFilePath, json.ToString()); }

                                                    var srctemplate = child["attributes"]["name"].ToString();// dctChildValues["Name"];// await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());

                                                    bool foundTemplate = dctTemplatesTables.TryGetValue(srctemplate, out string templateid);

                                                    Dictionary<string, string> dctHeaders = new()
                                                    {

                                                    };

                                                    //create grid on target
                                                    string correctdigest = "";
                                                    string digest = "43422436";
                                                    string creategridurl = targetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + templateid + "&pageId=" + trgPageId + "&pageOffset=" + index;
                                                    string creategridjson = "{\"type\":\"grid\",\"name\":\"" + dctChildValues["Name"] + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + dctChildValues["ID"] + "\\\"}\",\"ancestors\":[{\"eid\":\"" + targetEid + "\",\"name\":\"" + currentSpecificExperiment + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
                                                    var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);

                                                      respHandle = await handleAPIErrors(createdgrid, null, creategridurl, targetTenantBearerToken, creategridjson);
                                                    createdgrid = respHandle.response;

                                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established") || createdgrid.Contains("Gateway Timeout"))
                                                    //{
                                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                    //}
                                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established") || createdgrid.Contains("Gateway Timeout"))
                                                    //{
                                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                    //}
                                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established") || createdgrid.Contains("Gateway Timeout"))
                                                    //{
                                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                    //}
                                                    if (createdgrid.Contains("and expected digests"))
                                                    {

                                                        correctdigest = createdgrid.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                                        creategridjson = creategridjson.Replace(digest, correctdigest);
                                                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                    }
                                                    JObject createdgridobj = JObject.Parse(createdgrid);
                                                    string patchurl = targetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
                                                    dctHeaders = new()
                                        {
                                             { "content-type", "application/json" }
                                        };
                                                    // var cols = "{\"cols\":" + json["columns"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
                                                    var cols = json.ToJsonString();// ["columns"].ToString();
                                                                                   //get columns keys from template
                                                    var templateJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + templateid + "/export", dctHeaders, targetTenantBearerToken, "token");

                                                    //first try will return error digest with the correct digest in the message so extract it and retry
                                                    string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
                                                    string splitstring = arr22[1];
                                                    digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);

                                                    if (correctdigest == "")
                                                    {
                                                        correctdigest = digest;
                                                    }
                                                    //add rows from csv
                                                    JsonNode nn = JsonNode.Parse(json.ToJsonString());
                                                    //JObject obj = JObject.Parse(exportedjson);
                                                    var gridcolumnsKeys = ServiceCalls.ServiceCalls.GetContentFromService(patchurl, dctHeaders, targetTenantBearerToken, "token");
                                                    JObject obj = JObject.Parse(gridcolumnsKeys.response);
                                                    string jsoninputrows = ",\"rows\":[{";
                                                    var resultJsonWithRows = MergeJson(json.ToString(), gridcolumnsKeys.response, dctChildValues["ID"], child["attributes"]["name"].ToString(), odtTablesReplace);
                                                    var addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
                                                    if (addRows1 == null || addRows1.Contains("The SSL connection could not be established, see inner exception") || addRows1.Contains("Gateway Timeout"))
                                                    {
                                                        addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
                                                    }
                                                    if (addRows1.Contains("and expected digests"))
                                                    {

                                                        correctdigest = addRows1.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                                        patchurl = patchurl.Replace(digest, correctdigest);
                                                        addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
                                                    }

                                                }
                                                catch (Exception ex)
                                                {
                                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                                }
                                            }
                                            else if (child["attributes"]["type"].ToString() == "chemicalDrawing")
                                            {
                                                try
                                                {
                                                    getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                                    }
                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                                    }
                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                                    }
                                                    ext = ".cdxml";
                                                    tempFilePath += ext;
                                                    System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);
                                                    System.Xml.XmlDocument xmldoc = new System.Xml.XmlDocument();
                                                    xmldoc.LoadXml(getChildResponse.Data);
                                                    //if (xmldoc.SelectSingleNode("CDXML").InnerText == "")
                                                    //{ continue; }
                                                    if (xmldoc.SelectSingleNode("CDXML").SelectSingleNode("page").InnerXml == "")
                                                    { continue; }
                                                    string mimetype = "";
                                                    try
                                                    {
                                                        mimetype = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
                                                    }
                                                    catch (Exception ex)
                                                    {
                                                        Log.Error($"Stack Trace: {ex.StackTrace}/ /{ex.Message}");

                                                    }


                                                    string contentType = mimetype;
                                                    if (trgPageId != "")
                                                    {

                                                        var r = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/children/" + dctChildValues["Name"] + "?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                    }
                                                    else
                                                    {
                                                        var r = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/children/" + dctChildValues["Name"] + "?pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);

                                                    }
                                                }catch(Exception ex)
                                                {
                                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                                }

                                            }
                                            else if (child["attributes"]["type"].ToString() == "list")
                                            {
                                                try
                                                {
                                                    bool updateJson = false;
                                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established") || getChildResponse.Data.Contains("Gateway Timeout"))
                                                    {
                                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;


                                                    }
                                                    string datajson = Encoding.UTF8.GetString(Convert.FromBase64String(getChildResponse.Data));
                                                    System.IO.File.WriteAllBytes(tempFilePath, Convert.FromBase64String(getChildResponse.Data));
                                                    //Read the json created on the temp directory
                                                    string jsonString = File.ReadAllText(tempFilePath);


                                                    JsonNode json = JsonNode.Parse(jsonString);
                                                


                                                    List<string> listTargetValue = new List<string>();
                                                    List<string> listLinkColId = new List<string>();

                                                    string linkGuid = "";



                                                    //overwrite the json file
                                                    if (updateJson)
                                                    { File.WriteAllText(tempFilePath, json.ToString()); }

                                                    var srctemplate = child["attributes"]["name"].ToString();// dctChildValues["Name"];// await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());

                                                    bool foundTemplate = dctTemplatesTables.TryGetValue(srctemplate, out string templateid);

                                                    //   var trgtemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(srctemplate, "grid");
                                                    Dictionary<string, string> dctHeaders = new()
                                                    {
                                                        //{ "content-type", "application/vnd.api+json" }
                                                    };

                                                    //create grid on target
                                                    string digest = "43422436"; string correctdigest = "";
                                                    string creategridurl = targetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + templateid + "&pageId=" + trgPageId + "&pageOffset=" + index;
                                                    string creategridjson = "{\"type\":\"grid\",\"name\":\"" + dctChildValues["Name"] + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + dctChildValues["ID"] + "\\\"}\",\"ancestors\":[{\"eid\":\"" + targetEid + "\",\"name\":\"" + currentSpecificExperiment + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
                                                    var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                      respHandle = await handleAPIErrors(createdgrid, null, creategridurl, targetTenantBearerToken, creategridjson);
                                                    createdgrid = respHandle.response;
                                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established, see inner exception") || createdgrid.Contains("Gateway Timeout"))
                                                    //{
                                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                    //}
                                                    if (createdgrid.Contains("and expected digests"))
                                                    {

                                                        correctdigest = createdgrid.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                                        creategridjson = creategridjson.Replace(digest, correctdigest);
                                                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                                    }
                                                    JObject createdgridobj = JObject.Parse(createdgrid);
                                                    string patchurl = targetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
                                                    dctHeaders = new()
                                        {
                                             { "content-type", "application/json" }
                                        };
                                                    // var cols = "{\"cols\":" + json["columns"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
                                                    var cols = json.ToJsonString();// ["columns"].ToString();
                                                                                   //get columns keys from template
                                                    var templateJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + templateid + "/export", dctHeaders, targetTenantBearerToken, "token");
                                                    //JObject templateObj = JObject.Parse(templateJson.response);


                                                    var addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);

                                                    //first try will return error digest with the correct digest in the message so extract it and retry
                                                    string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
                                                    string splitstring = arr22[1];
                                                    digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);
                                                    if (addColumns == null || addColumns.Contains("The SSL connection could not be established, see inner exception"))
                                                    {
                                                        addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
                                                    }
                                                    if (addColumns.Contains("and expected digests"))
                                                    {

                                                        correctdigest = addColumns.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                                        patchurl = patchurl.Replace(digest, correctdigest);
                                                        addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
                                                    }
                                                    if (correctdigest == "")
                                                    {
                                                        correctdigest = digest;
                                                    }
                                                    //add rows from csv
                                                    JsonNode nn = JsonNode.Parse(json.ToJsonString());
                                                    //JObject obj = JObject.Parse(exportedjson);
                                                    var gridcolumnsKeys = ServiceCalls.ServiceCalls.GetContentFromService(patchurl, dctHeaders, targetTenantBearerToken, "token");
                                                    JObject obj = JObject.Parse(gridcolumnsKeys.response);
                                                    string jsoninputrows = ",\"rows\":[{";

                                                    for (int i = 0; i < nn.AsArray().Count; i++)
                                                    {
                                                        JObject n = JObject.Parse(nn[i].ToString());
                                                        string colname = n["label"] == null ? n["name"].ToString() : n["label"].ToString();// ((Newtonsoft.Json.Linq.JProperty)nn[i]).Name;


                                                        //skip customer column
                                                        if (colname.ToLower().Contains("customer"))
                                                        {
                                                            continue;
                                                        }


                                                        string colval = n["value"].ToString();// ((Newtonsoft.Json.Linq.JProperty)nn[i]).Value.ToString();
                                                        if (colname.Contains("Date") && colval != "")
                                                        {
                                                            colval = DateTimeOffset.Parse(colval, null).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                                        }





                                                        string expression = "ListName ='" + child["attributes"]["name"].ToString() + "'" + " and ListId ='" + child["attributes"]["id"].ToString() + "'"+ "  and ColumnName='" + colname + "'" + "and ListValue='" + colval + "'";
                                                        try
                                                        {
                                                            var rows = odtListsReplace.Select(expression);
                                                            if (rows.Count() > 0)
                                                            {
                                                                string newvalue = rows[0]["change to"].ToString();
                                                                if (newvalue == "delete")
                                                                { colval = ""; }
                                                                else
                                                                {
                                                                    colval = newvalue;
                                                                }
                                                            }
                                                        }
                                                        catch { }
                                                        //if (valuesTOReplace.ContainsKey(colval))
                                                        //{
                                                        //    string newvalue = valuesTOReplace[colval];
                                                        //    if (newvalue == "delete")
                                                        //    { colval = ""; }
                                                        //    else
                                                        //    {
                                                        //        colval = newvalue;
                                                        //    }
                                                        //}

                                                        if (colval.Contains("\\"))
                                                        {
                                                            colval = colval.Replace("\\", "\\\\");
                                                        }
                                                        try
                                                        {
                                                            jsoninputrows = jsoninputrows + "\"" + obj["cols"].Where(x => x["title"].ToString() == colname).ToList()[0]["key"].ToString() + "\":{\"user\":\"" + colval + "\"}";
                                                        }
                                                        catch
                                                        {

                                                        }
                                                        if (i < nn.AsArray().Count)
                                                        {
                                                            jsoninputrows = jsoninputrows + ",";
                                                        }

                                                    }

                                                    var addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                                    if (addRows == null || addRows.Contains("The SSL connection could not be established, see inner exception") || addRows.Contains("Gateway Timeout"))
                                                    {
                                                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                                    }
                                                    if (addRows == null || addRows.Contains("The SSL connection could not be established, see inner exception") || addRows.Contains("Gateway Timeout"))
                                                    {
                                                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                                    }
                                                    if (addRows == null || addRows.Contains("The SSL connection could not be established, see inner exception") || addRows.Contains("Gateway Timeout"))
                                                    {
                                                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                                    }
                                                    if (addRows.Contains("and expected digests"))
                                                    {

                                                        correctdigest = addRows.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                                        patchurl = patchurl.Replace(digest, correctdigest);
                                                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                                    }



                                                }
                                                catch (Exception ex)
                                                {
                                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                                }

                                            }
                                            else if (child["attributes"]["type"].ToString() == "elnstructureddata")
                                            {

                                            }
                                            else
                                                if (child["attributes"]["type"].ToString() == "container" || child["attributes"]["type"].ToString().Contains("layout"))
                                            {
                                                try
                                                {
                                                    //same code to fetch subsection children
                                                    //addSubSectionDocumetParts(sourceTenantBaseAddress, child["id"].ToString(), dctValues["ID"], dctHeaders11, sourceKey, sourceToken, dbfilePath);
                                                    pageIndexSrc = (Convert.ToInt32(pageIndexSrc) + 1).ToString();
                                                    //create it as a new page 
                                                    string newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                                    if (newPage == null || newPage.Contains("error") || newPage.Contains("The SSL connection could not be established, see inner exception") || newPage.Contains("Gateway Timeout"))
                                                    {
                                                        Thread.Sleep(3000);
                                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                                    }
                                                    if (newPage == null || newPage.Contains("error") || newPage.Contains("The SSL connection could not be established, see inner exception") || newPage.Contains("Gateway Timeout"))
                                                    {
                                                        Thread.Sleep(3000);
                                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                                    }
                                                    if (newPage.Contains("error"))
                                                        if (newPage == null || newPage.Contains("error") || newPage.Contains("The SSL connection could not be established, see inner exception") || newPage.Contains("Gateway Timeout"))
                                                        {
                                                            Thread.Sleep(3000);
                                                            newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                                        }
                                                    if (newPage == null || newPage.Contains("error") || newPage.Contains("The SSL connection could not be established, see inner exception") || newPage.Contains("Gateway Timeout"))
                                                    {
                                                        Thread.Sleep(3000);
                                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                                    }
                                                    if (newPage == null || newPage.Contains("error") || newPage.Contains("The SSL connection could not be established, see inner exception") || newPage.Contains("Gateway Timeout"))
                                                    {
                                                        Thread.Sleep(3000);
                                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                                    }
                                                    JObject trgpage = JObject.Parse(newPage);

                                                    trgPageId = trgpage["data"]["attributes"]["id"].ToString();


                                                    dctTargetPageIdIndex.Add(trgPageId, trgpage["data"]["attributes"]["index"].ToString());
                                                    dctTargetPageIdNames.Add(trgPageId, dctChildValues["Name"]);
                                                    dctTargetPageNameIndexId.Add(dctChildValues["Name"] + "###" + pageIndexSrc, trgPageId);
                                                    dctSourcePagesAddedToTarget.Add(pageidSrc);


                                                    List<Dictionary<string, string>> listResults = await CreateChildrenAndPages(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues, targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctSourcePageIdIndex, signalsServiceProxy, dctTargetPageNameIndexId, dctSourcePageIdNames, dctTargetPageIdIndex, dctTargetPageIdNames, childrenIndexes, listPageChildzIndexes, dctChildNameIndex, dctChildNamePage, dctTemplatesTables, currentSpecificExperiment, childCount, trgPageId, odtTablesReplace, odtListsReplace);

                                                    //end same code
                                                    dctTargetPageIdIndex = listResults[0];// listResults.Add(dctTargetPageIdIndex);
                                                    dctTargetPageIdNames = listResults[1];//listResults.Add(dctTargetPageIdNames);
                                                    dctTargetPageNameIndexId = listResults[2];//listResults.Add(dctTargetPageNameIndexId);
                                                    childrenIndexes = listResults[3];//listResults.Add(childrenIndexes);
                                                                                     // Dictionary<string, string> dctlistPageChildzIndexes = new Dictionary<string, string>();
                                                                                     // dctlistPageChildzIndexes.Add(listPageChildzIndexes[listPageChildzIndexes.Count - 1], listPageChildzIndexes[listPageChildzIndexes.Count - 1]);
                                                    listPageChildzIndexes.Add(listResults[4].Keys.ToList()[0].ToString());// listResults.Add(dctlistPageChildzIndexes);
                                                    dctChildNameIndex = listResults[5];// listResults.Add(dctChildNameIndex);
                                                    dctChildNamePage = listResults[6];// listResults.Add(dctChildNamePage);
                                                }catch(Exception ex)
                                                {
                                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                                }
                                            }
                                            Log.Information("Created child " + dctChildValues["Name"]);
                                            Log.Information(currentSpecificExperiment + "," + dctChildValues["ID"] + "," + dctChildValues["Name"] + "," + child["attributes"]["name"].ToString());
                                            //File.AppendAllLines(@"C:\temp\solvias\TrackMigration.csv", new List<string>() { currentSpecificExperiment + "," + dctChildValues["ID"] + "," + dctChildValues["Name"] + "," + child["attributes"]["name"].ToString() + "," + System.DateTime.Now.ToLongDateString() });
                                            
                                        }
                                        childCount++;
                                        childOffset += childlimit;




                                    }




                                }

                            }
                            catch (Exception ex)
                            {
                                if (ex is OperationCanceledException)
                                    Log.Warning("Transfer Process got cancelled!");
                                else
                                    Log.Error(ex, "Process Failed");
                            }



                            Log.Information("Created Experiment " + currentSpecificExperiment);
                        }
                        catch (Exception ex)
                        {
                            dataRow = dataRow.RowBelow();
                            if (ex.Message.Contains("A cloned item cannot have the same name as an existing item of same type in same location"))

                            { Log.Information("Experiment already exists : " + currentSpecificExperiment); }
                            else
                            {
                                Log.Error(ex, "Process Failed");
                            }
                        }


                    }
                    // }
                }


                //await Task.Delay(10000, ct);
            }
            catch (Exception ex)
            {
                if (ex is OperationCanceledException)
                    Log.Warning("Transfer Process got cancelled!");
                else
                    Log.Error(ex, "Process Failed");
            }
            finally
            {
                SetControlText(TransferProcessButton, "Start Process");
                // Enable the settings controls since transfer is done.
                SetControlEnabledState(BrowseControlFileButton, true);
                SetControlEnabledState(TemplateFieldsDataGridView, true);

                Log.Information("");
                Log.Information("");
                Log.Information(new string('*', 100));
                Log.Information("PROCESS SUMMARY");
                Log.Information(new string('*', 100));
                Log.Information("");
                Log.Information("Journals");
                Log.Information($"{"Cloning succeeded",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Sum(j => j.GotCloned ? 1 : 0)),6}.");
                Log.Information($"{"Cloning failed",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Sum(j => !j.GotCloned && !j.AlreadyExists ? 1 : 0)),6}.");
                Log.Information($"{"Already exist in target tenant",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Sum(j => !j.GotCloned && j.AlreadyExists ? 1 : 0)),6}.");
                Log.Information($"{"Total",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Count),6}.");
                Log.Information("");
                Log.Information("Experiments");
                Log.Information($"{"Cloning succeeded",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Sum(e => e.GotCloned ? 1 : 0) + u.Journals.Sum(j => j.Experiments.Sum(e => e.GotCloned ? 1 : 0))),6}.");
                Log.Information($"{"Cloning failed",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Sum(e => !e.GotCloned && !e.AlreadyExists ? 1 : 0) + u.Journals.Sum(j => j.Experiments.Sum(e => !e.GotCloned && !e.AlreadyExists ? 1 : 0))),6}.");
                Log.Information($"{"Already exist in target tenant",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Sum(e => !e.GotCloned && e.AlreadyExists ? 1 : 0) + u.Journals.Sum(j => j.Experiments.Sum(e => !e.GotCloned && e.AlreadyExists ? 1 : 0))),6}.");
                Log.Information($"{"Total",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Count + u.Journals.Sum(j => j.Experiments.Count)),6}.");



                string errorsLogFile = WriteErrorLogsToCSV(errors_log);
                Log.Information($"Error logs written to {errorsLogFile}.");
                Log.Information("Transfer Process Ended!");
            }
            stopwatchall.Stop();

            Log.Information($"Total execution time: {stopwatchall.Elapsed}");
        }


        private static async Task<List<Dictionary<string, string>>> CreateChildrenAndPages(string sourceTenantBaseAddress, string sourceTenantBearerToken, Dictionary<string, string> dctValues, string targetTenantBaseAddress, string targetTenantBearerToken, string targetEid, Dictionary<string, string> dctSourcePageIdIndex, SignalsClientService signalsServiceProxy, Dictionary<string, string> dctTargetPageNameIndexId, Dictionary<string, string> dctSourcePageIdNames, Dictionary<string, string> dctTargetPageIdIndex, Dictionary<string, string> dctTargetPageIdNames, Dictionary<string, string> childrenIndexes, List<string> listPageChildzIndexes, Dictionary<string, string> dctChildNameIndex, Dictionary<string, string> dctChildNamePage, Dictionary<string, string> dctTemplatesTables, string currentSpecificExperiment, int childCount, string trgPageId, DataTable odtTablesReplace, DataTable odtListsReplace)
        {
            //only add first level subpage as a page and for the rest of the subpages skip them but add their names as a suffix to their corresponding children objects

            Dictionary<string, string> dctResults = new Dictionary<string, string>();
            List<Dictionary<string, string>> listResults = new List<Dictionary<string, string>>();
            int count = 0;
            count++;
            int childOffset = 0;
            int childlimit = 100;
            bool exitloop = false; int childTotal = 0;
            Dictionary<string, string> dctHeaders11 = new()
            {
                { "content-type", "application/vnd.api+json" }
                                    };
            while (!exitloop)
            {


                //Get exp Children

                var getResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + dctValues["ID"] + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString(), dctHeaders11, sourceTenantBearerToken, "token");
                if (getResponse == null || getResponse.response.Contains("The SSL connection could not be established, see inner exception"))
                {
                    Thread.Sleep(3000);
                    getResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + dctValues["ID"] + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString(), dctHeaders11, sourceTenantBearerToken, "token");
                }
                JObject GetResponseObj = JObject.Parse(getResponse.response);
                childTotal += GetResponseObj["data"].Children().Count();
                var childrn = GetResponseObj["data"].Children().ToList<JToken>();
                if (childrn.Count() == 0)
                {
                    exitloop = true;
                }
                foreach (var child in GetResponseObj["data"].Children())
                {



                    try
                    {
                        Dictionary<string, string> dctChildValues = new Dictionary<string, string>()
                                                        {
                                                            { "ID", child["id"].ToString() },
                                                            { "JsonID", child["id"].ToString().Substring(0, child["id"].ToString().LastIndexOf(":")).Substring(child["id"].ToString().IndexOf(':') + 1) },
                                                            { "ExpID", dctValues["ID"] },
                                                            { "Name", child["attributes"]["name"].ToString() },
                                                            { "Data_Type", child["attributes"]["type"].ToString() },
                                                            { "Data", sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + child["id"].ToString() + "/export" },
                                                            { "Child_History", Endpoints.EntitiesSearchEndpoint + child["id"].ToString() + "/history?depth=-1&page%5Boffset%5D=0&page%5Blimit%5D=100" },
                                                            { "Active", child["attributes"]["state"].ToString() },
                                                            { "Moved", "0" },
                                                            { "Error", "" },
                                                        };
                        //sqliteResponse = CommonNew.SqliteDataAccess.AddRow(dbfilePath, "Children", dctChildValues);

                        //create child and page if necessary in target tenant even if not moving exps, to keep the same structure and be able to move exps with history later if needed
                        //    SNBContent currentField = SNBContent.CreateContent(archiveSNBExp, SourceTenantAttributes, TargetTenantAttributes);
                        //create page on target

                        //control duplicate names



                        var childLocationData = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/layout/location", dctHeaders11, sourceTenantBearerToken, "token").response;
                        JObject jsonChildLocation = JObject.Parse(childLocationData);
                        string pageidSrc = jsonChildLocation["data"]["attributes"]["pageId"].ToString();
                        string pageNameSrc = jsonChildLocation["data"]["attributes"]["pageName"].ToString();
                        string pageIndexSrc = jsonChildLocation["data"]["attributes"]["index"].ToString();
                        dctSourcePageIdIndex.TryGetValue(pageidSrc, out pageIndexSrc);
                        if (pageIndexSrc == null)
                        {
                            pageIndexSrc = dctTargetPageNameIndexId.Count.ToString();
                        }

                        string srcChildIndex = await signalsServiceProxy.GetLocationIndexAsync(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues["ID"]);


                        if (srcChildIndex == null || srcChildIndex.Contains("The SSL connection could not be established, see inner exception"))
                        {
                            srcChildIndex = await signalsServiceProxy.GetLocationIndexAsync(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues["ID"]);
                        }
                        if (srcChildIndex == null || srcChildIndex.Contains("The SSL connection could not be established, see inner exception"))
                        {
                            srcChildIndex = await signalsServiceProxy.GetLocationIndexAsync(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues["ID"]);
                        }
                        JsonNode jsonChildIndexNode = JsonNode.Parse(srcChildIndex);
                        string childIndex = jsonChildIndexNode["data"]["attributes"]["index"].ToString();

                        //add the page name to the child name as a suffix
                        dctChildValues["Name"] = dctChildValues["Name"] + "_" + pageNameSrc;
                        //control duplicate names
                        int countofmatches = childrenIndexes.Where(x => x.Key.StartsWith(dctChildValues["Name"])).ToList().Count;
                        if (countofmatches > 0)
                        {
                            dctChildValues["Name"] = dctChildValues["Name"] + "_" + countofmatches.ToString();
                        }

                        if (!childrenIndexes.ContainsKey(dctChildValues["Name"] + "_" + dctChildValues["ID"]))
                        {

                            childrenIndexes.Add(dctChildValues["Name"] + "_" + dctChildValues["ID"], childIndex);
                        }

                        if (!listPageChildzIndexes.Contains(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc))
                        {
                            //dctResults.Add(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc);
                            listPageChildzIndexes.Add(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc);
                        }
                        if (!dctChildNameIndex.ContainsKey(dctChildValues["Name"] + "_" + dctChildValues["ID"]))
                        {

                            dctChildNameIndex.Add(dctChildValues["Name"] + "_" + dctChildValues["ID"], childIndex);
                        }

                        if (!dctChildNamePage.ContainsKey(dctChildValues["Name"] + "_" + dctChildValues["ID"]))
                        {

                            dctChildNamePage.Add(dctChildValues["Name"] + "_" + dctChildValues["ID"], trgPageId);
                        }

                        Dictionary<string, string> dctHeaders111 = new()
                {
                    {  "content-type", "application/octet-stream" }
                                    };

                        //Export exp child

                        string getURL = sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export";
                        Common.Models.MessageResponse getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(getURL, dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                        string md5Hash = "";
                        string data = "";
                        string ext = "";
                        //check if uploadrescource
                        //special huge files require other fetching api url

                        //in some cases we require to get the file from contents api
                        if (getChildResponse.Status == Constants.StatusFailed)
                        {
                            string type = "";
                            if (dctChildValues["ID"].StartsWith("uploadedResource:"))
                            {
                                type = "uploadedResource:";
                            }
                            else if (dctChildValues["ID"].StartsWith("imageResource:"))
                            {
                                type = "imageResource:";
                            }
                            if (type != "")
                            {
                                getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/v1.0/entities/contents/" + dctChildValues["ID"] + "/" + dctChildValues["ID"].Replace(type, "").Replace(":eln", "") + ":0/0/contents/" + pageNameSrc + "-" + dctChildValues["Name"], dctHeaders11, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                                if (getChildResponse.Status == Constants.StatusFailed)
                                {
                                    string fname = Uri.EscapeDataString((pageNameSrc + "-" + dctChildValues["Name"]).Replace(" / ", "_"));

                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/v1.0/entities/contents/" + dctChildValues["ID"] + "/" + dctChildValues["ID"].Replace(type, "").Replace(":eln", "") + ":0/0/contents/" + fname, dctHeaders11, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                                }
                            }
                        }



                        //If Failed, get from fix folder
                        if (getChildResponse.Status == Constants.StatusFailed)
                        {



                        }
                        //If child exported successfully
                        else if (getChildResponse.Status == Constants.StatusCompleted)
                        {
                            string index = "";
                            if (dctChildNamePage != null)
                            {
                                trgPageId = dctChildNamePage[dctChildValues["Name"] + "_" + dctChildValues["ID"]];
                            }
                            if (dctTargetPageIdNames != null)
                            {
                                index = dctChildNameIndex[dctChildValues["Name"] + "_" + dctChildValues["ID"]];
                            }
                            index = "-1";
                            string tempFilePath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), dctChildValues["ID"].Replace(":", "").Replace("-", "") + ext);
                            if (child["attributes"]["type"].ToString() == "viewonly" || child["attributes"]["type"].ToString() == "excel" || child["attributes"]["type"].ToString() == "pdf" || child["attributes"]["type"].ToString() == "imageResource" || child["attributes"]["type"].ToString() == "uploadedResource" || child["attributes"]["type"].ToString() == "presentation")
                            {
                                try
                                {
                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;
                                    if (getChildResponse == null || getChildResponse.Data.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;
                                    }
                                    if (getChildResponse == null || getChildResponse.Data.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;
                                    }
                                    //get mime type
                                    string contentType = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
                                    
                                    string fname = dctChildValues["Name"].Replace(".", "").Replace("/", "");// entity.Name.Replace("#","").Replace("/","");
                                    bool rename = false;
                                    tempFilePath = getChildResponse.Data;
                                    // System.IO.File.WriteAllBytes(tempFilePath, Encoding.UTF8.GetBytes(getChildResponse.Data));// Convert.FromBase64String(getChildResponse.Data));

                                    if (dctChildValues["Name"].Contains("#") || dctChildValues["Name"].Contains("/"))
                                    {
                                        fname = dctChildValues["Name"].Replace("#", "").Replace(".", "").Replace("/", "");
                                        rename = true;
                                    }
                                    if (contentType == "application/msword")
                                    {
                                        //contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";// "application /vnd.openxmlformats-officedocument.wordprocessingml.document";
                                        fname = fname + ".doc";
                                    } else
                                     if (contentType == "application/vnd.excel" || contentType == "application/vnd.ms-excel")
                                    {
                                        //contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                                        //contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";// "application /vnd.openxmlformats-officedocument.wordprocessingml.document";
                                        fname = fname + ".xls";
                                    } else
                                    if (contentType.ToLower() == "application/vnd.ms-powerpoint")
                                    {
                                        fname = fname + ".ppt";
                                    }
                                    string res = "";
                                    if (trgPageId == "")
                                    {
                                        res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                    }
                                    else
                                    {
                                        if (index == "")
                                        { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                        else
                                        {
                                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                        }
                                    }
                                    if (res.Contains("Unexpected Error: Object reference not set to an instance of an object."))
                                    {
                                        res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                    }
                                    string fileeid = "";
                                    if (res == null || res.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        if (trgPageId == "")
                                        {
                                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                        }
                                        else
                                        {
                                            if (index == "")
                                            { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                            else
                                            {
                                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                            }
                                        }

                                    }


                                    if (res != null)
                                    {

                                        if (res.Contains("Digest is mismatch"))
                                        {
                                            if (trgPageId == "")
                                            {
                                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                            }
                                            else
                                            {
                                                if (index == "")
                                                { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                                else
                                                {
                                                    res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                }
                                            }



                                        }
                                        if (res == null || res.Contains("The SSL connection could not be established, see inner exception") || res.Contains("Digest is mismatch"))
                                        {
                                            if (trgPageId == "")
                                            {
                                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
                                            }
                                            else
                                            {
                                                if (index == "")
                                                { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
                                                else
                                                {
                                                    res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                                }
                                            }


                                        }

                                        bool isGuid = Guid.TryParse(res.Split(':')[1], out Guid checkIfGuid);
                                        if (isGuid)
                                        {
                                            fileeid = res;
                                        }
                                        else
                                        {
                                            JObject jobj = JObject.Parse(res);
                                            fileeid = jobj["data"]["id"]!.ToString();
                                        }

                                        if (rename)
                                        {

                                            string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + dctChildValues["Name"] + "\"       }     }       ] }";
                                            string results = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + fileeid + "/properties?force=true", dctHeaders11, jsoninput, null, targetTenantBearerToken);
                                        }
                                    }
                                }catch(Exception ex)
                                {
                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                }
                            }
                            else if (child["attributes"]["type"].ToString() == "text")
                            {
                                try
                                {
                                    ext = ".html";
                                    tempFilePath += ext;
                                    System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);

                                    string fname = dctChildValues["Name"];// entity.Name.Replace("#","").Replace("/","");
                                    bool rename = false;


                                    if (dctChildValues["Name"].Contains("#") || dctChildValues["Name"].Contains("/"))
                                    {
                                        fname = dctChildValues["Name"].Replace("#", "").Replace("/", "");
                                        rename = true;
                                    }
                                    string contentType = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);

                                    string fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, false);

                                    if (rename)
                                    {

                                        string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + dctChildValues["Name"] + "\"       }     }       ] }";
                                        string results = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + fId + "/properties?force=true", dctHeaders11, jsoninput, null, targetTenantBearerToken);
                                    }
                                }catch(Exception ex)
                                {
                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                }
                            }
                            else if (child["attributes"]["type"].ToString() == "table")
                            {
                                try
                                {
                                    bool updateJson = false;
                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                    string datajson = Encoding.UTF8.GetString(Convert.FromBase64String(getChildResponse.Data));
                                    System.IO.File.WriteAllBytes(tempFilePath, Convert.FromBase64String(getChildResponse.Data));
                                    //Read the json created on the temp directory
                                    string jsonString = File.ReadAllText(tempFilePath);



                                    // JObject json = JObject.Parse(jsonString);
                                    JsonNode json = JsonNode.Parse(jsonString);



                                    List<string> listTargetValue = new List<string>();
                                    List<string> listLinkColId = new List<string>();
                                    // Find GUID where editor is "link"
                                    //JsonNode? configNode = json["config"]?["col"];
                                    //var configNode = json["columns"];
                                    string linkGuid = "";



                                    //overwrite the json file
                                    if (updateJson)
                                    { File.WriteAllText(tempFilePath, json.ToString()); }

                                    var srctemplate = dctChildValues["Name"].Replace("_" + pageNameSrc, ""); ;// await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());

                                    bool foundTemplate = dctTemplatesTables.TryGetValue(srctemplate, out string templateid);
                                    if (!foundTemplate)
                                    {
                                        //try to find template by columns keys if name matching not found
                                        foreach (var temp in dctTemplatesTables)
                                        {
                                            string tempJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + temp.Value + "/export", new Dictionary<string, string>(), targetTenantBearerToken, "token").response;
                                            JObject tempJsonObj = JObject.Parse(tempJson);
                                            var tempCols = tempJsonObj["columns"];
                                            //if (JToken.DeepEquals(tempCols, json.AsObject()["columns"]))
                                            //{
                                            //    templateid = temp.Value;
                                            //    foundTemplate = true;
                                            //    break;
                                            //}
                                        }
                                    }
                                    //   var trgtemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(srctemplate, "grid");
                                    Dictionary<string, string> dctHeaders = new()
                                    {
                                        //{ "content-type", "application/vnd.api+json" }
                                    };

                                    //create grid on target
                                    string correctdigest = "";
                                    string digest = "43422436";
                                    string creategridurl = targetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + templateid + "&pageId=" + trgPageId + "&pageOffset=" + index;
                                    string creategridjson = "{\"type\":\"grid\",\"name\":\"" + dctChildValues["Name"] + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + dctChildValues["ID"] + "\\\"}\",\"ancestors\":[{\"eid\":\"" + targetEid + "\",\"name\":\"" + currentSpecificExperiment + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
                                    var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);


                                    var respHandle = await handleAPIErrors(createdgrid, null, creategridurl, targetTenantBearerToken, creategridjson);
                                    createdgrid = respHandle.response;

                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established"))
                                    //{
                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    //}
                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established"))
                                    //{
                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    //}
                                    if (createdgrid.Contains("and expected digests"))
                                    {

                                        correctdigest = createdgrid.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                        creategridjson = creategridjson.Replace(digest, correctdigest);
                                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    }
                                    JObject createdgridobj = JObject.Parse(createdgrid);
                                    string patchurl = targetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
                                    dctHeaders = new()
                                        {
                                             { "content-type", "application/json" }
                                        };
                                    // var cols = "{\"cols\":" + json["columns"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
                                    var cols = json.ToJsonString();// ["columns"].ToString();
                                                                   //get columns keys from template
                                    var templateJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + templateid + "/export", dctHeaders, targetTenantBearerToken, "token");
                                    //JObject templateObj = JObject.Parse(templateJson.response);


                                    //var addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);

                                    //first try will return error digest with the correct digest in the message so extract it and retry
                                    string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
                                    string splitstring = arr22[1];
                                    digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);

                                    if (correctdigest == "")
                                    {
                                        correctdigest = digest;
                                    }
                                    //add rows from csv
                                    JsonNode nn = JsonNode.Parse(json.ToJsonString());
                                    //JObject obj = JObject.Parse(exportedjson);
                                    var gridcolumnsKeys = ServiceCalls.ServiceCalls.GetContentFromService(patchurl, dctHeaders, targetTenantBearerToken, "token");
                                    JObject obj = JObject.Parse(gridcolumnsKeys.response);
                                    string jsoninputrows = ",\"rows\":[{";
                                    var resultJsonWithRows = MergeJson(json.ToString(), gridcolumnsKeys.response, dctChildValues["ID"], child["attributes"]["name"].ToString(), odtTablesReplace);
                                    var addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
                                    if (addRows1 == null || addRows1.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
                                    }
                                    if (addRows1.Contains("and expected digests"))
                                    {

                                        correctdigest = addRows1.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                        patchurl = patchurl.Replace(digest, correctdigest);
                                        addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
                                    }

                                }
                                catch (Exception ex)
                                {
                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                }
                            }
                            else if (child["attributes"]["type"].ToString() == "chemicalDrawing")
                            {
                                try
                                {
                                    getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established"))
                                    {
                                        getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;


                                    }
                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established"))
                                    {
                                        getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;


                                    }
                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established"))
                                    {
                                        getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;


                                    }
                                    ext = ".cdxml";
                                    tempFilePath += ext;
                                    System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);
                                    //byte[] byts = Convert.FromBase64String(getChildResponse.Data.Replace("\r","").Replace("\n","").Trim());
                                    //System.IO.File.WriteAllBytes(tempFilePath, byts);
                                    System.Xml.XmlDocument xmldoc = new System.Xml.XmlDocument();
                                    xmldoc.LoadXml(getChildResponse.Data);
                                    if (xmldoc.SelectSingleNode("CDXML").InnerText == "")
                                    { continue; }
                                    string mimetype = "";
                                    try
                                    {
                                        mimetype = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
                                    }
                                    catch (Exception ex)
                                    {
                                        Console.WriteLine($"Stack Trace: {ex.StackTrace}/ /{ex.Message}");

                                    }



                                    string contentType = mimetype;
                                    if (trgPageId != "")
                                    {

                                        var r = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/children/" + dctChildValues["Name"] + "?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
                                    }
                                    else
                                    {
                                        var r = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/children/" + dctChildValues["Name"] + "?pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);

                                    }
                                }catch(Exception ex)
                                {
                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                }

                            }
                            else if (child["attributes"]["type"].ToString() == "list")
                            {
                                try
                                {
                                    bool updateJson = false;
                                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

                                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established"))
                                    {
                                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;


                                    }
                                    string datajson = Encoding.UTF8.GetString(Convert.FromBase64String(getChildResponse.Data));
                                    System.IO.File.WriteAllBytes(tempFilePath, Convert.FromBase64String(getChildResponse.Data));
                                    //Read the json created on the temp directory
                                    string jsonString = File.ReadAllText(tempFilePath);



                                    // JObject json = JObject.Parse(jsonString);
                                    JsonNode json = JsonNode.Parse(jsonString);


                                    List<string> listTargetValue = new List<string>();
                                    List<string> listLinkColId = new List<string>();
                                    // Find GUID where editor is "link"
                                    //JsonNode? configNode = json["config"]?["col"];
                                    //var configNode = json["columns"];
                                    string linkGuid = "";


                                    //overwrite the json file
                                    if (updateJson)
                                    { File.WriteAllText(tempFilePath, json.ToString()); }

                                    var srctemplate = child["attributes"]["name"].ToString();// dctChildValues["Name"].Replace("_"+pageNameSrc,"");// await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());

                                    bool foundTemplate = dctTemplatesTables.TryGetValue(srctemplate, out string templateid);

                                    //   var trgtemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(srctemplate, "grid");
                                    Dictionary<string, string> dctHeaders = new()
                                    {
                                        //{ "content-type", "application/vnd.api+json" }
                                    };

                                    //create grid on target
                                    string digest = "43422436";
                                    string correctdigest = "";
                                    string creategridurl = targetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + templateid + "&pageId=" + trgPageId + "&pageOffset=" + index;
                                    string creategridjson = "{\"type\":\"grid\",\"name\":\"" + dctChildValues["Name"] + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + dctChildValues["ID"] + "\\\"}\",\"ancestors\":[{\"eid\":\"" + targetEid + "\",\"name\":\"" + currentSpecificExperiment + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
                                    var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    var respHandle = await handleAPIErrors(createdgrid, null, creategridurl, targetTenantBearerToken, creategridjson);
                                    createdgrid = respHandle.response;
                                    //int retry = 0;
                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established, see inner exception"))
                                    //{
                                    //    while ((createdgrid == null || createdgrid.Contains("The SSL connection could not be established, see inner exception")) && retry < 10)
                                    //    {
                                    //        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    //        retry = retry + 1;
                                    //    }

                                    //}
                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established, see inner exception"))
                                    //{
                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    //}
                                    //if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established, see inner exception"))
                                    //{
                                    //    createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    //}
                                    if (createdgrid.Contains("and expected digests"))
                                    {

                                        correctdigest = createdgrid.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                        creategridjson = creategridjson.Replace(digest, correctdigest);
                                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
                                    }
                                    JObject createdgridobj = JObject.Parse(createdgrid);
                                    string patchurl = targetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
                                    dctHeaders = new()
                                        {
                                             { "content-type", "application/json" }
                                        };
                                    // var cols = "{\"cols\":" + json["columns"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
                                    var cols = json.ToJsonString();// ["columns"].ToString();
                                                                   //get columns keys from template
                                    var templateJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + templateid + "/export", dctHeaders, targetTenantBearerToken, "token");
                                    //JObject templateObj = JObject.Parse(templateJson.response);


                                    var addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);

                                    //first try will return error digest with the correct digest in the message so extract it and retry
                                    string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
                                    string splitstring = arr22[1];
                                    digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);
                                    if (addColumns == null || addColumns.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
                                    }
                                    if (addColumns.Contains("and expected digests"))
                                    {

                                        correctdigest = addColumns.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                        patchurl = patchurl.Replace(digest, correctdigest);
                                        addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
                                    }
                                    if (correctdigest == "")
                                    {
                                        correctdigest = digest;
                                    }
                                    //add rows from csv
                                    JsonNode nn = JsonNode.Parse(json.ToJsonString());
                                    //JObject obj = JObject.Parse(exportedjson);
                                    var gridcolumnsKeys = ServiceCalls.ServiceCalls.GetContentFromService(patchurl, dctHeaders, targetTenantBearerToken, "token");
                                    JObject obj = JObject.Parse(gridcolumnsKeys.response);
                                    string jsoninputrows = ",\"rows\":[{";


                                    for (int i = 0; i < nn.AsArray().Count; i++)
                                    {
                                        JObject n = JObject.Parse(nn[i].ToString());
                                        string colname = n["label"] == null ? n["name"].ToString() : n["label"].ToString();// ((Newtonsoft.Json.Linq.JProperty)nn[i]).Name;


                                        //skip customer column
                                        if (colname.ToLower().Contains("customer"))
                                        {
                                            continue;
                                        }


                                        string colval = n["value"].ToString();// ((Newtonsoft.Json.Linq.JProperty)nn[i]).Value.ToString();
                                        if (colname.Contains("Date") && colval != "")
                                        {
                                            colval = DateTimeOffset.Parse(colval, null).ToString("yyyy-MM-ddTHH:mm:ssZ");
                                        }


                                        string expression = "ListName ='" + child["attributes"]["name"].ToString() + "'" + " and ListId ='" + child["attributes"]["id"].ToString() + "'" + "  and ColumnName='" + colname + "'" + "and ListValue='" + colval + "'";
                                        //string expression = "ListName ='" + child["attributes"]["name"].ToString() + "'" + "  and ColumnName='" + colname + "'" + "and ColumnValue='" + colval + "'";
                                        try
                                        {
                                            var rows = odtListsReplace.Select(expression);
                                            if (rows.Count() > 0)
                                            {
                                                string newvalue = rows[0]["change to"].ToString();
                                                if (newvalue == "delete")
                                                { colval = ""; }
                                                else
                                                {
                                                    colval = newvalue;
                                                }
                                            }
                                        }
                                        catch { }
                                        //if (valuesTOReplace.ContainsKey(colval))
                                        //{
                                        //    string newvalue = valuesTOReplace[colval];
                                        //    if (newvalue == "delete")
                                        //    { colval = ""; }
                                        //    else
                                        //    {
                                        //        colval = newvalue;
                                        //    }
                                        //}

                                        if (colval.Contains("\\"))
                                        {
                                            colval = colval.Replace("\\", "\\\\");
                                        }
                                        jsoninputrows = jsoninputrows + "\"" + obj["cols"].Where(x => x["title"].ToString() == colname).ToList()[0]["key"].ToString() + "\":{\"user\":\"" + colval + "\"}";
                                        if (i < nn.AsArray().Count)
                                        {
                                            jsoninputrows = jsoninputrows + ",";
                                        }

                                    }
                                    var addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                    if (addRows == null || addRows.Contains("The SSL connection could not be established, see inner exception"))
                                    {
                                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                    }
                                    if (addRows.Contains("and expected digests"))
                                    {

                                        correctdigest = addRows.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
                                        patchurl = patchurl.Replace(digest, correctdigest);
                                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
                                    }




                                }
                                catch (Exception ex)
                                {
                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                }



                            }
                            else if (child["attributes"]["type"].ToString() == "elnstructureddata")
                            {

                            }
                            else
                                if (child["attributes"]["type"].ToString() == "container" || child["attributes"]["type"].ToString().Contains("layout"))
                            {
                                try
                                {
                                    //same code to fetch subsection children
                                    //addSubSectionDocumetParts(sourceTenantBaseAddress, child["id"].ToString(), dctValues["ID"], dctHeaders11, sourceKey, sourceToken, dbfilePath);
                                    pageIndexSrc = (Convert.ToInt32(pageIndexSrc) + 1).ToString();
                                    //create it as a new page 
                                    string newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    while(newPage.Contains("is out of the bound"))
                                    {
                                        pageIndexSrc = (Convert.ToInt32(pageIndexSrc) - 1).ToString();
                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    }
                                    if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                    {
                                        Thread.Sleep(3000);
                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    }
                                    if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                    {
                                        Thread.Sleep(3000);
                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    }
                                    if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                    {
                                        Thread.Sleep(3000);
                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    }
                                    if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                    {
                                        Thread.Sleep(3000);
                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    }
                                    if (newPage.Contains("error") || newPage.Contains("The SSL connection could not be established") || newPage.Contains("Gateway Timeout"))
                                    {
                                        Thread.Sleep(3000);
                                        newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, dctChildValues["Name"], Convert.ToInt32(pageIndexSrc));
                                    }
                                    JObject trgpage = JObject.Parse(newPage);

                                    trgPageId = trgpage["data"]["attributes"]["id"].ToString();


                                    dctTargetPageIdIndex.Add(trgPageId, trgpage["data"]["attributes"]["index"].ToString());
                                    dctTargetPageIdNames.Add(trgPageId, dctChildValues["Name"]);
                                    dctTargetPageNameIndexId.Add(dctChildValues["Name"] + "###" + pageIndexSrc, trgPageId);
                                }catch(Exception ex)
                                {
                                    Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                                }

                            }
                        }

                        Log.Information("Created child " + dctChildValues["Name"]);
                        Log.Information(currentSpecificExperiment + "," + dctChildValues["ID"] + "," + dctChildValues["Name"] + "," + child["attributes"]["name"].ToString());


                        childCount++;
                        childOffset += childlimit;



                    }
                    catch (Exception ex)
                    {
                        Log.Error(ex, $"Error in processing child with ID {child["id"].ToString()} and Name {child["attributes"]["name"].ToString()}");
                    }
                }




            }
            listResults.Add(dctTargetPageIdIndex);
            listResults.Add(dctTargetPageIdNames);
            listResults.Add(dctTargetPageNameIndexId);
            listResults.Add(childrenIndexes);
            Dictionary<string, string> dctlistPageChildzIndexes = new Dictionary<string, string>();
            dctlistPageChildzIndexes.Add(listPageChildzIndexes[listPageChildzIndexes.Count - 1], listPageChildzIndexes[listPageChildzIndexes.Count - 1]);
            listResults.Add(dctlistPageChildzIndexes);
            listResults.Add(dctChildNameIndex);
            listResults.Add(dctChildNamePage);


            return listResults;
        }

        private static async Task<ServiceCalls.RespMessage> handleAPIErrors(string response,ServiceCalls.RespMessage resp,string url ,string token,string json)
        {
            ServiceCalls.RespMessage newresp = new ServiceCalls.RespMessage();
            Dictionary<string, string> dctHeaders = new()
            {
                //{ "content-type", "application/vnd.api+json" }
            };
            
            int retry = 0;

            if (resp == null)
            {
                if (response == null || response.Contains("The SSL connection could not be established, see inner exception") || response.Contains("Gateway Timeout"))
                {
                    while ((response == null || response.Contains("The SSL connection could not be established, see inner exception")|| response.Contains("Gateway Timeout")) && retry < 15)
                    {
                        if (json == null)
                        {
                            dctHeaders = new()
                            {
                                 { "content-type", "application/vnd.api+json" }
                            };
                            response = ServiceCalls.ServiceCalls.GetContentFromService(url, dctHeaders, token, "token").response;
                        }
                        else
                        {
                            response = ServiceCalls.ServiceCalls.PostContentToServiceToken(url, dctHeaders, json, token);
                        }
                        retry = retry + 1;
                    }
                    newresp.response = response;
                }
            }
            else
            {

                if (resp.response == null || resp.response.Contains("The SSL connection could not be established, see inner exception") || resp.response.Contains("Gateway Timeout"))
                {
                    while ((resp.response == null || resp.response.Contains("The SSL connection could not be established, see inner exception")||resp.response.Contains("Gateway Timeout")) && retry < 15)
                    {
                        if (json == null)
                        {
                            dctHeaders = new()
                            {
                                 { "content-type", "application/vnd.api+json" }
                            };
                            resp = ServiceCalls.ServiceCalls.GetContentFromService(url, dctHeaders, token, "token");
                        }
                        else
                        {
                            resp.response = ServiceCalls.ServiceCalls.PostContentToServiceToken(url, dctHeaders, json, token);
                        }
                        retry = retry + 1;
                    }
                    newresp = resp;
                }

            }
            if (retry == 0)
            {
                if (resp == null)
                {
                    newresp.response = response;
                }
                else
                {
                    newresp = resp;
                }
            }
                return newresp;
        }



        //private async Task addSubSectionDocumetParts(string sourceTenantBaseAddress, string v1, string v2, Dictionary<string, string> dctHeaders11, object value, string sourceTenantBearerToken, string dbfilePath,string ID ,SignalsClientService signalsServiceProxy,string targetTenantBaseAddress, string targetTenantBearerToken, string targetEid,Dictionary<string,string> dctSourcePageIdIndex)
        //{
        //    bool exitloop = false;
        //    int childTotal = 0; int childOffset = 0; int childlimit = 100;
        //    //Get exp Children
        //    try { 
        //    var getResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + ID + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString() + "&order=layout", dctHeaders11, sourceTenantBearerToken, "token");
        //    if (getResponse == null || getResponse.response.Contains("The SSL connection could not be established, see inner exception"))
        //    {
        //        Thread.Sleep(3000);
        //        getResponse = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + ID + "/children?page%5Boffset%5D=" + childOffset.ToString() + "&page%5Blimit%5D=" + childlimit.ToString() + "&order=layout", dctHeaders11, sourceTenantBearerToken, "token");
        //    }
        //    JObject GetResponseObj = JObject.Parse(getResponse.response);
        //    childTotal += GetResponseObj["data"].Children().Count();
        //    var childrn = GetResponseObj["data"].Children().ToList<JToken>();
        //    if (childrn.Count() == 0)
        //    {
        //        exitloop = true;
        //    }
        //    foreach (var child in GetResponseObj["data"].Children())
        //    {
        //        Dictionary<string, string> dctChildValues = new Dictionary<string, string>()
        //                                                {
        //                                                    { "ID", child["id"].ToString() },
        //                                                    { "JsonID", child["id"].ToString().Substring(0, child["id"].ToString().LastIndexOf(":")).Substring(child["id"].ToString().IndexOf(':') + 1) },
        //                                                    { "ExpID", ID },
        //                                                    { "Name", child["attributes"]["name"].ToString() },
        //                                                    { "Data_Type", child["attributes"]["type"].ToString() },
        //                                                    { "Data", sourceTenantBaseAddress + Endpoints.EntitiesEndpoint + child["id"].ToString() + "/export" },
        //                                                    { "Child_History", Endpoints.EntitiesSearchEndpoint + child["id"].ToString() + "/history?depth=-1&page%5Boffset%5D=0&page%5Blimit%5D=100" },
        //                                                    { "Active", child["attributes"]["state"].ToString() },
        //                                                    { "Moved", "0" },
        //                                                    { "Error", "" },
        //                                                };
        //        //sqliteResponse = CommonNew.SqliteDataAccess.AddRow(dbfilePath, "Children", dctChildValues);

        //        //create child and page if necessary in target tenant even if not moving exps, to keep the same structure and be able to move exps with history later if needed
        //        //    SNBContent currentField = SNBContent.CreateContent(archiveSNBExp, SourceTenantAttributes, TargetTenantAttributes);
        //        //create page on target




        //        var childLocationData = ServiceCalls.ServiceCalls.GetContentFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/layout/location", dctHeaders11, sourceTenantBearerToken, "token").response;
        //        JObject jsonChildLocation = JObject.Parse(childLocationData);
        //        string pageidSrc = jsonChildLocation["data"]["attributes"]["pageId"].ToString();
        //        string pageNameSrc = jsonChildLocation["data"]["attributes"]["pageName"].ToString();
        //        string pageIndexSrc = jsonChildLocation["data"]["attributes"]["index"].ToString();
        //        dctSourcePageIdIndex.TryGetValue(pageidSrc, out pageIndexSrc);
        //        string trgPageId = "";


        //        if (dctChildValues["Data_Type"] == "container" || dctChildValues["Data_Type"].Contains("layout"))
        //        {
        //            //create it as a new page 
        //            string newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            JObject trgpage = JObject.Parse(newPage);

        //            trgPageId = trgpage["data"]["attributes"]["id"].ToString();


        //            dctTargetPageIdIndex.Add(trgPageId, trgpage["data"]["attributes"]["index"].ToString());
        //            dctTargetPageIdNames.Add(trgPageId, pageNameSrc);
        //            dctTargetPageNameIndexId.Add(pageNameSrc + "###" + pageIndexSrc, trgPageId);


        //            //addSubSectionDocumetParts(sourceTenantBaseAddress, child["id"].ToString(), dctValues["ID"], dctHeaders11, sourceKey, sourceToken, dbfilePath);


        //            continue;
        //        }

        //        //create page  if not exist on target
        //        if (!dctTargetPageNameIndexId.ContainsKey(pageNameSrc + "###" + pageIndexSrc))
        //        {
        //            while (dctTargetPageNameIndexId.Count < Convert.ToInt32(pageIndexSrc))
        //            {
        //                string emptypageindex = dctTargetPageNameIndexId.Count.ToString();
        //                string emptypagename = dctSourcePageIdNames[dctSourcePageIdIndex.Keys.ToList()[Convert.ToInt32(emptypageindex)]];
        //                string emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
        //                if (emptyPage.Contains("error"))
        //                {
        //                    Thread.Sleep(3000);
        //                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
        //                }
        //                if (emptyPage.Contains("error"))
        //                {
        //                    Thread.Sleep(3000);
        //                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
        //                }
        //                if (emptyPage.Contains("error"))
        //                {
        //                    Thread.Sleep(3000);
        //                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
        //                }
        //                if (emptyPage.Contains("error"))
        //                {
        //                    Thread.Sleep(3000);
        //                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
        //                }
        //                if (emptyPage.Contains("error"))
        //                {
        //                    Thread.Sleep(3000);
        //                    emptyPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, emptypagename, Convert.ToInt32(emptypageindex));
        //                }
        //                JObject trgpageempty = JObject.Parse(emptyPage);

        //                trgPageId = trgpageempty["data"]["attributes"]["id"].ToString();


        //                dctTargetPageIdIndex.Add(trgPageId, trgpageempty["data"]["attributes"]["index"].ToString());
        //                dctTargetPageIdNames.Add(trgPageId, emptypagename);
        //                dctTargetPageNameIndexId.Add(emptypagename + "###" + emptypageindex, trgPageId);
        //            }
        //            string newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            if (newPage.Contains("error"))
        //            {
        //                Thread.Sleep(3000);
        //                newPage = await signalsServiceProxy.CreatePageAsync(targetTenantBaseAddress, targetTenantBearerToken, targetEid, pageNameSrc, Convert.ToInt32(pageIndexSrc));
        //            }
        //            JObject trgpage = JObject.Parse(newPage);

        //            trgPageId = trgpage["data"]["attributes"]["id"].ToString();


        //            dctTargetPageIdIndex.Add(trgPageId, trgpage["data"]["attributes"]["index"].ToString());
        //            dctTargetPageIdNames.Add(trgPageId, pageNameSrc);
        //            dctTargetPageNameIndexId.Add(pageNameSrc + "###" + pageIndexSrc, trgPageId);


        //        }
        //        if (trgPageId == "")
        //        {
        //            dctTargetPageNameIndexId.TryGetValue(pageNameSrc + "###" + pageIndexSrc, out trgPageId);
        //        }

        //        string srcChildIndex = await signalsServiceProxy.GetLocationIndexAsync(sourceTenantBaseAddress, sourceTenantBearerToken, dctChildValues["ID"]);
        //        JsonNode jsonChildIndexNode = JsonNode.Parse(srcChildIndex);
        //        string childIndex = jsonChildIndexNode["data"]["attributes"]["index"].ToString();
        //        if (!childrenIndexes.ContainsKey(dctChildValues["Name"]))
        //        {
        //            childrenIndexes.Add(dctChildValues["Name"], childIndex);
        //        }
        //        if (!listPageChildzIndexes.Contains(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc))
        //        {
        //            listPageChildzIndexes.Add(dctChildValues["Name"] + ", " + childIndex + "," + trgPageId + "," + pageNameSrc + "," + pageIndexSrc);
        //        }
        //        if (!dctChildNameIndex.ContainsKey(dctChildValues["Name"]))
        //        {
        //            dctChildNameIndex.Add(dctChildValues["Name"], childIndex);
        //        }
        //        if (!dctChildNamePage.ContainsKey(dctChildValues["Name"]))
        //        {
        //            dctChildNamePage.Add(dctChildValues["Name"], trgPageId);
        //        }
        //        //string    mimetype = "";
        //        //    try
        //        //    {
        //        //        mimetype = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
        //        //    }
        //        //    catch (Exception ex)
        //        //    {
        //        //        Console.WriteLine($"Stack Trace: {ex.StackTrace}/ /{ex.Message}");

        //        //    }
        //        Dictionary<string, string> dctHeaders111 = new()
        //        {
        //            {  "content-type", "application/octet-stream" }
        //                            };

        //        //Export exp child

        //        string getURL = sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export";
        //        Common.Models.MessageResponse getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(getURL, dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
        //        //if (child["attributes"]["type"].ToString() == "chemicalDrawing")
        //        //{
        //        //    getURL = getURL + "?format=cdxml";
        //        //}



        //        //getResponse = ServiceCalls.GetStreamFromService(sourceURL + "/api/rest/v1.0/entities/" + child.ID + "/export", dctHeaders, sourceKey, isText, null);
        //        string md5Hash = "";
        //        string data = "";
        //        string ext = "";
        //        //check if uploadrescource
        //        //special huge files require other fetching api url

        //        //in some cases we require to get the file from contents api
        //        if (getChildResponse.Status == Constants.StatusFailed)
        //        {
        //            string type = "";
        //            if (dctChildValues["ID"].StartsWith("uploadedResource:"))
        //            {
        //                type = "uploadedResource:";
        //            }
        //            else if (dctChildValues["ID"].StartsWith("imageResource:"))
        //            {
        //                type = "imageResource:";
        //            }
        //            if (type != "")
        //            {
        //                getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/v1.0/entities/contents/" + dctChildValues["ID"] + "/" + dctChildValues["ID"].Replace(type, "").Replace(":eln", "") + ":0/0/contents/" + pageNameSrc + "-" + dctChildValues["Name"], dctHeaders11, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

        //                if (getChildResponse.Status == Constants.StatusFailed)
        //                {
        //                    string fname = Uri.EscapeDataString((pageNameSrc + "-" + dctChildValues["Name"]).Replace(" / ", "_"));

        //                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/v1.0/entities/contents/" + dctChildValues["ID"] + "/" + dctChildValues["ID"].Replace(type, "").Replace(":eln", "") + ":0/0/contents/" + fname, dctHeaders11, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

        //                }
        //            }
        //        }



        //        //If Failed, get from fix folder
        //        if (getChildResponse.Status == Constants.StatusFailed)
        //        {



        //        }
        //        //If child exported successfully
        //        else if (getChildResponse.Status == Constants.StatusCompleted)
        //        {
        //            string index = "";
        //            if (dctChildNamePage != null)
        //            {
        //                trgPageId = dctChildNamePage[dctChildValues["Name"]];
        //            }
        //            if (dctTargetPageIdNames != null)
        //            {
        //                index = dctChildNameIndex[dctChildValues["Name"]];
        //            }
        //            string tempFilePath = Path.Combine(Path.GetTempPath(), dctChildValues["ID"].Replace(":", "").Replace("-", "") + ext);
        //            if (child["attributes"]["type"].ToString() == "viewonly" || child["attributes"]["type"].ToString() == "excel" || child["attributes"]["type"].ToString() == "pdf" || child["attributes"]["type"].ToString() == "imageResource" || child["attributes"]["type"].ToString() == "uploadedResource" || child["attributes"]["type"].ToString() == "presentation")
        //            {
        //                getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService2(getURL, dctHeaders111, null, dctChildValues["ID"].Replace(":", "").Replace("-", ""), sourceTenantBearerToken).Result;

        //                //get mime type
        //                string contentType = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
        //                string fname = dctChildValues["Name"];// entity.Name.Replace("#","").Replace("/","");
        //                bool rename = false;
        //                tempFilePath = getChildResponse.Data;
        //                // System.IO.File.WriteAllBytes(tempFilePath, Encoding.UTF8.GetBytes(getChildResponse.Data));// Convert.FromBase64String(getChildResponse.Data));

        //                if (dctChildValues["Name"].Contains("#") || dctChildValues["Name"].Contains("/"))
        //                {
        //                    fname = dctChildValues["Name"].Replace("#", "").Replace("/", "");
        //                    rename = true;
        //                }

        //                string res = "";
        //                if (trgPageId == "")
        //                {
        //                    res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                }
        //                else
        //                {
        //                    if (index == "")
        //                    { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
        //                    else
        //                    {
        //                        res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                    }
        //                }
        //                if (res.Contains("Unexpected Error: Object reference not set to an instance of an object."))
        //                {
        //                    res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                }
        //                string fileeid = "";
        //                if (res == null || res.Contains("The SSL connection could not be established, see inner exception"))
        //                {
        //                    if (trgPageId == "")
        //                    {
        //                        res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                    }
        //                    else
        //                    {
        //                        if (index == "")
        //                        { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
        //                        else
        //                        {
        //                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                        }
        //                    }

        //                }


        //                if (res != null)
        //                {

        //                    if (res.Contains("Digest is mismatch"))
        //                    {
        //                        if (trgPageId == "")
        //                        {
        //                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                        }
        //                        else
        //                        {
        //                            if (index == "")
        //                            { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
        //                            else
        //                            {
        //                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                            }
        //                        }



        //                    }
        //                    if (res == null || res.Contains("The SSL connection could not be established, see inner exception") || res.Contains("Digest is mismatch"))
        //                    {
        //                        if (trgPageId == "")
        //                        {
        //                            res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                        }
        //                        else
        //                        {
        //                            if (index == "")
        //                            { res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&force=true", tempFilePath, targetTenantBearerToken, contentType); }
        //                            else
        //                            {
        //                                res = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + $"{SignalsExternalEndPoints.Entities}/{targetEid}/children/{fname}?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                            }
        //                        }


        //                    }

        //                    bool isGuid = Guid.TryParse(res.Split(':')[1], out Guid checkIfGuid);
        //                    if (isGuid)
        //                    {
        //                        fileeid = res;
        //                    }
        //                    else
        //                    {
        //                        JObject jobj = JObject.Parse(res);
        //                        fileeid = jobj["data"]["id"]!.ToString();
        //                    }

        //                    if (rename)
        //                    {

        //                        string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + dctChildValues["Name"] + "\"       }     }       ] }";
        //                        string results = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + fileeid + "/properties?force=true", dctHeaders11, jsoninput, null, targetTenantBearerToken);
        //                    }
        //                }
        //            }
        //            else if (child["attributes"]["type"].ToString() == "text")
        //            {
        //                ext = ".html";
        //                tempFilePath += ext;
        //                System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);

        //                string fname = dctChildValues["Name"];// entity.Name.Replace("#","").Replace("/","");
        //                bool rename = false;


        //                if (dctChildValues["Name"].Contains("#") || dctChildValues["Name"].Contains("/"))
        //                {
        //                    fname = dctChildValues["Name"].Replace("#", "").Replace("/", "");
        //                    rename = true;
        //                }
        //                string contentType = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);

        //                string fId = await signalsServiceProxy.UploadFieldContents(dctChildValues["Data_Type"]!.ToString(), targetEid, tempFilePath, contentType, fname, trgPageId, index, skipLinks);

        //                if (rename)
        //                {

        //                    string jsoninput = "{   \"data\": [     {       \"attributes\": {         \"name\": \"Name\",         \"value\": \"" + dctChildValues["Name"] + "\"       }     }       ] }";
        //                    string results = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + fId + "/properties?force=true", dctHeaders11, jsoninput, null, targetTenantBearerToken);
        //                }
        //            }
        //            else if (child["attributes"]["type"].ToString() == "table")
        //            {
        //                try
        //                {
        //                    bool updateJson = false;
        //                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;
        //                    string datajson = Encoding.UTF8.GetString(Convert.FromBase64String(getChildResponse.Data));
        //                    System.IO.File.WriteAllBytes(tempFilePath, Convert.FromBase64String(getChildResponse.Data));
        //                    //Read the json created on the temp directory
        //                    string jsonString = File.ReadAllText(tempFilePath);


        //                    JsonNode json = JsonNode.Parse(jsonString);



        //                    List<string> listTargetValue = new List<string>();
        //                    List<string> listLinkColId = new List<string>();
        //                    // Find GUID where editor is "link"
        //                    //JsonNode? configNode = json["config"]?["col"];
        //                    //var configNode = json["columns"];
        //                    string linkGuid = "";

        //                    //overwrite the json file
        //                    if (updateJson)
        //                    { File.WriteAllText(tempFilePath, json.ToString()); }

        //                    var srctemplate = dctChildValues["Name"];// await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());

        //                    bool foundTemplate = dctTemplatesTables.TryGetValue(srctemplate, out string templateid);
        //                    if (!foundTemplate)
        //                    {
        //                        //try to find template by columns keys if name matching not found
        //                        foreach (var temp in dctTemplatesTables)
        //                        {
        //                            string tempJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + temp.Value + "/export", new Dictionary<string, string>(), targetTenantBearerToken, "token").response;
        //                            JObject tempJsonObj = JObject.Parse(tempJson);
        //                            var tempCols = tempJsonObj["columns"];
        //                            //if (JToken.DeepEquals(tempCols, json.AsObject()["columns"]))
        //                            //{
        //                            //    templateid = temp.Value;
        //                            //    foundTemplate = true;
        //                            //    break;
        //                            //}
        //                        }
        //                    }
        //                    //   var trgtemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(srctemplate, "grid");
        //                    Dictionary<string, string> dctHeaders = new()
        //                    {
        //                        //{ "content-type", "application/vnd.api+json" }
        //                    };

        //                    //create grid on target
        //                    string creategridurl = targetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + templateid + "&pageId=" + trgPageId + "&pageOffset=" + index;
        //                    string creategridjson = "{\"type\":\"grid\",\"name\":\"" + dctChildValues["Name"] + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + dctChildValues["ID"] + "\\\"}\",\"ancestors\":[{\"eid\":\"" + targetEid + "\",\"name\":\"" + currentSpecificExperiment + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
        //                    var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
        //                    if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established"))
        //                    {
        //                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
        //                    }
        //                    if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established"))
        //                    {
        //                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
        //                    }
        //                    JObject createdgridobj = JObject.Parse(createdgrid);
        //                    string patchurl = targetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
        //                    dctHeaders = new()
        //                                {
        //                                     { "content-type", "application/json" }
        //                                };
        //                    // var cols = "{\"cols\":" + json["columns"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
        //                    var cols = json.ToJsonString();// ["columns"].ToString();
        //                                                   //get columns keys from template
        //                    var templateJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + templateid + "/export", dctHeaders, targetTenantBearerToken, "token");
        //                    //JObject templateObj = JObject.Parse(templateJson.response);


        //                    //var addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
        //                    string correctdigest = "";
        //                    //first try will return error digest with the correct digest in the message so extract it and retry
        //                    string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
        //                    string splitstring = arr22[1];
        //                    string digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);
        //                    //if (addColumns == null || addColumns.Contains("The SSL connection could not be established, see inner exception"))
        //                    //{
        //                    //    addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
        //                    //}
        //                    //if (addColumns.Contains("and expected digests"))
        //                    //{

        //                    //    correctdigest = addColumns.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
        //                    //    patchurl = patchurl.Replace(digest, correctdigest);
        //                    //    addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
        //                    //}
        //                    if (correctdigest == "")
        //                    {
        //                        correctdigest = digest;
        //                    }
        //                    //add rows from csv
        //                    JsonNode nn = JsonNode.Parse(json.ToJsonString());
        //                    //JObject obj = JObject.Parse(exportedjson);
        //                    var gridcolumnsKeys = ServiceCalls.ServiceCalls.GetContentFromService(patchurl, dctHeaders, targetTenantBearerToken, "token");
        //                    JObject obj = JObject.Parse(gridcolumnsKeys.response);
        //                    string jsoninputrows = ",\"rows\":[{";
        //                    var resultJsonWithRows = MergeJson(json.ToString(), gridcolumnsKeys.response);
        //                    var addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
        //                    if (addRows1 == null || addRows1.Contains("The SSL connection could not be established, see inner exception"))
        //                    {
        //                        addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
        //                    }
        //                    if (addRows1.Contains("and expected digests"))
        //                    {

        //                        correctdigest = addRows1.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
        //                        patchurl = patchurl.Replace(digest, correctdigest);
        //                        addRows1 = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, resultJsonWithRows.ToString(), null, targetTenantBearerToken);
        //                    }

        //                }
        //                catch (Exception ex)
        //                {
        //                }
        //            }
        //            else if (child["attributes"]["type"].ToString() == "chemicalDrawing")
        //            {
        //                getChildResponse = ServiceCalls.ServiceCalls.GetCDXMLFromService(getURL + "?format=cdxml", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

        //                ext = ".cdxml";
        //                tempFilePath += ext;
        //                System.IO.File.WriteAllText(tempFilePath, getChildResponse.Data);
        //                //byte[] byts = Convert.FromBase64String(getChildResponse.Data.Replace("\r","").Replace("\n","").Trim());
        //                //System.IO.File.WriteAllBytes(tempFilePath, byts);
        //                string mimetype = "";
        //                try
        //                {
        //                    mimetype = ServiceCalls.ServiceCalls.HeadServiceCallType(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", new Dictionary<string, string>(), "", sourceTenantBearerToken);
        //                }
        //                catch (Exception ex)
        //                {
        //                    Console.WriteLine($"Stack Trace: {ex.StackTrace}/ /{ex.Message}");

        //                }



        //                string contentType = mimetype;
        //                if (trgPageId != "")
        //                {

        //                    var r = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/children/" + dctChildValues["Name"] + "?pageId=" + trgPageId + "&pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);
        //                }
        //                else
        //                {
        //                    var r = await SignalsCommonHttpMethods.UploadFile(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + targetEid + "/children/" + dctChildValues["Name"] + "?pageOffset=" + index + "&force=true", tempFilePath, targetTenantBearerToken, contentType);

        //                }

        //                //}
        //                //else
        //                //{

        //                //}
        //            }
        //            else if (child["attributes"]["type"].ToString() == "list")
        //            {
        //                try
        //                {
        //                    bool updateJson = false;
        //                    getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;

        //                    if (getChildResponse.Data == null || getChildResponse.Data.Contains("The SSL connection could not be established"))
        //                    {
        //                        getChildResponse = ServiceCalls.ServiceCalls.GetStreamFromService(sourceTenantBaseAddress + "/api/rest/v1.0/entities/" + dctChildValues["ID"] + "/export", dctHeaders111, null, dctChildValues["ID"].StartsWith("text:"), sourceTenantBearerToken).Result;


        //                    }
        //                    string datajson = Encoding.UTF8.GetString(Convert.FromBase64String(getChildResponse.Data));
        //                    System.IO.File.WriteAllBytes(tempFilePath, Convert.FromBase64String(getChildResponse.Data));
        //                    //Read the json created on the temp directory
        //                    string jsonString = File.ReadAllText(tempFilePath);


        //                    // JObject json = JObject.Parse(jsonString);
        //                    JsonNode json = JsonNode.Parse(jsonString);
        //                    //first try to get the template by name
        //                    //string[] tablesTemplates = File.ReadAllLines(@"C:\temp\SDEV\GridTemplatesColumnsKeys.csv");
        //                    //List<string> matchingTemplatesNames = tablesTemplates.Where(x => dctChildValues["Name"].StartsWith(x.Split(',')[0])).ToList();
        //                    ////filter out the template names by checking if the columns match with the table processed
        //                    //foreach (var col in json["columns"])
        //                    //{

        //                    //}


        //                    List<string> listTargetValue = new List<string>();
        //                    List<string> listLinkColId = new List<string>();
        //                    // Find GUID where editor is "link"
        //                    //JsonNode? configNode = json["config"]?["col"];
        //                    //var configNode = json["columns"];
        //                    string linkGuid = "";
        //                    //if (configNode != null)
        //                    //{
        //                    //    foreach (var property in configNode.AsObject())
        //                    //    {
        //                    //        if (property.Value?["editor"]?.ToString() == "link")
        //                    //        {
        //                    //            linkGuid = property.Key;
        //                    //            listLinkColId.Add(linkGuid);

        //                    //        }
        //                    //    }
        //                    //}


        //                    //overwrite the json file
        //                    if (updateJson)
        //                    { File.WriteAllText(tempFilePath, json.ToString()); }

        //                    var srctemplate = dctChildValues["Name"];// await GetEntityByIdAsync(entity.SourceTenantAttributes["systemTemplate"]["eid"].ToString());

        //                    bool foundTemplate = dctTemplatesTables.TryGetValue(srctemplate, out string templateid);
        //                    if (!foundTemplate)
        //                    {
        //                        //try to find template by columns keys if name matching not found
        //                        foreach (var temp in dctTemplatesTables)
        //                        {
        //                            string tempJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + temp.Value + "/export", new Dictionary<string, string>(), targetTenantBearerToken, "token").response;
        //                            JObject tempJsonObj = JObject.Parse(tempJson);
        //                            var tempCols = tempJsonObj["columns"];
        //                            //if (JToken.DeepEquals(tempCols, json.AsObject()["columns"]))
        //                            //{
        //                            //    templateid = temp.Value;
        //                            //    foundTemplate = true;
        //                            //    break;
        //                            //}
        //                        }
        //                    }
        //                    //   var trgtemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(srctemplate, "grid");
        //                    Dictionary<string, string> dctHeaders = new()
        //                    {
        //                        //{ "content-type", "application/vnd.api+json" }
        //                    };

        //                    //create grid on target
        //                    string creategridurl = targetTenantBaseAddress + "/api/v1.0/entities?application=eln&sourceEid=" + templateid + "&pageId=" + trgPageId + "&pageOffset=" + index;
        //                    string creategridjson = "{\"type\":\"grid\",\"name\":\"" + dctChildValues["Name"] + "\",\"flags\":{\"isTemplate\":false,\"isSystem\":false},\"layout\":\"{\\\"id\\\":\\\"" + dctChildValues["ID"] + "\\\"}\",\"ancestors\":[{\"eid\":\"" + targetEid + "\",\"name\":\"" + currentSpecificExperiment + "\",\"type\":\"experiment\",\"digest\":\"43422436\"}]}";
        //                    var createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
        //                    if (createdgrid == null || createdgrid.Contains("The SSL connection could not be established, see inner exception"))
        //                    {
        //                        createdgrid = ServiceCalls.ServiceCalls.PostContentToServiceToken(creategridurl, dctHeaders, creategridjson, targetTenantBearerToken);
        //                    }
        //                    JObject createdgridobj = JObject.Parse(createdgrid);
        //                    string patchurl = targetTenantBaseAddress + createdgridobj["data"]["link"].ToString();
        //                    dctHeaders = new()
        //                                {
        //                                     { "content-type", "application/json" }
        //                                };
        //                    // var cols = "{\"cols\":" + json["columns"].ToJsonString().TrimStart('{').TrimEnd('}') + ",\"config\":{\"version\":3},\"rows\":[]}";// ToString();
        //                    var cols = json.ToJsonString();// ["columns"].ToString();
        //                                                   //get columns keys from template
        //                    var templateJson = ServiceCalls.ServiceCalls.GetContentFromService(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + templateid + "/export", dctHeaders, targetTenantBearerToken, "token");
        //                    //JObject templateObj = JObject.Parse(templateJson.response);


        //                    var addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
        //                    string correctdigest = "";
        //                    //first try will return error digest with the correct digest in the message so extract it and retry
        //                    string[] arr22 = patchurl.Split(new string[] { "/contents/" }, StringSplitOptions.RemoveEmptyEntries);
        //                    string splitstring = arr22[1];
        //                    string digest = splitstring.Substring(splitstring.LastIndexOf("/") + 1);
        //                    if (addColumns == null || addColumns.Contains("The SSL connection could not be established, see inner exception"))
        //                    {
        //                        addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
        //                    }
        //                    if (addColumns.Contains("and expected digests"))
        //                    {

        //                        correctdigest = addColumns.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
        //                        patchurl = patchurl.Replace(digest, correctdigest);
        //                        addColumns = ServiceCalls.ServiceCalls.PatchProp(patchurl, dctHeaders, cols, null, targetTenantBearerToken);
        //                    }
        //                    if (correctdigest == "")
        //                    {
        //                        correctdigest = digest;
        //                    }
        //                    //add rows from csv
        //                    JsonNode nn = JsonNode.Parse(json.ToJsonString());
        //                    //JObject obj = JObject.Parse(exportedjson);
        //                    var gridcolumnsKeys = ServiceCalls.ServiceCalls.GetContentFromService(patchurl, dctHeaders, targetTenantBearerToken, "token");
        //                    JObject obj = JObject.Parse(gridcolumnsKeys.response);
        //                    string jsoninputrows = ",\"rows\":[{";


        //                    for (int i = 0; i < nn.AsArray().Count; i++)
        //                    {
        //                        JObject n = JObject.Parse(nn[i].ToString());
        //                        string colname = n["label"] == null ? n["name"].ToString() : n["label"].ToString();// ((Newtonsoft.Json.Linq.JProperty)nn[i]).Name;
        //                        string colval = n["value"].ToString();// ((Newtonsoft.Json.Linq.JProperty)nn[i]).Value.ToString();
        //                        jsoninputrows = jsoninputrows + "\"" + obj["cols"].Where(x => x["title"].ToString() == colname).ToList()[0]["key"].ToString() + "\":{\"user\":\"" + colval + "\"}";
        //                        if (i < nn.AsArray().Count)
        //                        {
        //                            jsoninputrows = jsoninputrows + ",";
        //                        }

        //                    }
        //                    var addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
        //                    if (addRows == null || addRows.Contains("The SSL connection could not be established, see inner exception"))
        //                    {
        //                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
        //                    }
        //                    if (addRows.Contains("and expected digests"))
        //                    {

        //                        correctdigest = addRows.Split(new string[] { "expected digests (" }, StringSplitOptions.RemoveEmptyEntries)[1].Split(')')[0];
        //                        patchurl = patchurl.Replace(digest, correctdigest);
        //                        addRows = ServiceCalls.ServiceCalls.PatchProp(patchurl + "?digest=" + correctdigest, dctHeaders, gridcolumnsKeys.response.Substring(0, gridcolumnsKeys.response.Length - 1) + jsoninputrows.TrimEnd(',') + "}]}", null, targetTenantBearerToken);
        //                    }



        //                }
        //                catch (Exception ex)
        //                {
        //                }

        //            }
        //            else if (child["attributes"]["type"].ToString() == "elnstructureddata")
        //            {

        //            }
        //            else
        //                if (child["attributes"]["type"].ToString() == "container")
        //            {
        //                //same code to fetch subsection children
        //                //addSubSectionDocumetParts(sourceTenantBaseAddress, child["id"].ToString(), dctValues["ID"], dctHeaders11, sourceKey, sourceToken, dbfilePath);

        //                //end same code

        //            }
        //        }
        //        childCount++;
        //        childOffset += childlimit;


        //        //if (createEntityInTargetTenant.Outcome != OutcomeType.Failure)
        //        //{
        //        //    Log.Information("Experiment '" + archiveSNBExp.Name + "' created in target tenant ");

        //        //}
        //        //else
        //        //    if (createEntityInTargetTenant.Outcome == OutcomeType.Failure)
        //        //{
        //        //    //string err = await createEntityInTargetTenant.FinalHandledResult.Content.ReadAsStringAsync();

        //        //    try
        //        //    {


        //        //    }
        //        //    catch (Exception ex)
        //        //    {

        //        //    }
        //        //}


        //    }



        //}catch(Exception ex)
        //    {
        //    }
        //}

        public static JsonObject MergeJson(string json1, string json2, string tableeid, string tablename, DataTable valuesTOReplace)
        {

            var j1 = JsonNode.Parse(json1).AsObject();
            var j2 = JsonNode.Parse(json2).AsObject();

            var cols = j2["cols"].AsArray();
            // Build lookup: title -> key
            var colMap = cols
     .ToDictionary(
     c => c["title"].ToString(),
     c => c["key"].ToString()
     );

            var rowsArray = new JsonArray();



            foreach (var row in j1["rows"].AsArray())
            {
                var newRow = new JsonObject();

                // Generate row id
                newRow["_id"] = Guid.NewGuid().ToString();



                foreach (var cell in row["cells"].AsArray())
                {
                    string name = cell["name"].ToString();


                    //skip if column is customer
                    if (name.ToLower().Contains("customer"))
                    {
                        continue;
                    }



                    string value = cell["value"]?.ToString();
                    try
                    {
                        string expression = "TableName ='" + tablename + "'" + " and TableId='" + tableeid + "'" + " and ColumnName='" + name + "'" + "and ColumnValue='" + value + "'";
                        var rows = valuesTOReplace.Select(expression);
                        if (rows.Count() > 0)
                        {
                            string newvalue = rows[0]["change to"].ToString();
                            if (newvalue == "delete")
                            { value = ""; }
                            else
                            {
                                value = newvalue;
                            }
                        }
                    }
                    catch (Exception ex)
                    {


                    }
                    //if(valuesTOReplace.ContainsKey(value))
                    //{
                    //    string newvalue = valuesTOReplace[value];
                    //    if (newvalue == "delete")
                    //    { value = ""; }
                    //    else
                    //    {
                    //        value = newvalue;
                    //    }
                    //}



                    if (colMap.TryGetValue(name, out string key))
                    {
                        newRow[key] = new JsonObject
                        {
                            ["user"] = value
                        };
                    }
                }



                rowsArray.Add(newRow);
            }



            // Add rows to json2
            j2["rows"] = rowsArray;



            return j2;

        }
        private void PrepareEntityAttributesForTargetTenant(ISNBEntity? entity)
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


        /// <summary>
        /// Identify if the experiment is in voided state
        /// </summary>
        /// <param name="currentExperiment"></param>
        /// <returns></returns>
        private bool IsVoided(SNBExperiment currentExperiment)
        {

            if (currentExperiment != null)
            {
                // Find the entry where "state" exists
                var stateEntry = currentExperiment.SourceTenantAttributes?.FirstOrDefault(attr => attr.Key == "state");
                string stateValue = "";
                if (stateEntry.HasValue)
                {
                    var stateValueNode = stateEntry.Value.Value;
                    stateValue = stateValueNode?.ToString();
                }

                if (stateValue == "voided")
                {
                    return true;
                }
            }
            return false;
        }

        private string GetSourceExperimentTemplate(JsonObject? SourceTenantAttributes)
        {
            string templateId = "";
            if (SourceTenantAttributes != null && SourceTenantAttributes is JsonObject jsonObject)
            {
                if (jsonObject.TryGetPropertyValue("systemTemplate", out var eidNode))
                {
                    if (eidNode is JsonObject jsonObj)
                    {
                        if (jsonObj.TryGetPropertyValue("eid", out var eid))
                        {
                            templateId = eid?.ToString();
                        }
                    }
                }
            }
            return templateId;
        }

        private async Task<SNBTemplate> GetExperimentTemplate(SNBExperiment currentExperimentWithoutNotebook, SignalsClientService signalsServiceProxy)
        {
            try
            {
                string experimentTemplateId = GetSourceExperimentTemplate(currentExperimentWithoutNotebook.SourceTenantAttributes);
                string templateName = await signalsServiceProxy.GetEntityByIdApikEyAsync(experimentTemplateId);
                //templateName = templateName.TrimStart();
                //pesto templates
                if (templateName == "EL-CN-S2B Analytical Lab" || templateName == "EL-BQ2-B Analytical Lab" || templateName == "EL-DQ2-B Analytical Lab" || templateName == "EL-IIE-B Analytical Lab" || templateName == "EL-CIE-B Analytical Lab")
                {
                    templateName = "EL-CN-S2B Analytical Lab";
                }
                if (templateName == "EL-CN-S2C Integrated Technology Solutions" || templateName == "EL-BQ2-C Integrated Technology Solutions" || templateName == "EL-DQ2-C Integrated Technology Solutions" || templateName == "EL-IIE-C Integrated Technology Solutions" || templateName == "EL-CIE-C Integrated Technology Solutions" || templateName == "EL-CN-S7 Semi Materials" || templateName == "EL-BQ2 Semi Materials" || templateName == "EL-CN-S5 Semi Materials China-EHS&S")
                {
                    templateName = "EL-CN-S2C Integrated Technology Solutions";
                }

                if (templateName == "DEFAULT_EXPERIMENT")
                {
                    templateName = "General Research - Migration";
                }

                if (templateName == "General Research")
                {
                    templateName = "General Research - Migration";
                }
                if (templateName == "General External Research")
                {
                    templateName = "General External Research - Migration";
                }
                if (templateName == "TF_Study_Root (build 01-NOV-2022)")
                {
                    templateName = "TF_Study_Root (build 01-NOV-2022) - Migration";
                }
                if (templateName == "IP Compliance Checklist Template (build 11-MAY-2022)")
                {
                    templateName = "IP Compliance Checklist Template (build 11-MAY-2022) - Migration";
                }
                return await signalsServiceProxy.GetTemplateMetadataByNameAsync(templateName, "experiment");
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Process Failed");
                return null;
            }
        }

        private async Task<SNBTemplate> GetJournalTemplate(SNBJournal currentJournal, SignalsClientService signalsServiceProxy)
        {
            try
            {
                string experimentTemplateId = GetSourceExperimentTemplate(currentJournal.SourceTenantAttributes);
                string templateName = await signalsServiceProxy.GetEntityByIdAsync(experimentTemplateId);
                templateName = templateName.TrimStart();
                return await signalsServiceProxy.GetTemplateMetadataByNameAsync(templateName, "journal");
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Process Failed");
                return null;
            }
        }

        /// <summary>
        /// Set the Text property of the control received as parameter, since it 
        /// runs outside the same thread, we have to do it using delegates.
        /// </summary>
        /// <param name="control"></param>
        /// <param name="text"></param>
        private void SetControlText(Control control, string text)
        {
            if (control.InvokeRequired)
                control.Invoke(new SetControlTextCallBack(SetControlText), new object[] { control, text });
            else
                control.Text = text;
        }

        /// <summary>
        /// Enable or disable the Enabled property of the control received as parameter, since it 
        /// runs outside the same thread, we have to do it using delegates.
        /// </summary>
        /// <param name="control"></param>
        /// <param name="isEnabled"></param>
        private void SetControlEnabledState(Control control, bool isEnabled)
        {
            if (control.InvokeRequired)
                control.Invoke(new SetControlEnabledStateCallBack(SetControlEnabledState), new object[] { control, isEnabled });
            else
                control.Enabled = isEnabled;
        }

        private bool ValidateParameters()
        {
            if (!string.IsNullOrWhiteSpace(SourceTenantBaseUrlTextBox.Text))
            {
                if (!string.IsNullOrWhiteSpace(SourceTenantBearerTokenTextBox.Text))
                {
                    if (!string.IsNullOrWhiteSpace(TargetTenantBaseUrlTextBox.Text))
                    {
                        if (!string.IsNullOrWhiteSpace(TargetTenantBearerTokenTextBox.Text))
                        {
                            //if (!string.IsNullOrWhiteSpace(TargetTenantJournalTemplateTextBox.Text))
                            //{
                            //    if (!string.IsNullOrEmpty(TargetTenantExperimentTemplateTextBox.Text))
                            //    {
                            if (!string.IsNullOrWhiteSpace(ControlFileTextBox.Text))
                            {
                                if (File.Exists(ControlFileTextBox.Text))
                                {
                                    TransferProcessLogRichTextBox.Text = string.Empty;
                                    return true;
                                }
                                else
                                    MessageBox.Show("Control file '" + ControlFileTextBox.Text + "' path is not valid", "Invalid Control File", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                                MessageBox.Show("Please select a control file (*.xlsx)", "Missing Control File", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //    }
                            //    else
                            //        MessageBox.Show("Please provide the experiment template name.", "Missing Experiment Template", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //}
                            //else
                            //    MessageBox.Show("Please provide the journal template name", "Missing Journal Template", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                            MessageBox.Show("Please provide the API Key for the Target tenant.", "Missing Information.", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                        MessageBox.Show("Please provide the Url for the Target tenant.", "Missing Information.", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                    MessageBox.Show("Please provide the API Key for the Source tenant.", "Missing Information.", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
                MessageBox.Show("Please provide the Url for the Source tenant.", "Missing Information.", MessageBoxButtons.OK, MessageBoxIcon.Information);

            return false;
        }

        private async Task<string> GetExperimentTemplateFields(SNBTemplate experimentTemplate, SignalsClientService signalsServiceProxy)
        {
            try
            {

                return await signalsServiceProxy.GetTemplateFieldsByIdAsync(experimentTemplate.TargetTenantUniqueIdentifier);
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Process Failed");
                return null;
            }
        }

        private async Task setMigrationProperties(SNBExperiment experiment, SNBTemplate experimentTemplate, SignalsClientService signalsServiceProxy)
        {
            // Ensure sourceTenantAttributes and createdBy exist
            JsonObject? sourceTenantAttributes = experiment.SourceTenantAttributes;
            string? modifiedAt = sourceTenantAttributes?["modifiedAt"]?.ToString();
            string experimentName = experiment.Name;

            //get template fields
            var experimentsTemplateFields = await GetExperimentTemplateFields(experimentTemplate, signalsServiceProxy);

            // Ensure targetTenantAttributes and fields exist
            if (experimentTemplate != null)
            {
                if (!experimentTemplate.TargetTenantAttributes.ContainsKey("fields"))
                {
                    experimentTemplate.TargetTenantAttributes["fields"] = new JsonObject();
                }
                //lit
                //if (experimentTemplate.TargetTenantAttributes["fields"] is JsonObject fields && sourceTenantAttributes["fields"] is JsonObject srcfields)
                //{  
                //    fields["Legacy Modified Date"] = modifiedAt;
                //}

                if (!experiment.SourceTenantAttributes.ContainsKey("name"))
                {
                    experiment.SourceTenantAttributes["name"] = "";
                }

                experiment.SourceTenantAttributes!["name"] = experimentName;
            }
        }

        #endregion

        #region Events

        private void BrowseControlFileButton_Click(object sender, EventArgs e)
        {
            using OpenFileDialog openDialogForControlFile = new();
            openDialogForControlFile.Filter = "Excel File | *.xlsx";
            if (openDialogForControlFile.ShowDialog() == DialogResult.OK)
                ControlFileTextBox.Text = openDialogForControlFile.FileName;
        }

        private void ExitToolStripMenuItem_Click(object sender, EventArgs e)
        {
            try
            {
                if (mainTask != null)
                {
                    if (mainTaskCancellationSourceToken != null)
                    {
                        if (!mainTaskCancellationSourceToken.IsCancellationRequested)
                            mainTaskCancellationSourceToken.Cancel();
                    }
                    mainTask.Wait();
                }
            }
            catch (Exception ex)
            {
                Log.Error(ex, "Main Task Failed");
            }
            finally
            {
                System.Windows.Forms.Application.Exit();
            }
        }

        private void ExperimentTemplateFieldsDataGridView_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            if (e.ColumnIndex == ExperimentFieldsDataGridViewValueColumnIndex)
            {
                if (TemplateFieldsDataGridView.Columns[ExperimentFieldsDataGridViewValueColumnIndex] is DataGridViewComboBoxColumn valueColumn)
                {
                    if (!valueColumn.Items.Contains(e.FormattedValue))
                    {
                        valueColumn.Items.Add(e.FormattedValue);
                        TemplateFieldsDataGridView.CurrentCell.Value = e.FormattedValue;
                    }
                }
            }
        }

        private void ExperimentTemplateFieldsDataGridView_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
            if (e.Control is ComboBox comboBox)
                comboBox.DropDownStyle = ComboBoxStyle.DropDown;
        }

        private void MainForm_Load(object sender, EventArgs e)
        {
            string timestamp = DateTime.Now.ToString("yyyy_MM_dd_HH_mm_ss");

            Log.Logger = new LoggerConfiguration()
                .MinimumLevel.Verbose()
                .Enrich.FromLogContext()
                .WriteTo.RichTextBox(richTextBoxControl: TransferProcessLogRichTextBox,
                                     theme: ThemePresets.Dark,
                                     outputTemplate: "[{Timestamp:HH:mm:ss}] [{Level:u3}] {Message:lj}{NewLine}{Exception}",
                                     minimumLogEventLevel: Serilog.Events.LogEventLevel.Information)
                .WriteTo.File(path: $"Logs\\{instanceId}\\TransferProcess__{timestamp}.log",
                              restrictedToMinimumLevel: Serilog.Events.LogEventLevel.Debug)
                .CreateLogger();
        }

        private void ExportSettingsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using SaveFileDialog saveFileDialog = new();
            saveFileDialog.AddExtension = true;
            saveFileDialog.DefaultExt = "json";
            saveFileDialog.Filter = "JSON files (*.json)|*.json|All files (*.*)|*.*";
            saveFileDialog.Title = "Import SNB Transfer Settings";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                JsonObject settings = new()
                {
                    { "sourceTenantUrl", SourceTenantBaseUrlTextBox.Text },
                    { "sourceTenantBearer", SourceTenantBearerTokenTextBox.Text },
                    { "targetTenantUrl", TargetTenantBaseUrlTextBox.Text },
                    { "targetTenantBearer", TargetTenantBearerTokenTextBox.Text },
                    { "targetTenantJournalTemplate", TargetTenantJournalTemplateTextBox.Text },
                    { "targetTenantExperimentTemplate", TargetTenantExperimentTemplateTextBox.Text }
                };
                JsonArray fieldsMapping = [];
                foreach (DataGridViewRow currentRow in TemplateFieldsDataGridView.Rows)
                {
                    if (!string.IsNullOrWhiteSpace(Convert.ToString(currentRow.Cells[ExperimentFieldsDataGridViewNameColumnIndex].Value)))
                    {
                        JsonObject currentMapping = new()
                        {
                            { "fieldName", Convert.ToString(currentRow.Cells[ExperimentFieldsDataGridViewNameColumnIndex].Value) },
                            { "fieldValue", Convert.ToString(currentRow.Cells[ExperimentFieldsDataGridViewValueColumnIndex].Value) }
                        };
                        fieldsMapping.Add(currentMapping);
                    }
                }
                settings.Add("targetTenantFieldsMapping", fieldsMapping);
                settings.Add("controlFile", ControlFileTextBox.Text);
                File.WriteAllText(saveFileDialog.FileName, settings.ToString());
            }
        }

        private void ImportSettingsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using OpenFileDialog openFileDialog = new();
            openFileDialog.CheckFileExists = true;
            openFileDialog.DefaultExt = "json";
            openFileDialog.Filter = "JSON files (*.json)|*.json|All files (*.*)|*.*";
            openFileDialog.Title = "Export SNB Transfer Settings";
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    string settings = File.ReadAllText(openFileDialog.FileName);
                    if (!string.IsNullOrWhiteSpace(settings))
                    {
                        JsonNode? jsonSettings = JsonNode.Parse(settings);
                        if (jsonSettings != null && jsonSettings is JsonObject settingsObject)
                        {
                            if (settingsObject.ContainsKey("sourceTenantUrl"))
                                SourceTenantBaseUrlTextBox.Text = settingsObject["sourceTenantUrl"]!.ToString();
                            if (settingsObject.ContainsKey("sourceTenantBearer"))
                                SourceTenantBearerTokenTextBox.Text = settingsObject["sourceTenantBearer"]!.ToString();
                            if (settingsObject.ContainsKey("targetTenantUrl"))
                                TargetTenantBaseUrlTextBox.Text = settingsObject["targetTenantUrl"]!.ToString();
                            if (settingsObject.ContainsKey("targetTenantBearer"))
                                TargetTenantBearerTokenTextBox.Text = settingsObject["targetTenantBearer"]!.ToString();
                            if (settingsObject.ContainsKey("targetTenantJournalTemplate"))
                                TargetTenantJournalTemplateTextBox.Text = settingsObject["targetTenantJournalTemplate"]!.ToString();
                            if (settingsObject.ContainsKey("targetTenantExperimentTemplate"))
                                TargetTenantExperimentTemplateTextBox.Text = settingsObject["targetTenantExperimentTemplate"]!.ToString();
                            if (settingsObject.ContainsKey("controlFile"))
                                ControlFileTextBox.Text = settingsObject["controlFile"]!.ToString();

                            TemplateFieldsDataGridView.Rows.Clear();

                            if (settingsObject.ContainsKey("targetTenantFieldsMapping"))
                            {
                                JsonArray fieldMappings = settingsObject["targetTenantFieldsMapping"]!.AsArray();

                                if (TemplateFieldsDataGridView.Columns[ExperimentFieldsDataGridViewValueColumnIndex] is DataGridViewComboBoxColumn valueColumn)
                                {
                                    foreach (var fieldMapping in fieldMappings)
                                    {
                                        if (fieldMapping is JsonObject mapping)
                                        {
                                            if (!valueColumn.Items.Contains(mapping["fieldValue"]!.ToString()))
                                            {
                                                valueColumn.Items.Add(mapping["fieldValue"]!.ToString());
                                            }
                                        }
                                    }
                                }

                                foreach (var fieldMapping in fieldMappings)
                                {
                                    if (fieldMapping is JsonObject mapping)
                                    {
                                        TemplateFieldsDataGridView.Rows.Add([mapping["fieldName"]!.ToString(), mapping["fieldValue"]!.ToString()]);
                                    }
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message);
                }
            }
        }

        private void TransferProcessButton_Click(object sender, EventArgs e)
        {
            if (string.Compare(TransferProcessButton.Text, "Start Process", true) == 0)
            {
                if (ValidateParameters())
                {
                    mainTaskCancellationSourceToken = new CancellationTokenSource();
                    mainTask = new Task(async () => { await ProcessTransferControlFile(mainTaskCancellationSourceToken.Token); });
                    mainTask.Start();
                }
            }
            else
            {
                try
                {
                    if (mainTask != null)
                    {
                        if (mainTaskCancellationSourceToken != null)
                        {
                            if (!mainTaskCancellationSourceToken.IsCancellationRequested)
                                mainTaskCancellationSourceToken.Cancel();
                        }
                        mainTask.Wait();
                    }
                }
                catch (Exception ex)
                {
                    Log.Error(ex, "Main Task Failed");
                }
                finally
                {
                    if (mainTaskCancellationSourceToken != null)
                        mainTaskCancellationSourceToken.Dispose();

                    if (mainTask != null)
                        mainTask.Dispose();

                    mainTaskCancellationSourceToken = null;
                    mainTask = null;
                    SetControlText(TransferProcessButton, "Start Process");
                    SetControlEnabledState(BrowseControlFileButton, true);
                    SetControlEnabledState(TemplateFieldsDataGridView, true);
                }
            }
        }

        private string WriteErrorLogsToCSV(List<List<string>> errors_log)
        {
            string timestamp = DateTime.Now.ToString("yyyy_MM_dd_HH_mm_ss");

            string outputPath = $"Logs\\{instanceId}\\TransferProcess__{timestamp}.csv";

            using (var writer = new StreamWriter(outputPath))
            {
                // Write CSV header
                writer.WriteLine("User,Entity_Name,Entity_Source_ID,Error");

                foreach (List<string> errorItem in errors_log)
                {
                    string user = errorItem.ElementAtOrDefault(0) ?? "Null";
                    string entity_name = errorItem.ElementAtOrDefault(1) ?? "Null";
                    string entity_id = errorItem.ElementAtOrDefault(2) ?? "Null";
                    string error_msg = errorItem.ElementAtOrDefault(3) ?? "Null";
                    writer.WriteLine($"{user},{entity_name},{entity_id},{error_msg}");
                }
            }
            return outputPath;
        }

        #endregion
        private void btnUpdateLinks_Click(object sender, EventArgs e)
        {
            if (string.Compare(TransferProcessButton.Text, "Start Process", true) == 0)
            {
                if (ValidateParameters())
                {
                    mainTaskCancellationSourceToken = new CancellationTokenSource();
                    mainTask = new Task(async () => { await ProcessUpdateLinks(mainTaskCancellationSourceToken.Token); });
                    mainTask.Start();
                }
            }
            else
            {
                try
                {
                    if (mainTask != null)
                    {
                        if (mainTaskCancellationSourceToken != null)
                        {
                            if (!mainTaskCancellationSourceToken.IsCancellationRequested)
                                mainTaskCancellationSourceToken.Cancel();
                        }
                        mainTask.Wait();
                    }
                }
                catch (Exception ex)
                {
                    Log.Error(ex, "Main Task Failed");
                }
                finally
                {
                    if (mainTaskCancellationSourceToken != null)
                        mainTaskCancellationSourceToken.Dispose();

                    if (mainTask != null)
                        mainTask.Dispose();

                    mainTaskCancellationSourceToken = null;
                    mainTask = null;
                    SetControlText(TransferProcessButton, "Start Process");
                    SetControlEnabledState(BrowseControlFileButton, true);
                    SetControlEnabledState(TemplateFieldsDataGridView, true);
                }
            }
        }


        private async Task ProcessUpdateLinks(CancellationToken ct)
        {
            List<SNBUser> usersInvolvedInTransferOperation = [];
            List<List<string>> errors_log = new List<List<string>>();

            try
            {
                SetControlText(TransferProcessButton, "Stop Process");
                // Disable the settings controls while the transfer is running.
                SetControlEnabledState(BrowseControlFileButton, false);
                SetControlEnabledState(TemplateFieldsDataGridView, false);
                string targetTenantBaseAddress = GetControlValue(TargetTenantBaseUrlTextBox)!.ToString();
                string targetTenantBearerToken = GetControlValue(TargetTenantBearerTokenTextBox)!.ToString();
                SignalsClientService signalsServiceProxy = SignalsClientService.GetInstance(instanceId: instanceId,
                                                                       sourceTenantBaseAddress: GetControlValue(SourceTenantBaseUrlTextBox)!.ToString(),
                                                                       sourceTenantBearerToken: GetControlValue(SourceTenantBearerTokenTextBox)!.ToString(),
                                                                       targetTenantBaseAddress: GetControlValue(TargetTenantBaseUrlTextBox)!.ToString(),
                                                                       targetTenantBearerToken: GetControlValue(TargetTenantBearerTokenTextBox)!.ToString(),
                                                                       cancellationTokenSource: ct);

                usersInvolvedInTransferOperation.Clear();

                Log.Information(new string('#', 100));
                Log.Information("Update Links Process Started!");
                //var wb = new XLWorkbook(GetControlValue(ControlFileTextBox)!.ToString());
                //var ws = wb.Worksheet(1);
                //// Look for the first row used
                //var headerRowUsed = ws.FirstRowUsed();
                //if (headerRowUsed == null)
                //{
                //    Log.Warning("Control file is empty");
                //    return;
                //}
                //// Now we get the data.
                //var dataRow = headerRowUsed.RowBelow();

                // Get all categories
                //while (!dataRow.Cell(controlFileEmailColumnIndex).IsEmpty())
                //{
                //    ct.ThrowIfCancellationRequested();
                //    //string currentUserEmail = dataRow.Cell(controlFileEmailColumnIndex).GetString();
                //    //string currentTransferOption = dataRow.Cell(controlFileTransferOptionColumnIndex).GetString();
                //    //string currentSpecificJournal = dataRow.Cell(controlFileSpecificJournalColumnIndex).GetString();
                //    string currentSpecificExperiment = dataRow.Cell(controlFileSpecificExperimentColumnIndex).GetString();
                //   // string currentSpecificExperimentEid = dataRow.Cell(5).GetString();
                //    string currentLinkName = dataRow.Cell(6).GetString();
                //    string currentLinkEid = dataRow.Cell(7).GetString();
                //    string currentLinkType = dataRow.Cell(8).GetString();
                try
                {
                    ///////////
                    Dictionary<string, string> dctHeaders1 = new()
                {
                    { "content-type", "application/vnd.api+json" }
                                    };

                    string[] propstoupdate = File.ReadAllLines(GetControlValue(ControlFileTextBox)!.ToString());
                    foreach (string s in propstoupdate)
                    {

                        string ename = s.Split(',')[0];
                        string propname = s.Split(',')[1];
                        string srcvalue = s.Split(',')[2];
                        string trgvalue = s.Split(",")[3];

                        if (ename == "expname")
                        {
                            continue;
                        }
                        string query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$match\":{\"field\":\"name\",\"as\":\"text\",\"value\":\"" + ename + "\",\"mode\":\"keyword\"}}]},\"options\":{\"sort\":{\"modifiedAt\":\"asc\"}}}";
                        string data = ServiceCalls.ServiceCalls.PostContentToServiceQuery(targetTenantBaseAddress + "/api/rest/v1.0/entities/search/" + "?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=modifiedAt&source=SN", dctHeaders1, query, null, targetTenantBearerToken);
                        JObject responseObj1 = JObject.Parse(data);

                        List<JToken> expTokens = responseObj1["data"].Children().ToList();
                        if (expTokens.Count > 0)
                        {
                            var exp = expTokens[0];
                            string eid = exp["id"].ToString();

                            if (srcvalue != trgvalue)
                            {
                                //if (trgstate == "closed" || trgstate == "")
                                //{
                                try
                                {


                                    await ServiceCalls.ServiceCalls.ReopenEntity(targetTenantBaseAddress, targetTenantBearerToken, "", eid);
                                }
                                catch { }

                                //    }

                                if (propname == "Lab Quality Forms" || propname == "Study Overview" || propname == "Lab Overview")
                                {
                                    string querytrg = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$match\":{\"field\":\"name\",\"as\":\"text\",\"value\":\"" + srcvalue + "\",\"mode\":\"keyword\"}}]},\"options\":{\"sort\":{\"modifiedAt\":\"asc\"}}}";
                                    string datatrg = ServiceCalls.ServiceCalls.PostContentToServiceQuery(targetTenantBaseAddress + "/api/rest/v1.0/entities/search/" + "?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=modifiedAt&source=SN", dctHeaders1, querytrg, null, targetTenantBearerToken);
                                    JObject responseObjtrg = JObject.Parse(datatrg);

                                    List<JToken> expTokenslink = responseObjtrg["data"].Children().ToList();
                                    if (expTokenslink.Count > 0)
                                    {
                                        var explink = expTokenslink[0];
                                        string eidlink = explink["id"].ToString();
                                        var res = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + eid + "/properties?force=true", dctHeaders1, "{   \"data\": [     {       \"attributes\": {         \"name\": \"" + propname + "\",         \"value\": \"{\\\"value\\\":\\\"" + eidlink + "\\\"}\"       }     }   ] }", null, targetTenantBearerToken);
                                    }
                                    else
                                    {
                                        File.AppendAllLines(@"C:\temp\pesto2026\MissingPropsLinksNotMigratedYet24Feb.txt", new string[] { ename + "," + propname + "," + srcvalue });
                                    }
                                }
                                else if (propname == "Created Date")
                                {
                                    var result = DateTimeOffset.ParseExact(
      srcvalue,
      "yyyy-MM-ddTHH:mm:ssZ",
      CultureInfo.InvariantCulture,
      DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal)
      .ToString("yyyy-MM-ddTHH:mm:ssZ");
                                    var res = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + eid + "/properties?force=true", dctHeaders1, "{   \"data\": [     {       \"attributes\": {         \"name\": \"Original Creation Date\",         \"value\": \"" + srcvalue + "\"       }     }   ] }", null, targetTenantBearerToken);
                                }
                                else
                                {
                                    var res = ServiceCalls.ServiceCalls.PatchProp(targetTenantBaseAddress + "/api/rest/v1.0/entities/" + eid + "/properties?force=true", dctHeaders1, "{   \"data\": [     {       \"attributes\": {         \"name\": \"" + propname + "\",         \"value\": \"" + srcvalue + "\"       }     }   ] }", null, targetTenantBearerToken);
                                }
                                //if (trgstate == "closed")
                                //{
                                //    try
                                //    {
                                //        await ServiceCalls.ServiceCalls.CloseEntity(targetTenantBaseAddress, targetTenantBearerToken, eid);
                                //    }
                                //    catch
                                //    { }
                                //}
                            }
                        }
                    }
                }
                catch
                {

                }
                //       return;
                //////////


                //if (string.Compare(currentTransferOption, "All", true) != 0 && string.Compare(currentTransferOption, "Specific", true) != 0)
                //{
                //    Log.Warning($"Unknown transfer option for row {dataRow.RowNumber}. SKIPPING");
                //    continue;
                //}

                //if (string.Compare(currentTransferOption, "Specific", true) == 0)
                //{
                //    if (string.IsNullOrWhiteSpace(currentSpecificJournal) && string.IsNullOrWhiteSpace(currentSpecificExperiment))
                //    {
                //        Log.Warning($"No specific entity was provided for row {dataRow.RowNumber}. SKIPPING");
                //        continue;
                //    }
                //}

                //Log.Information("Parsing Information about user '" + currentUserEmail + "'.");
                //        string targetEid = "";
                //        if (currentLinkType == "experiment")
                //        {//if link is from an experiment outside SurfaceSolutions then remove the link
                //            JsonObject expSrc = await signalsServiceProxy.GetEntityAttributes(GetControlValue(SourceTenantBaseUrlTextBox)!.ToString(), GetControlValue(SourceTenantBearerTokenTextBox)!.ToString(), "", currentLinkName, currentLinkEid);

                //            targetEid = await signalsServiceProxy.GetEntityByNameAsync(currentLinkName, currentSpecificExperiment);

                //        }
                //        else if (currentLinkType == "journal")
                //        {
                //            //if link is from an experiment outside SurfaceSolutions then remove the link
                //            JsonObject expSrc = await signalsServiceProxy.GetEntityAttributes(GetControlValue(SourceTenantBaseUrlTextBox)!.ToString(), GetControlValue(SourceTenantBearerTokenTextBox)!.ToString(), "", currentLinkName, currentLinkEid);


                //            targetEid = await signalsServiceProxy.GetEntityByNameAsync(currentLinkName, currentSpecificExperiment);
                //        }
                //        else
                //        {
                //            try
                //            {

                //                //add the link to the object here
                //                string objectId = currentLinkEid;
                //                string objSrcJson = await SignalsClientService.FetchEntityAsync(GetControlValue(SourceTenantBaseUrlTextBox)!.ToString().TrimEnd('/') + "/api/rest/v1.0/entities/" + objectId + "/ancestors", GetControlValue(SourceTenantBearerTokenTextBox)!.ToString());

                //                //check if link is experiment or object                                               
                //                JsonNode linkJsonObj = JsonNode.Parse(objSrcJson);
                //                targetEid = linkJsonObj["data"][0]["id"].ToString();



                //                string linkEntityName = linkJsonObj["data"][0]["attributes"]["name"]!.ToString();
                //                //check if it is a page

                //                string srcChildsStr = await signalsServiceProxy.GetEntityChildren(GetControlValue(SourceTenantBaseUrlTextBox)!.ToString(), GetControlValue(SourceTenantBearerTokenTextBox)!.ToString(), linkEntityName, targetEid);
                //                JsonNode srcChilds = JsonObject.Parse(srcChildsStr);
                //                string objSrcName = "";
                //                foreach (JsonObject child in srcChilds.AsArray())
                //                {
                //                    if (child["eid"].ToString() == objectId)
                //                    {
                //                        //get the child name from the source
                //                        objSrcName = child["name"].ToString();
                //                        break;
                //                    }
                //                }
                //                //get experiment at target
                //                string trgEId = await signalsServiceProxy.GetEntityByNameAsync(linkEntityName, currentSpecificExperiment);
                //                string trgLinkChildsStr = await signalsServiceProxy.GetEntityChildren(GetControlValue(TargetTenantBaseUrlTextBox)!.ToString(), GetControlValue(TargetTenantBearerTokenTextBox)!.ToString(), linkEntityName, trgEId);
                //                JsonNode trgLinkChilds = JsonObject.Parse(trgLinkChildsStr);
                //                foreach (JsonObject child in trgLinkChilds.AsArray())
                //                {
                //                    //get the child name from the target
                //                    if (child["name"].ToString() == objSrcName)
                //                    {
                //                        //get the new link
                //                        string newLinkid = child["eid"].ToString();
                //                        targetEid = newLinkid;
                //                        break;
                //                    }
                //                }


                //            }
                //            catch (Exception ex)
                //            {
                //                //Log.Error(ex, "Field " + name + " Link to " + expName + " Not Found on Target ");
                //                throw ex;
                //            }

                //        }


                //        string eidTarget = "";
                //        try
                //        {
                //            eidTarget = await signalsServiceProxy.GetEntityByNameAsync(currentSpecificExperiment, currentSpecificExperiment);
                //            //IF LINK PROPERTY IS NOT EMPTY THEN SKIP
                //            HttpClient signalsHttpClient = new HttpClient();

                //            // Retry Policy
                //            var retryPolicy = Policy
                //                .HandleResult<HttpResponseMessage>(message => !message.IsSuccessStatusCode)
                //                .WaitAndRetryAsync(
                //                    // number of retries
                //                    retryCount: 3,
                //                    // exponential backoff
                //                    sleepDurationProvider: retryAttempt => TimeSpan.FromSeconds(Math.Pow(2, retryAttempt)),
                //                    // on retry
                //                    onRetry: (result, timeSpan, retryCount, context) =>
                //                    {
                //                        Log.Debug($"Request {result.Result.RequestMessage!.RequestUri} failed with {result.Result.StatusCode}. Waiting {timeSpan} before next retry. Retry attempt {retryCount}");
                //                    });



                //            // TimeoutPolicy as a timeout-per-try
                //            AsyncPolicyWrap<HttpResponseMessage> signalsResilientPolicies = retryPolicy.WrapAsync(retryPolicy);
                //            var getEntityPropertiesFromTarget = await SignalsCommonHttpMethods.GetEntityProperties(client: signalsHttpClient!,
                //                                                                            resilientPolicies: signalsResilientPolicies,
                //                                                                            tenantBaseAddress: GetControlValue(TargetTenantBaseUrlTextBox)!.ToString(),
                //                                                                            bearerToken: GetControlValue(TargetTenantBearerTokenTextBox)!.ToString(),
                //                                                                            entityId: eidTarget,
                //                                                                            cancellationToken: ct);


                //            if (getEntityPropertiesFromTarget.Outcome == OutcomeType.Successful)
                //            {
                //                string json = await getEntityPropertiesFromTarget.Result.Content.ReadAsStringAsync();
                //                var targetTenantAttributes = JsonNode.Parse(json);
                //                //string jsondata = await getEntityPropertiesFromTarget.Result.Content.ReadAsStringAsync();
                //                //JsonNode nde = JsonArray.Parse(jsondata);
                //                foreach (var nde in targetTenantAttributes.AsArray())
                //                {
                //                    if (nde["key"].ToString() == "Internal Experiment Reference")
                //                    {
                //                        string val = nde["value"]?.ToString();
                //                        string[] arr = val.Split(new string[] { "," }, StringSplitOptions.RemoveEmptyEntries);
                //                        string value = "";
                //                        if (arr.Length > 0)
                //                        {
                //                            value = arr[0].Replace("{\"value\":", "").Replace("\"", "");
                //                        }
                //                        if (value != "")
                //                        {
                //                            Log.Warning($"Link {value} already exists for Experiment {currentSpecificExperiment}. SKIPPING");
                //                            dataRow = dataRow.RowBelow();
                //                            continue;
                //                        }
                //                    }
                //                }
                //            }
                //        }
                //        catch (Exception ex)
                //        {                            //Experiment does not exist on target
                //            Log.Information("Experiment does not exist on Target tenant " + currentSpecificExperiment);
                //            dataRow = dataRow.RowBelow();
                //            continue;
                //        }
                //        signalsServiceProxy.ProcessUpdateLinks(eidTarget, targetEid, ct);
                //        dataRow = dataRow.RowBelow();
                //        //// Refresh the parent entity => keep digest up to date.
                //        //await signalsServiceProxy.RefreshEntityAttributesFromTargetTenant();

                //        Log.Information("Experiment Link updated " + currentSpecificExperiment);
                //        Log.Information("");
                //        Log.Information(new string('*', 100));
                //        Log.Information("");

                //        Log.Information("Retrieving templates metadata from target tenant.");
                //        SNBTemplate journalTemplate = null;
                //        SNBTemplate experimentsTemplate = null;

                //        Dictionary<string, string>? templateCustomFieldsValues = null;
                //        //Dictionary<string, string>? templateCustomFieldsValues = (Dictionary<string, string>?)GetControlValue(TemplateFieldsDataGridView);

                //        //if (!string.IsNullOrWhiteSpace(TargetTenantJournalTemplateTextBox?.Text))
                //        //{
                //        //    journalTemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(GetControlValue(TargetTenantJournalTemplateTextBox)!.ToString(), "journal");
                //        //}

                //        //if (!string.IsNullOrWhiteSpace(TargetTenantExperimentTemplateTextBox?.Text))
                //        //{
                //        //    experimentsTemplate = await signalsServiceProxy.GetTemplateMetadataByNameAsync(GetControlValue(TargetTenantExperimentTemplateTextBox)!.ToString(), "experiment");
                //        //}


                //        await Task.Delay(10000, ct);
                //    }
                //    catch (Exception ex)
                //    {
                //        dataRow = dataRow.RowBelow();
                //        if (ex is OperationCanceledException)
                //            Log.Warning("Transfer Process got cancelled!");
                //        else
                //            Log.Error(ex, "Process Failed");
                //    }
                //    finally
                //    {
                //        SetControlText(TransferProcessButton, "Start Process");
                //        // Enable the settings controls since transfer is done.
                //        SetControlEnabledState(BrowseControlFileButton, true);
                //        SetControlEnabledState(TemplateFieldsDataGridView, true);

                //        Log.Information("");
                //        Log.Information("");
                //        Log.Information(new string('*', 100));
                //        Log.Information("PROCESS SUMMARY");
                //        Log.Information(new string('*', 100));
                //        Log.Information("");
                //        Log.Information("Journals");
                //        Log.Information($"{"Cloning succeeded",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Sum(j => j.GotCloned ? 1 : 0)),6}.");
                //        Log.Information($"{"Cloning failed",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Sum(j => !j.GotCloned && !j.AlreadyExists ? 1 : 0)),6}.");
                //        Log.Information($"{"Already exist in target tenant",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Sum(j => !j.GotCloned && j.AlreadyExists ? 1 : 0)),6}.");
                //        Log.Information($"{"Total",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Journals.Count),6}.");
                //        Log.Information("");
                //        Log.Information("Experiments");
                //        Log.Information($"{"Cloning succeeded",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Sum(e => e.GotCloned ? 1 : 0) + u.Journals.Sum(j => j.Experiments.Sum(e => e.GotCloned ? 1 : 0))),6}.");
                //        Log.Information($"{"Cloning failed",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Sum(e => !e.GotCloned && !e.AlreadyExists ? 1 : 0) + u.Journals.Sum(j => j.Experiments.Sum(e => !e.GotCloned && !e.AlreadyExists ? 1 : 0))),6}.");
                //        Log.Information($"{"Already exist in target tenant",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Sum(e => !e.GotCloned && e.AlreadyExists ? 1 : 0) + u.Journals.Sum(j => j.Experiments.Sum(e => !e.GotCloned && e.AlreadyExists ? 1 : 0))),6}.");
                //        Log.Information($"{"Total",-30}: {usersInvolvedInTransferOperation!.Sum(u => u.Experiments.Count + u.Journals.Sum(j => j.Experiments.Count)),6}.");

                //        foreach (SNBUser currentUser in usersInvolvedInTransferOperation!)
                //        {
                //            Log.Information("");
                //            Log.Information("");
                //            Log.Information($"User {currentUser.Name} ({currentUser.Email}).");
                //            foreach (SNBJournal currentJournal in currentUser.Journals)
                //            {
                //                Log.Information($"==> Journal '{currentJournal.Name}' source: {currentJournal.SourceTenantUniqueIdentifier} target: {(string.IsNullOrEmpty(currentJournal.TargetTenantUniqueIdentifier) ? "N/A" : currentJournal.TargetTenantUniqueIdentifier)}");
                //                foreach (SNBExperiment currentExperiment in currentJournal.Experiments)
                //                    Log.Information($"====> Experiment '{currentExperiment.Name}' source: {currentExperiment.SourceTenantUniqueIdentifier} target: {(string.IsNullOrEmpty(currentExperiment.TargetTenantUniqueIdentifier) ? "N/A" : currentExperiment.TargetTenantUniqueIdentifier)}");
                //            }

                //            if (currentUser.Experiments.Count > 0)
                //            {
                //                Log.Information($"==> Experiments without Journal");
                //                foreach (SNBExperiment currentExperiment in currentUser.Experiments)
                //                    Log.Information($"====> Experiment '{currentExperiment.Name}' source: {currentExperiment.SourceTenantUniqueIdentifier} target: {(string.IsNullOrEmpty(currentExperiment.TargetTenantUniqueIdentifier) ? "N/A" : currentExperiment.TargetTenantUniqueIdentifier)}");
                //            }
                //        }

                //        string errorsLogFile = WriteErrorLogsToCSV(errors_log);
                //        Log.Information($"Error logs written to {errorsLogFile}.");
                //        Log.Information("Transfer Process Ended!");
                //    }
                //}
            }
            catch (Exception e)
            {
                Log.Error(e, "Process Failed");
            }
            finally
            {
                SetControlText(TransferProcessButton, "Start Process");
                // Enable the settings controls since transfer is done.
                SetControlEnabledState(BrowseControlFileButton, true);
                SetControlEnabledState(TemplateFieldsDataGridView, true);

            }
        }

        private void btnDelete_Click(object sender, EventArgs e)
        {
            mainTaskCancellationSourceToken = new CancellationTokenSource();
            mainTask = new Task(async () => { await ProcessDelete(mainTaskCancellationSourceToken.Token); });
            mainTask.Start();
        }

        private async Task ProcessDelete(CancellationToken ct)
        {

            List<SNBUser> usersInvolvedInTransferOperation = [];
            List<List<string>> errors_log = new List<List<string>>();

            try
            {
                SetControlText(TransferProcessButton, "Stop Process");
                // Disable the settings controls while the transfer is running.
                SetControlEnabledState(BrowseControlFileButton, false);
                SetControlEnabledState(TemplateFieldsDataGridView, false);

                SignalsClientService signalsServiceProxy = SignalsClientService.GetInstance(instanceId: instanceId,
                                                                       sourceTenantBaseAddress: GetControlValue(SourceTenantBaseUrlTextBox)!.ToString(),
                                                                       sourceTenantBearerToken: GetControlValue(SourceTenantBearerTokenTextBox)!.ToString(),
                                                                       targetTenantBaseAddress: GetControlValue(TargetTenantBaseUrlTextBox)!.ToString(),
                                                                       targetTenantBearerToken: GetControlValue(TargetTenantBearerTokenTextBox)!.ToString(),
                                                                       cancellationTokenSource: ct);

                usersInvolvedInTransferOperation.Clear();

                Log.Information(new string('#', 100));
                Log.Information("Transfer Process Started!");
                // var wb = new XLWorkbook(GetControlValue(ControlFileTextBox)!.ToString());
                //var ws = wb.Worksheet(1);
                // Look for the first row used
                //  var headerRowUsed = ws.FirstRowUsed();
                //if (headerRowUsed == null)
                //{
                //    Log.Warning("Control file is empty");
                //    return;
                //}
                //// Now we get the data.
                //var dataRow = headerRowUsed.RowBelow();
                string currentTransferOption = string.Empty;
                string currentSpecificJournal = string.Empty;
                // Get all categories
                Dictionary<string, string> dctHeaders = new()
                {
                    { "content-type", "application/vnd.api+json" }
                                        };
                //    int offset = 0;
                //    string query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"isTemplate\",\"value\":false}}]},\"options\":{\"sort\":{\"modifiedAt\":\"asc\"}}}";
                //    query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"experiment\",\"mode\":\"keyword\"}},{\"$or\":[{\"$match\":{\"field\":\"fields.Site\",\"in\":\"tags\",\"as\":\"text\",\"value\":\"Suzhou - China\",\"mode\":\"keyword\"}},{\"$match\":{\"field\":\"fields.Site\",\"in\":\"tags\",\"as\":\"text\",\"value\":\"Shanghai - China\",\"mode\":\"keyword\"}}]},{\"$and\":[{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$or\":[{\"$match\":{\"field\":\"isMaterial\",\"value\":false}},{\"$not\":[{\"$exists\":{\"field\":\"isMaterial\"}}]}]},{\"$not\":[{\"$match\":{\"field\":\"_parent_type\",\"value\":\"chemicalCollection\"}},{\"$in\":{\"field\":\"type\",\"values\":[\"chemicalCollection\",\"order\",\"internalOrder\",\"monomerLibrary\",\"monomer\",\"assetType\",\"plateMap\",\"bioDnaFeature\",\"bioDnaFeatureLib\",\"bioProteinFeature\",\"bioProteinFeatureLib\"]}}]}]}]},\"options\":{\"offset\":" + offset + ",\"limit\":100,\"stop-after-items\":1000000,\"sort\":{\"createdAt\":\"desc\"}},\"meta\":{\"reason\":\"Advanced Search\"}}";

                //    query = "{\"query\":{\"$and\":[{\"$match\":{\"field\":\"type\",\"value\":\"task\",\"mode\":\"keyword\"}},{\"$and\":[{\"$parent\":{\"$match\":{\"field\":\"fields.Site\",\"in\":\"tags\",\"as\":\"text\",\"value\":\"Shanghai - China\",\"mode\":\"keyword\"}}}]},{\"$and\":[{\"$match\":{\"field\":\"isTemplate\",\"value\":false}},{\"$or\":[{\"$match\":{\"field\":\"isMaterial\",\"value\":false}},{\"$not\":[{\"$exists\":{\"field\":\"isMaterial\"}}]}]},{\"$not\":[{\"$match\":{\"field\":\"_parent_type\",\"value\":\"chemicalCollection\"}},{\"$in\":{\"field\":\"type\",\"values\":[\"chemicalCollection\",\"order\",\"internalOrder\",\"monomerLibrary\",\"monomer\",\"assetType\",\"plateMap\",\"bioDnaFeature\",\"bioDnaFeatureLib\",\"bioProteinFeature\",\"bioProteinFeatureLib\"]}}]}]}]},\"options\":{\"offset\":" + offset + ",\"limit\":100,\"stop-after-items\":1000000,\"sort\":{\"createdAt\":\"desc\"}},\"meta\":{\"reason\":\"Advanced Search\"}}";


                //    //ELDAC DEV APIKEY
                //    string destinationbearer = GetControlValue(TargetTenantBearerTokenTextBox)!.ToString();
                //    string    destinationAuthValue = "vUENBlrjoS5CJV65VMuTrEAsfzTW3Fv7+BAy6aOTYaV1/h4EqLKcWxy5rUSLbAfXc+2YQQ==";
                //    string destinationTenantUrl = GetControlValue(TargetTenantBaseUrlTextBox)!.ToString();
                //    string dataSrc = SignalsCommonHttpMethods.PostContentToServiceQuery(destinationTenantUrl + "/api/rest/v1.0/entities/search/" + "?page%5Boffset%5D=0&page%5Blimit%5D=100&sort=modifiedAt&source=SN", dctHeaders, query, destinationAuthValue, null);
                //    JObject responseObjSrc = JObject.Parse(dataSrc);
                //    int totalSrc = 0;

                //    totalSrc = Int32.Parse(responseObjSrc["meta"]["total"].ToString());
                //    if (totalSrc == 1)
                //    {
                //        string eid = responseObjSrc["data"][0]["id"].ToString();
                //        //string r = await SignalsCommonHttpMethods.ReopenEntity(destinationTenantUrl, destinationbearer, "", eid);
                //        //string res = await SignalsCommonHttpMethods.DeleteEntity(destinationTenantUrl, eid, destinationbearer);
                //    }
                //    else if (totalSrc > 1)
                //    {
                //        foreach (var node in responseObjSrc["data"])
                //        {
                //            string eid = node["id"].ToString();
                //            string tasktodoEid = "";
                //            string tasktodoTable = "";
                //            string propss = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/tasks/" + eid + "/properties?value=display", dctHeaders, destinationbearer, "token");
                //            JObject responsepropss = JObject.Parse(propss);
                //            foreach (var p in responsepropss["data"])
                //            {
                //                if (p["meta"]["definition"]["title"].ToString() == "Experiment Link")
                //                {
                //                    tasktodoEid = p["attributes"]["content"]?["value"]?.ToString();
                //                    if (tasktodoEid != null && tasktodoEid != "")
                //                    {
                //                        string todoExp = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/entities/" + tasktodoEid + "/children", dctHeaders, destinationbearer, "token");
                //                        try { JObject.Parse(todoExp); }
                //                        catch (Exception ex)

                //                        {

                //                        }
                //                        JObject responsetodoExp = JObject.Parse(todoExp);
                //                        foreach (var child in responsetodoExp["data"].Children())
                //                        {
                //                            if (child["id"].ToString().StartsWith("linkedTaskContainer"))
                //                            {
                //                                tasktodoTable = child["id"].ToString();
                //                            }
                //                        }
                //                    }
                //                }
                //            }





                //            string ress = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/entities/" + eid, dctHeaders, destinationbearer, "token");
                //            JObject responseTask = JObject.Parse(ress);
                //            string parentEid = "";// responseTask["included"][2]["attributes"]["eid"].ToString();
                //            string state = responseTask["data"]["attributes"]["fields"]["Status"]["value"].ToString();
                //            string taskname = responseTask["data"]["attributes"]["name"].ToString();
                //            string digest = responseTask["data"]["attributes"]["digest"].ToString();
                //            string destination_taskContainer_id = "";
                //            foreach (var rr in responseTask["included"])
                //            {

                //                if (rr["attributes"]["type"] != null && rr["attributes"]["type"].ToString() == "taskContainer")
                //                {
                //                    destination_taskContainer_id = rr["id"].ToString();
                //                }
                //                else if (rr["type"].ToString() == "entity" && rr["id"].ToString().StartsWith("experiment:"))
                //                {
                //                    parentEid = rr["id"].ToString();
                //                }
                //            }
                //            //responseTask["included"][0]["attributes"]["id"]!=null?responseTask["included"][0]["attributes"]["id"].ToString(): responseTask["included"][1]["attributes"]["id"].ToString();
                //            if (state == "In Progress")
                //            {
                //                signalsServiceProxy.DeleteToDo(eid, tasktodoTable, "unassign", digest);
                //            }
                //            else if (state == "Submitted" || state == "New")
                //            { //in the search query get all tasks and cancel them and delete them

                //                //cancel
                //                try
                //                {

                //                    await signalsServiceProxy.Delete(eid, destination_taskContainer_id, "cancel", digest);
                //                }
                //                catch (Exception ex)
                //                {

                //                }

                //            }
                //            else if (state == "Completed")
                //            {
                //                //reopen then unassign then cancel then delete
                //                //in the search query get all tasks and cancel them and delete them
                //                try
                //                {

                //                    await signalsServiceProxy.DeleteToDo(eid, tasktodoTable, "reopen", digest);
                //                    await signalsServiceProxy.DeleteToDo(eid, tasktodoTable, "unassign", digest);
                //                }
                //                catch (Exception ex)
                //                {

                //                }
                //            }
                string[] expsTasksToDelete = File.ReadAllLines("C:\\temp\\eldac\\ExpsWithTasksToDelete.txt");
                string destinationbearer = GetControlValue(TargetTenantBearerTokenTextBox)!.ToString();
                string destinationAuthValue = "vUENBlrjoS5CJV65VMuTrEAsfzTW3Fv7+BAy6aOTYaV1/h4EqLKcWxy5rUSLbAfXc+2YQQ==";
                string destinationTenantUrl = GetControlValue(TargetTenantBaseUrlTextBox)!.ToString();
                foreach (var _parentEid in expsTasksToDelete)
                {

                    string parentEid = _parentEid.Trim();
                    string expJson = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/entities/" + parentEid + "/children", dctHeaders, destinationbearer, "token");
                    JObject jsonNode = JObject.Parse(expJson);
                    JObject tasksNode = new JObject();
                    foreach (var j in jsonNode["data"].Children())
                    {
                        if (j["id"].ToString().StartsWith("taskContainer:"))
                        {
                            string containerid = j["id"].ToString();
                            string tasksJson = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/tasks/tasksTable/" + containerid + "/rows", dctHeaders, destinationbearer, "token");
                            tasksNode = JObject.Parse(tasksJson);
                            break;
                        }
                    }
                    if (tasksNode["data"] == null)
                    {
                        continue;
                    }
                    foreach (var task in tasksNode["data"])
                    {
                        string eid = task["id"].ToString();
                        string tasktodoEid = "";
                        string tasktodoTable = "";
                        string propss = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/tasks/" + eid + "/properties?value=display", dctHeaders, destinationbearer, "token");
                        JObject responsepropss = JObject.Parse(propss);



                        foreach (var p in responsepropss["data"])
                        {
                            if (p["meta"]["definition"]["title"].ToString() == "Experiment Link")
                            {
                                tasktodoEid = p["attributes"]["content"]?["value"]?.ToString();
                                if (tasktodoEid != null && tasktodoEid != "")
                                {
                                    string todoExp = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/entities/" + tasktodoEid + "/children", dctHeaders, destinationbearer, "token");
                                    try { JObject.Parse(todoExp); }
                                    catch (Exception ex)

                                    {

                                    }
                                    JObject responsetodoExp = JObject.Parse(todoExp);
                                    foreach (var child in responsetodoExp["data"].Children())
                                    {
                                        if (child["id"].ToString().StartsWith("linkedTaskContainer"))
                                        {
                                            tasktodoTable = child["id"].ToString();
                                        }
                                    }
                                }
                            }
                        }



                        string ress = SignalsCommonHttpMethods.GetContentFromService(destinationTenantUrl + "/api/rest/v1.0/entities/" + eid, dctHeaders, destinationbearer, "token");
                        JObject responseTask = JObject.Parse(ress);
                        //     string parentEid = "";// responseTask["included"][2]["attributes"]["eid"].ToString();
                        string state = responseTask["data"]["attributes"]["fields"]["Status"]["value"].ToString();
                        string taskname = responseTask["data"]["attributes"]["name"].ToString();
                        string digest = responseTask["data"]["attributes"]["digest"].ToString();
                        string destination_taskContainer_id = "";
                        foreach (var rr in responseTask["included"])
                        {

                            if (rr["attributes"]["type"] != null && rr["attributes"]["type"].ToString() == "taskContainer")
                            {
                                destination_taskContainer_id = rr["id"].ToString();
                            }
                            else if (rr["type"].ToString() == "entity" && rr["id"].ToString().StartsWith("experiment:"))
                            {
                                parentEid = rr["id"].ToString();
                            }
                        }
                        //responseTask["included"][0]["attributes"]["id"]!=null?responseTask["included"][0]["attributes"]["id"].ToString(): responseTask["included"][1]["attributes"]["id"].ToString();
                        if (state == "In Progress")
                        {
                            string r = await SignalsCommonHttpMethods.ReopenEntity(destinationTenantUrl, destinationbearer, parentEid);
                            signalsServiceProxy.DeleteToDo(eid, tasktodoTable, "unassign", digest);

                        }
                        else if (state == "Submitted" || state == "New")
                        { //in the search query get all tasks and cancel them and delete them

                            //cancel
                            try
                            {
                                string r = await SignalsCommonHttpMethods.ReopenEntity(destinationTenantUrl, destinationbearer, parentEid);
                                signalsServiceProxy.Delete(eid, destination_taskContainer_id, "cancel", digest);
                                state = "Cancelled";
                                ;
                                string del = await SignalsCommonHttpMethods.DeleteEntityNew(destinationTenantUrl, destinationbearer, eid);
                            }
                            catch (Exception ex)
                            {

                            }

                        }
                        else if (state == "Completed")
                        {
                            //reopen then unassign then cancel then delete
                            //in the search query get all tasks and cancel them and delete them
                            try
                            {

                                signalsServiceProxy.DeleteToDo(eid, tasktodoTable, "reopen", digest);
                                signalsServiceProxy.DeleteToDo(eid, tasktodoTable, "unassign", digest);

                            }
                            catch (Exception ex)
                            {

                            }
                        }
                        if (state == "Cancelled")
                        {
                            string cancel = await SignalsCommonHttpMethods.DeleteEntityNew(destinationTenantUrl, eid, destinationbearer);
                        }


                        string apikey = "7dtMo1fVfPDoNe04DtLvb9+xlyVLtsJWxr0gF/8IsgZRnJrl1LjskzXNV2pCQ0AHOUY+0A==";// "vUENBlrjoS5CJV65VMuTrEAsfzTW3Fv7 +BAy6aOTYaV1/h4EqLKcWxy5rUSLbAfXc+2YQQ==";
                                                                                                                   ////    string r = await ReopenEntity(destinationTenantUrl, destinationbearer, apikey, parentEid);
                                                                                                                   //////string r = await ReopenEntity(destinationTenantUrl, destinationbearer, eid);
                        string res = await SignalsCommonHttpMethods.DeleteEntityNew(destinationTenantUrl, parentEid, destinationbearer);


                        //string apikey = "7dtMo1fVfPDoNe04DtLvb9+xlyVLtsJWxr0gF/8IsgZRnJrl1LjskzXNV2pCQ0AHOUY+0A==";// "vUENBlrjoS5CJV65VMuTrEAsfzTW3Fv7 +BAy6aOTYaV1/h4EqLKcWxy5rUSLbAfXc+2YQQ==";
                        //string r = await ReopenEntity(destinationTenantUrl, destinationbearer, apikey, parentEid);
                        ////string r = await ReopenEntity(destinationTenantUrl, destinationbearer, eid);
                        //string res = await DeleteEntity(destinationTenantUrl, eid, destinationbearer);
                    }
                    //offset = offset + 100;

                }






            }
            catch (Exception ex)
            {

            }
        }

        private void chkAddMissing_CheckedChanged(object sender, EventArgs e)
        {
            if (chkAddMissing.Checked)
            {
                chkAddHistory.Checked = false;
                chkCreateEmpty.Checked = false;
                chkOverwrite.Checked = false;
                chkSkipCreate.Checked = false;
                chkSkipLinks.Checked = false;
                chkTrashRecreate.Checked = false;
            }
        }
    }
}
