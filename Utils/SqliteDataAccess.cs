using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.IO;
using System.Linq;
using System.Text;
using Common.Models;
using Common.Models.SQlite;

namespace CommonNew;

public static class SqliteDataAccess
{
    public static readonly string expTableName = "Experiment";

    public static readonly string childrenTableName = "Children";

    public static MessageResponse CreateDatabase(string path)
    {
        return CreateDatabase(path, "ArchivalReport");
    }

    public static MessageResponse CreateDatabase(string path, string fileName)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        string text = Path.Combine(path, fileName + ".sqlite");
        try
        {
            if (!File.Exists(text))
            {
                File.WriteAllBytes(text, new byte[0]);
                messageResponse.Status = "Completed";
                messageResponse.Data = text;
            }
            else
            {
                messageResponse.Status = "Completed";
                messageResponse.Data = text;
            }
        }
        catch (Exception ex)
        {
            messageResponse.Data = ex.ToString();
        }

        return messageResponse;
    }

    public static MessageResponse CreateTable(string path, string tableName, Dictionary<string, string> columns, string primaryKey)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        StringBuilder stringBuilder = new StringBuilder();
        foreach (KeyValuePair<string, string> column in columns)
        {
            stringBuilder.Append("'" + column.Key + "'  " + column.Value + ",");
        }

        if (File.Exists(path))
        {
            try
            {
                MessageResponse messageResponse2 = TableExists(path, tableName);
                if (messageResponse2.Status == "Failed")
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + path + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();
                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();
                    SQLiteCommand sQLiteCommand = sQLiteConnection.CreateCommand();
                    sQLiteCommand.CommandText = "CREATE TABLE '" + tableName + "' (" + stringBuilder.ToString() + "PRIMARY KEY('" + primaryKey + "'),UNIQUE(" + primaryKey + "))";
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";
                    messageResponse.Data = path;
                }
                else
                {
                    messageResponse.Status = "Completed";
                    messageResponse.Data = path;
                }
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.Message;
            }
        }
        else
        {
            messageResponse.Data = " Report File Doesn't Exist";
        }

        return messageResponse;
    }

    public static MessageResponse CreateFullArchivalDatabase(string path)
    {
        Dictionary<string, string> columns = new Dictionary<string, string>
        {
            { "GUID", "TEXT" },
            { "Name", "TEXT" },
            { "AttachmentsCount", "INTEGER" },
            { "Converted", "INTEGER" },
            { "Archived", "INTEGER" },
            { "Validated", "INTEGER" },
            { "ERROR", "TEXT" }
        };
        Dictionary<string, string> columns2 = new Dictionary<string, string>
        {
            { "ID", "TEXT" },
            { "ExpID", "TEXT" },
            { "Name", "TEXT" },
            { "Archived", "TEXT" },
            { "Error", "TEXT" }
        };
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            string text = "ArchivalReport";
            CreateDatabase(path, text);
            MessageResponse messageResponse2 = CreateTable(Path.Combine(path, text + ".sqlite"), expTableName, columns, "GUID");
            if (messageResponse2.Status == "Completed")
            {
                messageResponse2 = CreateTable(Path.Combine(path, text + ".sqlite"), childrenTableName, columns2, "ID");
                if (messageResponse2.Status == "Completed")
                {
                    messageResponse.Status = "Completed";
                    messageResponse.Data = Path.Combine(path, text + ".sqlite");
                }
                else
                {
                    messageResponse.Data = messageResponse2.Data;
                }
            }
            else
            {
                messageResponse.Data = messageResponse2.Data;
            }
        }
        catch (Exception ex)
        {
            messageResponse.Data = ex.ToString();
        }

        return messageResponse;
    }

    public static MessageResponse CreateDatabaseWithValidation(string path, List<string> metaHeaders)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        string text = Path.Combine(path, "ArchivalReport.sqlite");
        if (!File.Exists(text))
        {
            StringBuilder stringBuilder = new StringBuilder();
            foreach (string metaHeader in metaHeaders)
            {
                stringBuilder.Append(",'" + metaHeader + "\" TEXT");
            }

            try
            {
                SQLiteConnection.CreateFile(text);
                using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + text + ";Version=3;Pooling=True;BusyTimeout=3000;");
                sQLiteConnection.Open();
                using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                sQLiteCommandPragma.ExecuteNonQuery();
                SQLiteCommand sQLiteCommand = sQLiteConnection.CreateCommand();
                sQLiteCommand.CommandText = "CREATE TABLE \"" + expTableName + "\" (\"Name\"  TEXT,\"GUID\"  TEXT,\"AttachmentsCount\"  INTEGER,\"Converted\" INTEGER,\"Archived\"  INTEGER,\"Validated\" INTEGER,\"Error\" TEXT" + stringBuilder?.ToString() + ",PRIMARY KEY(\"GUID\"),UNIQUE(GUID))";
                sQLiteCommand.ExecuteNonQuery();
                sQLiteCommand.CommandText = "CREATE TABLE \"" + childrenTableName + "\" (\"ExpGUID\" TEXT,\"GUID\" TEXT,\"Name\" TEXT,\"Hash\" TEXT,\"Archived\" INTEGER,\"Validated\" INTEGER,PRIMARY KEY(\"GUID\"))";
                sQLiteCommand.ExecuteNonQuery();
                messageResponse.Status = "Completed";
                sQLiteCommand.Dispose();
            }
            catch (Exception ex)
            {
                messageResponse.Data = ex.Message;
            }
        }
        else
        {
            messageResponse.Data = " Report File Not Found";
        }

        return messageResponse;
    }

    public static MessageResponse TableExists(string path, string tableName)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {


            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + path + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();
                    SQLiteCommand sQLiteCommand = sQLiteConnection.CreateCommand();
                    sQLiteCommand.CommandText = "SELECT name FROM sqlite_master WHERE type='table' AND name='" + tableName + "';";
                    SQLiteDataReader sQLiteDataReader = sQLiteCommand.ExecuteReader();
                    if (sQLiteDataReader.HasRows)
                    {
                        messageResponse.Status = "Completed";
                        messageResponse.Data = path;
                    }
                    else
                    {
                        messageResponse.Status = "Failed";
                        messageResponse.Data = "Table: " + tableName + " doesn't exist";
                    }
                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }




        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }

    public static MessageResponse AddRow(string path, string tableName, Dictionary<string, string> dctValues)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            StringBuilder stringBuilder = new StringBuilder();
            StringBuilder stringBuilder2 = new StringBuilder();
            foreach (KeyValuePair<string, string> dctValue in dctValues)
            {
                stringBuilder.Append(",'" + dctValue.Key + "'");
                stringBuilder2.Append(",'" + dctValue.Value.Replace("'", "\"") + "'");
            }

            string text = stringBuilder.ToString().Remove(0, 1);
            string text2 = stringBuilder2.ToString().Remove(0, 1);


            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + path + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();
                    string commandText = "INSERT INTO " + tableName + " (" + text + ") VALUES (" + text2 + ")";
                    using SQLiteCommand sQLiteCommand = new SQLiteCommand(commandText, sQLiteConnection);
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";
                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }

    public static MessageResponse AddRow(SQLiteConnection sQLiteConnection, string tableName, Dictionary<string, string> dctValues)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            StringBuilder stringBuilder = new StringBuilder();
            StringBuilder stringBuilder2 = new StringBuilder();
            foreach (KeyValuePair<string, string> dctValue in dctValues)
            {
                stringBuilder.Append(",'" + dctValue.Key + "'");
                stringBuilder2.Append(",'" + dctValue.Value.Replace("'", "\"") + "'");
            }

            string text = stringBuilder.ToString().Remove(0, 1);
            string text2 = stringBuilder2.ToString().Remove(0, 1);


            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {

                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();
                    string commandText = "INSERT INTO " + tableName + " (" + text + ") VALUES (" + text2 + ")";
                    using SQLiteCommand sQLiteCommand = new SQLiteCommand(commandText, sQLiteConnection);
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";
                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }
    public static MessageResponse AddExperiment(string path, Dictionary<string, string> values)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            Experiment experiment = new Experiment
            {
                GUID = values["expguid"],
                Name = values["expname"],
                AttachmentCount = int.Parse(values["expattachcount"]),
                Converted = int.Parse(values["expconverted"]),
                Archived = 0,
                Validated = 0,
                Error = values["experrors"]
            };
            StringBuilder stringBuilder = new StringBuilder();
            StringBuilder stringBuilder2 = new StringBuilder();
            for (int i = 5; i <= values.Count - 5; i++)
            {
                stringBuilder.Append(",'" + values.ElementAt(i).Key + "'");
                stringBuilder2.Append(",'" + values.ElementAt(i).Value + "'");
            }
            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + Path.Combine(path, "ArchivalReport.sqlite") + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();

                    string text = experiment.Name + "\",\"" + experiment.GUID + "\"," + experiment.AttachmentCount + "," + experiment.Converted + "," + experiment.Archived + "," + experiment.Validated + ",\"" + experiment.Error + "'" + stringBuilder2;
                    string text2 = "Name, GUID, AttachmentsCount, Converted, Archived, Validated, Error" + stringBuilder;

                    string commandText = "INSERT INTO " + expTableName + " (" + text2 + ") VALUES (\"" + text + ")";
                    using SQLiteCommand sQLiteCommand = new SQLiteCommand(commandText, sQLiteConnection);
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";

                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }

    public static MessageResponse AddExperimentWithValidation(string path, Dictionary<string, string> values, List<Dictionary<string, string>> attachValues)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            Experiment experiment = new Experiment
            {
                GUID = values["expguid"],
                Name = values["expname"],
                AttachmentCount = int.Parse(values["expattachcount"]),
                Converted = int.Parse(values["expconverted"]),
                Archived = 0,
                Validated = 0,
                Error = values["experrors"]
            };
            StringBuilder stringBuilder = new StringBuilder();
            StringBuilder stringBuilder2 = new StringBuilder();
            for (int i = 5; i <= values.Count - 5; i++)
            {
                stringBuilder.Append(",'" + values.ElementAt(i).Key + "'");
                stringBuilder2.Append(",'" + values.ElementAt(i).Value + "'");
            }
            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + Path.Combine(path, "ArchivalReport.sqlite") + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();


                    string text = experiment.Name + "\",\"" + experiment.GUID + "\"," + experiment.AttachmentCount + "," + experiment.Converted + "," + experiment.Archived + "," + experiment.Validated + ",\"" + experiment.Error + "'" + stringBuilder2;
                    string text2 = "Name, GUID, AttachmentsCount, Converted, Archived, Validated, Error" + stringBuilder;

                    string commandText = "INSERT INTO " + expTableName + " (" + text2 + ") VALUES (\"" + text + ")";
                    using (SQLiteCommand sQLiteCommand = new SQLiteCommand(commandText, sQLiteConnection))
                    {
                        sQLiteCommand.ExecuteNonQuery();
                        messageResponse.Status = "Completed";
                    }

                    if (attachValues.Count > 0)
                    {
                        stringBuilder2 = new StringBuilder();
                        for (int j = 0; j <= attachValues.Count - 1; j++)
                        {
                            stringBuilder2.Append("(\"" + attachValues.ElementAt(j)["expguid"] + "\", \"" + attachValues.ElementAt(j)["guid"] + "\", \"" + attachValues.ElementAt(j)["name"] + "\", \"" + attachValues.ElementAt(j)["hash"] + "\", \"" + attachValues.ElementAt(j)["archived"] + "\", \"" + attachValues.ElementAt(j)["validated"] + "\"),");
                        }

                        text = stringBuilder2.ToString().Remove(stringBuilder2.Length - 1);
                        text2 = "ExpGUID, GUID, Name, Hash, Archived, Validated";
                        commandText = "INSERT INTO " + childrenTableName + " (" + text2 + ") VALUES " + text;
                        using SQLiteCommand sQLiteCommand2 = new SQLiteCommand(commandText, sQLiteConnection);
                        sQLiteCommand2.ExecuteNonQuery();
                        messageResponse.Status = "Completed";
                    }

                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }

    public static MessageResponse ArchiveExperiment(string path, string expID)
    {
        Dictionary<string, string> updatedValues = new Dictionary<string, string> { { "Archived", "1" } };
        return UpdateReport(path, updatedValues, expID);
    }

    public static MessageResponse AddError(string path, string expID, string error)
    {
        Dictionary<string, string> updatedValues = new Dictionary<string, string> { { "ERROR", error } };
        return UpdateReport(path, updatedValues, expID);
    }

    public static MessageResponse ValidateExperiment(string path, string expID)
    {
        Dictionary<string, string> updatedValues = new Dictionary<string, string> { { "Validated", "1" } };
        return UpdateReport(path, updatedValues, expID);
    }

    public static MessageResponse UpdateRow(string path, string tableName, Dictionary<string, string> updatedValues, KeyValuePair<string, string> identifier)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            StringBuilder stringBuilder = new StringBuilder();
            foreach (KeyValuePair<string, string> updatedValue in updatedValues)
            {
                if (updatedValues.Last().Equals(updatedValue) || updatedValues.Count == 1)
                {
                    stringBuilder.Append(updatedValue.Key + "='" + updatedValue.Value + "'");
                }
                else
                {
                    stringBuilder.Append(updatedValue.Key + "='" + updatedValue.Value + "',");
                }
            }



            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + path + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();



                    string commandText = "UPDATE " + tableName + " SET " + stringBuilder.ToString() + " WHERE " + identifier.Key + " ='" + identifier.Value + "'";
                    using SQLiteCommand sQLiteCommand = new SQLiteCommand(commandText, sQLiteConnection);
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";

                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }

    public static MessageResponse UpdateBulkRows(string path, string tableName, Dictionary<string, Dictionary<string, string>> updatedValues, string identifierName)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        try
        {
            StringBuilder stringBuilder = new StringBuilder();
            List<string> list = new List<string>();
            foreach (KeyValuePair<string, Dictionary<string, string>> updatedValue in updatedValues)
            {
                stringBuilder.Append(updatedValue.Key + " = CASE " + identifierName);
                foreach (KeyValuePair<string, string> item in updatedValue.Value)
                {
                    stringBuilder.Append(" WHEN '" + item.Key + "' THEN '" + item.Value + "'");
                    if (!list.Contains(item.Key))
                    {
                        list.Add(item.Key);
                    }
                }

                stringBuilder.Append(" END,");
            }

            stringBuilder.Length--;
            stringBuilder.Append(" WHERE " + identifierName + " IN('");
            stringBuilder.Append(string.Join("','", list));
            stringBuilder.Append("')");

            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + path + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();



                    string commandText = "UPDATE " + tableName + " SET " + stringBuilder.ToString();
                    using SQLiteCommand sQLiteCommand = new SQLiteCommand(commandText, sQLiteConnection);
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";

                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }




        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message;
        }

        return messageResponse;
    }

    public static MessageResponse UpdateReport(string path, Dictionary<string, string> updatedValues, string expID)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        StringBuilder stringBuilder = new StringBuilder();
        foreach (KeyValuePair<string, string> updatedValue in updatedValues)
        {
            if (updatedValues.Last().Equals(updatedValue) || updatedValues.Count == 1)
            {
                stringBuilder.Append(updatedValue.Key + "='" + updatedValue.Value + "'");
            }
            else
            {
                stringBuilder.Append(updatedValue.Key + "='" + updatedValue.Value + "',");
            }
        }

        try
        {
            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + Path.Combine(path, "ArchivalReport.sqlite") + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();

                    SQLiteCommand sQLiteCommand = sQLiteConnection.CreateCommand();
                    sQLiteCommand.CommandText = "UPDATE " + expTableName + " SET " + stringBuilder?.ToString() + " WHERE GUID ='" + expID + "'";
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";

                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }



        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message.ToString();
        }

        return messageResponse;
    }

    public static MessageResponse UpdateReportWithValidation(string path, Dictionary<string, string> updatedValues, List<string> updatedAttachments, string expID)
    {
        MessageResponse messageResponse = new MessageResponse("Failed", string.Empty);
        StringBuilder stringBuilder = new StringBuilder();
        foreach (KeyValuePair<string, string> updatedValue in updatedValues)
        {
            if (updatedValues.Last().Equals(updatedValue) || updatedValues.Count == 1)
            {
                stringBuilder.Append(updatedValue.Key + "='" + updatedValue.Value + "'");
            }
            else
            {
                stringBuilder.Append(updatedValue.Key + "='" + updatedValue.Value + "\",");
            }
        }

        StringBuilder stringBuilder2 = new StringBuilder();
        stringBuilder2.Append("Archived = 1 WHERE ID IN(");
        foreach (string updatedAttachment in updatedAttachments)
        {
            if (updatedAttachments.Last().Equals(updatedAttachment) || updatedAttachments.Count == 1)
            {
                stringBuilder2.Append("'" + updatedAttachment + "\")");
            }
            else
            {
                stringBuilder2.Append("'" + updatedAttachment + "\",");
            }
        }

        try
        {
            int retryCount = 5;
            int delay = 1000;
            while (retryCount > 0)
            {
                try
                {
                    using SQLiteConnection sQLiteConnection = new SQLiteConnection("Data Source=" + Path.Combine(path, "ArchivalReport.sqlite") + ";Version=3;Pooling=True;BusyTimeout=3000;");
                    sQLiteConnection.Open();

                    using SQLiteCommand sQLiteCommandPragma = new SQLiteCommand("PRAGMA journal_mode=WAL;", sQLiteConnection);
                    sQLiteCommandPragma.ExecuteNonQuery();

                    SQLiteCommand sQLiteCommand = sQLiteConnection.CreateCommand();
                    sQLiteCommand.CommandText = "UPDATE " + expTableName + " SET " + stringBuilder?.ToString() + " WHERE GUID ='" + expID + "'";
                    sQLiteCommand.ExecuteNonQuery();
                    sQLiteCommand.CommandText = "UPDATE " + childrenTableName + " SET " + stringBuilder2;
                    sQLiteCommand.ExecuteNonQuery();
                    messageResponse.Status = "Completed";

                    retryCount = 0;
                }
                catch (SQLiteException ex)
                {
                    if (ex.Message.Contains("databas is locked"))
                    {
                        retryCount--;
                        System.Threading.Thread.Sleep(delay);
                    }
                    else
                    {
                        retryCount = 0;
                    }
                }
            }


        }
        catch (Exception ex)
        {
            messageResponse.Status = "Failed";
            messageResponse.Data = ex.Message.ToString();
        }

        return messageResponse;
    }
}
