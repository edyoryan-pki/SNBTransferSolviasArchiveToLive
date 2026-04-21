using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace SNBTransferTool
{
    public static class Endpoints
    {
        #region URLs
        public const string EntitiesEndpoint = "/api/rest/v1.0/entities/";
        public const string EntitiesSearchEndpoint = "/api/rest/v1.0/entities/search/";
        public const string DocumentEndpoint = "/api/documents";
        public const string HistoryEndpoint = "/history";
        public const string PrivateLayoutEndpoint = "/api/v1.0/entities/";
        public const string DocumentPartEndpoint = "/api/document-parts/";
        public const string InitMultipartEndpoint = "/api/multipart-upload/init-upload/";
        public const string UploadMultipartUsingProxyEndpoint = "/upload-part";
        public const string UploadMultipartEndpoint = "/api/multipart-upload/upload-part-data/";
        public const string CompleteMultipartEndpoint = "/api/multipart-upload/complete-upload/";
        public const string AbortMultipartEndpoint = "/api/multipart-upload/abort-upload/";
        #endregion
    }
}
