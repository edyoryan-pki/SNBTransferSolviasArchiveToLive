
namespace SNBTransferTool.Utils
{
    internal static class SignalsInternalEndPoints
    {
        internal const string Entities = "api/v1.0/entities";
        internal const string Attachments = "api/v1.0/attachments";
        internal const string History = "api/v1.0/history";
        internal const string Templates = "api/rest/v1.0/entities/templates";
    }

    internal static class SignalsExternalEndPoints
    {
        internal const string Entities = "api/rest/v1.0/entities";
        internal const string SearchEntities = "api/rest/v1.0/entities/search";
        internal const string Users = "api/rest/v1.0/users";
    }

    internal static class SignalsFieldTypes
    {
        internal const string ChemicalDrawing = "chemicalDrawing";
        internal const string ImageResource = "imageResource";
        internal const string Excel = "excel";
        internal const string Pdf = "pdf";
        internal const string Csv = "csv";
        internal const string Presentation = "presentation";
        internal const string Spotfire = "spotfiredxp";
        internal const string Text = "text";
        internal const string UploadedResource = "uploadedResource";
        internal const string ViewOnly = "viewonly";
        internal const string Grid = "grid";
        internal const string MaterialTable = "materialTable";
        internal const string MaterialsTable = "materialsTable";
        internal const string Sample = "sample";
        internal const string SamplesContainer = "samplesContainer";
        internal const string Worksheet = "worksheet";
        internal const string TaskContainer = "taskContainer";
    }

    internal static class SignalsContentTypes
    {
        internal const string JPEG = "image/jpeg";
        internal const string JSON = "application/json";
        internal const string JSONAPI = "application/vnd.api+json";
        internal const string PNG = "image/png";
        internal const string SVG = "image/svg+xml";
    }
}
