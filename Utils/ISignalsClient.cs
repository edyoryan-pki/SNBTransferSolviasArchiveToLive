using SNBTransferTool.Models;

namespace SNBTransferTool.Utils
{
    internal interface ISignalsClient
    {
        #region Properties

        string? SourceTenantBaseAddress { get; }

        string? SourceTenantBearerToken { get; }

        string? TargetTenantBaseAddress { get; }

        string? TargetTenantBearerToken { get; }

        #endregion

        #region Methods

        Task DeleteEntityAsync(ISNBEntity? entity);

        Task GetAllExperimentsByUserAsync(SNBUser? owner, bool isTemplate);

        Task GetEntityByNameAsync(SNBUser? owner, string entityType, string entityName,bool isTemplate);

        Task<SNBTemplate> GetTemplateMetadataByNameAsync(string? templateName, string? templateType);

        Task<SNBUser> GetUserAsync(string? email);

        Task CopyEntityAsync(ISNBEntity? entity, ISNBEntity? template, Dictionary<string, string>? customFieldsValues,bool skipCreateExisting,bool addMissingObjects,bool overwriteExperiments, bool createEmptyExps,bool skipLinks,Dictionary<string,string > userzkeyz,bool addHistory,bool isTemplate);

        #endregion
    }
}
