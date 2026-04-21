
using System.Text.Json.Nodes;

namespace SNBTransferTool.Models
{
    internal interface ISNBEntity
    {
        /// <summary>
        /// Gets or sets the entity name.
        /// </summary>
        string? Name { get; }

        /// <summary>
        /// Gets the SNB attributes in source tenant
        /// </summary>
        JsonObject? SourceTenantAttributes { get; }

        /// <summary>
        /// Gets the entity unique identifier in source tenant.
        /// </summary>
        string? SourceTenantUniqueIdentifier { get; }

        /// <summary>
        /// Gets or sets the SNB attributes in target tenant
        /// </summary>
        JsonObject? TargetTenantAttributes { get; set; }

        /// <summary>
        /// Gets the entity unique identifier in target tenant.
        /// </summary>
        string? TargetTenantUniqueIdentifier { get; }

        /// <summary>
        /// Gets the parent entity, if any.
        /// </summary>
        ISNBEntity? ParentEntity { get; }

        /// <summary>
        /// Gets or sets if the entity was successfully cloned
        /// </summary>
        bool GotCloned { get; set; }

        /// <summary>
        ///  Gets or sets if the entity already exist in target tenant.
        /// </summary>
        bool AlreadyExists { get; set; }
    }
}