using System.Text.Json.Nodes;

namespace SNBTransferTool.Models
{
    internal class SNBJournalContent : ISNBEntity, IComparable
    {
        #region Properties

        /// <summary>
        /// Gets the content name.
        /// </summary>
        public string? Name
        {
            get
            {
                if (SourceTenantAttributes != null && SourceTenantAttributes.ContainsKey("name"))
                    return SourceTenantAttributes["name"]!.ToString();
                else if (TargetTenantAttributes != null && TargetTenantAttributes.ContainsKey("name"))
                    return TargetTenantAttributes["name"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the SNB attributes in source tenant
        /// </summary>
        public JsonObject? SourceTenantAttributes { get; private set; }

        /// <summary>
        /// Gets the field unique identifier in source tenant.
        /// </summary>
        public string? SourceTenantUniqueIdentifier
        {
            get
            {
                if (SourceTenantAttributes != null && SourceTenantAttributes.ContainsKey("eid"))
                    return SourceTenantAttributes["eid"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the SNB attributes in target tenant
        /// </summary>
        public JsonObject? TargetTenantAttributes { get; set; }

        /// <summary>
        /// Gets the field unique identifier in target tenant.
        /// </summary>
        public string? TargetTenantUniqueIdentifier
        {
            get
            {
                if (TargetTenantAttributes != null && TargetTenantAttributes.ContainsKey("eid"))
                    return TargetTenantAttributes["eid"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the field's <see cref="SNBJournal">hosting experiment</see>.
        /// </summary>
        public ISNBEntity? ParentEntity { get; private set; }

        /// <summary>
        /// Gets or sets if the entity was successfully cloned into target tenant.
        /// </summary>
        public bool GotCloned { get; set; }

        /// <summary>
        /// Gets or sets if the entity already exists in the target tenant.
        /// </summary>
        public bool AlreadyExists { get; set; }

        #endregion

        #region Data Initialization

        /// <summary>
        /// This class constructor.
        /// </summary>
        private SNBJournalContent()
        {
            GotCloned = false;
            AlreadyExists = false;
        }

        #endregion

        #region Public Methods

        /// <summary>
        /// 
        /// </summary>
        /// <param name="parentEntity"></param>
        /// <param name="sourceTenantAttributes"></param>
        /// <param name="targetTenantAttributes"></param>
        /// <returns></returns>
        public static SNBJournalContent CreateContent(SNBJournal? parentEntity, JsonObject? sourceTenantAttributes, JsonObject? targetTenantAttributes)
        {
            SNBJournalContent newField = new()
            {
                ParentEntity = parentEntity,
                SourceTenantAttributes = sourceTenantAttributes,
                TargetTenantAttributes = targetTenantAttributes
            };

            if (parentEntity != null)
                parentEntity.Fields.Add(newField);

            return newField;
        }

        #endregion

        #region Abstracts and Override

        int IComparable.CompareTo(object? obj)
        {
            if (obj != null && obj is SNBJournal experiment)
            {
                if (Name != null)
                    return Name.CompareTo(experiment.Name);
            }

            return -1;
        }

        public override bool Equals(object? obj)
        {
            if (obj is SNBJournal experiment)
                return string.Compare(Name, experiment.Name, true) == 0;
            else
                return false;
        }

        public override int GetHashCode()
        {
            int hashCode = 7;

            if (Name != null)
            {
                hashCode = (397 * hashCode) ^ Name.GetHashCode();
            }

            return hashCode;
        }

        #endregion
    }
}
