using System.Text.Json.Nodes;

namespace SNBTransferTool.Models
{
    internal class SNBTemplate : ISNBEntity, IComparable
    {
        #region Properties

        /// <summary>
        /// Gets or sets the template name.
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
        /// Gets or sets the template unique identifier in source tenant.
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
        /// Gets or sets the template unique identifier in target tenant.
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
        /// Gets this template parent. Always null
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
        private SNBTemplate()
        {
            GotCloned = false;
            AlreadyExists = false;
        }

        #endregion

        #region Public Methods
        public static SNBTemplate CreateTemplate(JsonObject? sourceTenantAttributes, JsonObject? targetTenantAttributes)
        {
            return new SNBTemplate()
            {
                ParentEntity = null,
                SourceTenantAttributes = sourceTenantAttributes,
                TargetTenantAttributes = targetTenantAttributes
            };
        }

        #endregion

        #region Abstracts and Override

        int IComparable.CompareTo(object? obj)
        {
            if (obj != null && obj is SNBJournal journal)
            {
                if (Name != null)
                    return Name.CompareTo(journal.Name);
            }

            return -1;
        }

        public override bool Equals(object? obj)
        {
            if (obj is SNBJournal journal)
                return string.Compare(Name, journal.Name, true) == 0;
            else
                return false;
        }

        public override int GetHashCode()
        {
            int hashCode = 7;

            if (Name != null)
                hashCode = (397 * hashCode) ^ Name.GetHashCode();

            return hashCode;
        }

        #endregion
    }
}
