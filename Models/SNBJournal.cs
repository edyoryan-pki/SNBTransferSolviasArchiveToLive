using System.Text.Json.Nodes;

namespace SNBTransferTool.Models
{
    internal class SNBJournal : ISNBEntity, IComparable
    {
        #region Properties

        /// <summary>
        /// Gets the experiment name.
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

        public List<SNBJournalContent> Fields { get; private set; }

        /// <summary>
        /// Gets the journal unique identifier in source tenant.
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
        /// Gets the journal unique identifier in target tenant.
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
        /// Gets the journal's <see cref="SNBUser">owner</see>.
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

        /// <summary>
        /// Gets the list of child <see cref="SNBExperiment">experiments</see>.
        /// </summary>
        public List<SNBExperiment> Experiments { get; private set; }

        #endregion

        #region Data Initialization

        /// <summary>
        /// This class constructor.
        /// </summary>
        private SNBJournal()
        {
            GotCloned = false;
            AlreadyExists = false;
            Fields = [];
            ParentEntity = null;
            Experiments = new List<SNBExperiment>();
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
        public static SNBJournal CreateJournal(SNBUser? parentEntity, JsonObject? sourceTenantAttributes, JsonObject? targetTenantAttributes)
        {
            SNBJournal newJournal = new()
            {
                ParentEntity = parentEntity,
                SourceTenantAttributes = sourceTenantAttributes,
                TargetTenantAttributes = targetTenantAttributes
            };

            if (parentEntity != null)
            {
                SNBJournal? existingJournal = parentEntity.Journals.Find(x => string.Compare(x.Name, newJournal.Name, true) == 0);

                if (existingJournal == null)
                {
                    parentEntity.Journals.Add(newJournal);
                    return newJournal;
                }
                else
                    return existingJournal;
            }
            else
                return newJournal;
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
