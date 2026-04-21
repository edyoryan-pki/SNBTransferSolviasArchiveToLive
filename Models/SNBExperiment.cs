using SNBTransferTool.Utils;
using System.Text.Json.Nodes;

namespace SNBTransferTool.Models
{
    internal class SNBExperiment : ISNBEntity, IComparable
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
        /// Gets the experiment type.
        /// </summary>
        public string? Type
        {
            get
            {
                if (SourceTenantAttributes != null && SourceTenantAttributes.ContainsKey("type"))
                    return SourceTenantAttributes["type"]!.ToString();
                else if (TargetTenantAttributes != null && TargetTenantAttributes.ContainsKey("type"))
                    return TargetTenantAttributes["type"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the SNB attributes in source tenant
        /// </summary>
        public JsonObject? SourceTenantAttributes { get; private set; }

        /// <summary>
        /// Gets a list of Internal References.
        /// </summary>
        public List<SNBReference> SourceTenantInternalReferences { get; set; }

        /// <summary>
        /// Gets the experiment unique identifier in source tenant.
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
        /// Gets a list of Internal References.
        /// </summary>
        public List<SNBReference> TargetTenantInternalReferences { get; set; }

        /// <summary>
        /// Gets the experiment unique identifier in target tenant.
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
        /// Gets the parent <see cref="SNBJournal">Journal</see> or <see cref="SNBUser">User</see>.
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
        /// Gets a list of <see cref="SNBContent">fields</see>.
        /// </summary>
        public List<SNBContent> Fields { get; private set; }

        #endregion

        #region Data Initialization

        /// <summary>
        /// This class constructor.
        /// </summary>
        protected SNBExperiment()
        {
            GotCloned = false;
            AlreadyExists = false;
            ParentEntity = null;
            Fields = [];
            SourceTenantInternalReferences = [];
            TargetTenantInternalReferences = [];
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
        public static SNBExperiment CreateExperiment(ISNBEntity parentEntity, JsonObject? sourceTenantAttributes, JsonObject? targetTenantAttributes)
        {
 

            SNBExperiment newExperiment = new()
            {
                ParentEntity = parentEntity,
                SourceTenantAttributes = sourceTenantAttributes,
                TargetTenantAttributes = targetTenantAttributes
            };

            if (parentEntity != null)
            {
                if (parentEntity is SNBUser user)
                    user.Experiments.Add(newExperiment);

                if (parentEntity is SNBJournal journal)
                    journal.Experiments.Add(newExperiment);
            }

            return newExperiment;
        }

        #endregion

        #region Abstracts and Override

        int IComparable.CompareTo(object? obj)
        {
            if (obj != null && obj is SNBExperiment experiment)
            {
                if (Name != null && Type != null)
                    return Name.CompareTo(experiment.Name) + Type.CompareTo(experiment.Type);
            }

            return -1;
        }

        public override bool Equals(object? obj)
        {
            if (obj is SNBExperiment experiment)
                return string.Compare(Name, experiment.Name, true) == 0 &&
                       string.Compare(Type, experiment.Type, true) == 0;
            else
                return false;
        }

        public override int GetHashCode()
        {
            int hashCode = 7;

            if (Name != null && Type != null)
            {
                hashCode = (397 * hashCode) ^ Name.GetHashCode();
                hashCode = (397 * hashCode) ^ Type.GetHashCode();
            }

            return hashCode;
        }

        #endregion
    }
}
