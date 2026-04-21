using System.Text.Json.Nodes;

namespace SNBTransferTool.Models
{
    internal class SNBUser : ISNBEntity, IComparable
    {
        #region Properties

        /// <summary>
        /// Gets the user name.
        /// </summary>
        public string? Name
        {
            get
            {
                if (SourceTenantAttributes != null && SourceTenantAttributes.ContainsKey("firstName") && SourceTenantAttributes.ContainsKey("lastName"))
                    return SourceTenantAttributes["firstName"]!.ToString() + " " + SourceTenantAttributes["lastName"]!.ToString();
                else if (TargetTenantAttributes != null && TargetTenantAttributes.ContainsKey("firstName") && TargetTenantAttributes.ContainsKey("lastName"))
                    return TargetTenantAttributes["firstName"] + " " + TargetTenantAttributes["lastName"];
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the SNB attributes in source tenant
        /// </summary>
        public JsonObject? SourceTenantAttributes { get; private set; }

        /// <summary>
        /// Gets the user unique identifier in source tenant.
        /// </summary>
        public string? SourceTenantUniqueIdentifier
        {
            get
            {
                if (SourceTenantAttributes != null && SourceTenantAttributes.ContainsKey("userId"))
                    return SourceTenantAttributes["userId"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the SNB attributes in target tenant
        /// </summary>
        public JsonObject? TargetTenantAttributes { get; set; }

        /// <summary>
        /// Gets the user unique identifier in target tenant.
        /// </summary>
        public string? TargetTenantUniqueIdentifier
        {
            get
            {
                if (TargetTenantAttributes != null && TargetTenantAttributes.ContainsKey("userId"))
                    return TargetTenantAttributes["userId"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets user parent entity. Always null.
        /// </summary>
        public ISNBEntity? ParentEntity { get; }

        /// <summary>
        /// Gets or sets if the entity was successfully cloned into target tenant.
        /// </summary>
        public bool GotCloned { get; set; }

        /// <summary>
        /// Gets or sets if the entity already exists in the target tenant.
        /// </summary>
        public bool AlreadyExists { get; set; }

        /// <summary>
        /// Gets the user email.
        /// </summary>
        public string? Email
        {
            get
            {
                if (SourceTenantAttributes != null && SourceTenantAttributes.ContainsKey("email"))
                    return SourceTenantAttributes["email"]!.ToString();
                else if (TargetTenantAttributes != null && TargetTenantAttributes.ContainsKey("email"))
                    return TargetTenantAttributes["email"]!.ToString();
                else
                    return null;
            }
        }

        /// <summary>
        /// Gets the list of journals for this user.
        /// </summary>
        public List<SNBJournal> Journals { get; private set; }

        /// <summary>
        /// Gets the list of experiments (without journals) for this user.
        /// </summary>
        public List<SNBExperiment> Experiments { get; private set; }

        #endregion

        #region Data Initialization

        /// <summary>
        /// This class constructor.
        /// </summary>
        private SNBUser()
        {
            GotCloned = false;
            AlreadyExists = false;
            ParentEntity = null;
            Journals = new List<SNBJournal>();
            Experiments = new List<SNBExperiment>();
        }

        #endregion

        #region Public Methods

        public static SNBUser CreateUser(JsonObject? sourceTenantAttributes, JsonObject? targetTenantAttributes)
        {
            return new SNBUser()
            {
                SourceTenantAttributes = sourceTenantAttributes,
                TargetTenantAttributes = targetTenantAttributes
            };
        }

        #endregion

        #region Abstracts and Override

        int IComparable.CompareTo(object? obj)
        {
            if (obj != null && obj is SNBUser user)
            {
                if (Email != null)
                    return Email.CompareTo(user.Email);
            }
            return -1;
        }

        public override bool Equals(object? obj)
        {
            if (obj != null && obj is SNBUser user)
            {
                if (Email != null)
                    return Email.Equals(user.Email);
            }

            return false;
        }

        public override int GetHashCode()
        {
            int hashCode = 7;

            if (Email != null)
                hashCode = (397 * hashCode) ^ Email.GetHashCode();

            return hashCode;
        }

        #endregion
    }
}
