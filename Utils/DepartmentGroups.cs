namespace SNBTransferTool.Utils
{
    public static class DepartmentGroups
    {
        /// <summary>
        /// Gropus of departments that are considered as "Analytical Lab" to be replaced for "EL-CN-S2B Analytical Lab"
        /// </summary>
        public static readonly HashSet<string> AnalyticalLabDepartments = new()
        {
            "EL-CN-S2B Analytical Lab",
            "EL-BQ2-B Analytical Lab",
            "EL-DQ2-B Analytical Lab",
            "EL-IIE-B Analytical Lab",
            "EL-CIE-B Analytical Lab",
            "EL-IIE Electronics Tech Center China"
        };

        public const string ReplacementAnalyticalLab = "EL-CN-S2B Analytical Lab";

        /// <summary>
        /// Gropus of departments that are considered as "Customer Application Specialists" to be replaced for "Semi Customer Application Specialists"
        /// </summary>
        public static readonly HashSet<string> SemiCustomerDepartments = new()
        {
            "Semi CAS"
        };

        public const string ReplacementSemiCustomer = "Semi Customer Application Specialists";

        /// <summary>
        /// Group of departments that are considered as "Application Lab" to be replaced for "EL-CN-S2A Application Lab"
        /// </summary>
        public static readonly HashSet<string> ApplicationLabDepartments = new()
        {
            "EL-IIE-A Process Technology",
            "EL-IIE-A Process Technology Lab"

        };

        public const string ReplacementApplicationLab = "EL-CN-S2A Application Lab";

        /// <summary>
        /// Group of departments that are considered as "Technology Solutions" to be replaced for "EL-CN-S2C Integrated Technology Solutions"
        /// </summary>
        public static readonly HashSet<string> TechnologySolutDepartments = new()
        {
            "EL-CN-S2C Integrated Technology Solutions",
            "EL-BQ2-C Integrated Technology Solutions",
            "EL-DQ2-C Integrated Technology Solutions",
            "EL-IIE-C Integrated Technology Solutions",
            "EL-CIE-C Integrated Technology Solutions",
            "EL-CN-S7 Semi Materials",
            "EL-BQ7 Semi Materials",
            "EL-CN-S5 Semi Materials China-EHS&S"

        };

        public const string ReplacementTechnologySolut = "EL-CN-S2C Integrated Technology Solutions";

        /// <summary>
        /// Group of departments that are considered as "LC China" or similar to be replaced for "EL-DS-LRC R&D LC China"
        /// </summary>
        public static readonly HashSet<string> LCChinaDepartments = new()
        {
            "EL-DS-LRC R&D LC China",
            "EL-DS-DCB PD LC China",
            "EL-DDC-B PD LC China",
            "EL-DDL-C LC China",
            "PM-DDL-C LC China",
            "PM-DRP-C Product Development China",
            "PM-DCR Research & Development China",
            "PM-DIC-A R&D China",
            "PM-DRH R&D China",
            "PM-LRH Application Lab China"

        };

        public const string ReplacementLCChina = "EL-DS-LRC R&D LC China";

        /// <summary>
        /// Group of departments that are considered as "Material Develop" to be replaced for "EL-DS-LRI R&D LC Innovation Pipeline"
        /// </summary>
        public static readonly HashSet<string> MaterialDevelopDepartments = new()
        {
            "EL-DS-LRI R&D LC Innovation Pipeline",
            "EL-DS-DCA Material Development",
            "EL-DDC-A Material Development",
            "EL-DDL-A Material Development",
            "PM-DDL-A Material Development"
        };

        public const string ReplacementMaterialDevelop = "EL-DS-LRI R&D LC Innovation Pipeline";

        /// <summary>
        /// Group of departments that are considered as "DPM China" to be replaced for "EL-DS-LRD R&D DPM China"
        /// </summary>
        public static readonly HashSet<string> DPMChinaDepartments = new()
        {
            "EL-DS-LRD R&D DPM China",
            "EL-DS-DCD PD DPM China",
            "EL-DDC-D PD DPM China",
            "EL-DDP-CC Photo Resist Development China",
            "PM-DDP-CC Photo Resist Development China",
            "PM-DRM-C1 Team 1",
            "PM-DRK-TC FDP App China",
            "PM-DRZ-TC FDP App China"

        };

        public const string ReplacementDPMChina = "EL-DS-LRD R&D DPM China";
    }

}
