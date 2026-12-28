using System.Collections.Generic;
using System.Runtime.Serialization;
using Newtonsoft.Json;

namespace ClearPlan.Core.Review
{
    [JsonObject(MemberSerialization.OptIn)]
    public sealed class ReviewPqmRow
    {
        public ReviewPqmRow()
        {
            StructureOptions = new List<string>();
        }

        [JsonProperty("stableId", Order = 0)]
        public string StableId { get; set; }

        [JsonProperty("templateCode", Order = 1)]
        public string TemplateCode { get; set; }

        [JsonProperty("templateStructure", Order = 2)]
        public string TemplateStructure { get; set; }

        [JsonProperty("resolvedStructureId", Order = 3)]
        public string ResolvedStructureId { get; set; }

        [JsonProperty("structureOptions", Order = 4)]
        public List<string> StructureOptions { get; set; }

        [JsonProperty("objective", Order = 5)]
        public string Objective { get; set; }

        [JsonProperty("comparator", Order = 6)]
        public string Comparator { get; set; }

        [JsonProperty("goal", Order = 7)]
        public double? Goal { get; set; }

        [JsonProperty("variation", Order = 8)]
        public double? Variation { get; set; }

        [JsonProperty("achievedValue", Order = 9)]
        public double? AchievedValue { get; set; }

        [JsonProperty("unit", Order = 10)]
        public string Unit { get; set; }

        [JsonProperty("status", Order = 11)]
        public string Status { get; set; }

        [JsonProperty("severity", Order = 12)]
        public string Severity { get; set; }

        [JsonProperty("explanation", Order = 13)]
        public string Explanation { get; set; }
        [JsonProperty("sourceLabel")] public string SourceLabel { get; set; }
        [JsonProperty("mappingDescription")] public string MappingDescription { get; set; }
        /// <summary>P1 to P4 or R (report value only); omitted when the source has no priority.</summary>
        [JsonProperty("priority", NullValueHandling = NullValueHandling.Ignore)] public string Priority { get; set; }
        /// <summary>Prescribed dose that a percent limit of the prescription refers to; omitted otherwise.</summary>
        [JsonProperty("referenceDoseGy", NullValueHandling = NullValueHandling.Ignore)] public double? ReferenceDoseGy { get; set; }
        /// <summary>Original wording of a prescription line whose structure or goal was entered by hand in ClearPlan; omitted otherwise.</summary>
        [JsonProperty("supplementedWording", NullValueHandling = NullValueHandling.Ignore)] public string SupplementedWording { get; set; }

        [OnDeserialized]
        internal void RestoreOptionalCollections(StreamingContext context)
        {
            StructureOptions = StructureOptions ?? new List<string>();
        }
    }
}
