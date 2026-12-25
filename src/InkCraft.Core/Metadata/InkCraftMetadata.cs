using System.Collections.Generic;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Metadata;

public sealed class SheetIdentity
{
    [JsonProperty("name")]
    public string Name { get; set; } = string.Empty;

    [JsonProperty("codeName")]
    public string? CodeName { get; set; }
}

public sealed class SeriesRoleEntry
{
    [JsonProperty("index")]
    public int Index { get; set; }

    [JsonProperty("role")]
    public string Role { get; set; } = "primary";
}

public sealed class InkCraftMetadata
{
    [JsonProperty("schemaVersion")]
    public int SchemaVersion { get; set; } = 1;

    [JsonProperty("id")]
    public string Id { get; set; } = string.Empty;

    [JsonProperty("objectModel")]
    public string ObjectModel { get; set; } = "Chart";

    [JsonProperty("chartType")]
    public string ChartType { get; set; } = string.Empty;

    [JsonProperty("groupId")]
    public string? GroupId { get; set; }

    [JsonProperty("memberIds")]
    public List<string> MemberIds { get; set; } = new();

    [JsonProperty("sourceSheet")]
    public SheetIdentity? SourceSheet { get; set; }

    [JsonProperty("sourceRange")]
    public string SourceRange { get; set; } = string.Empty;

    [JsonProperty("auxMode")]
    public string AuxMode { get; set; } = "sameSheetRight";

    [JsonProperty("auxSheet")]
    public SheetIdentity? AuxSheet { get; set; }

    [JsonProperty("auxRange")]
    public string AuxRange { get; set; } = string.Empty;

    [JsonProperty("refreshMode")]
    public string RefreshMode { get; set; } = "liveFormula";

    [JsonProperty("params")]
    public JObject Params { get; set; } = new();

    [JsonProperty("seriesRoles")]
    public List<SeriesRoleEntry> SeriesRoles { get; set; } = new();

    [JsonProperty("degradedFlags")]
    public List<string> DegradedFlags { get; set; } = new();
}
