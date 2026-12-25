namespace InkCraft.Core.Host;

public static class ErrorCodes
{
    public const string EmptyOrInvalidSelection = "IC-E001";
    public const string InvalidNumericOrDomainValue = "IC-E002";
    public const string MergedCellsNotSupported = "IC-E003";
    public const string WorksheetProtected = "IC-E004";
    public const string NoSupportedObjectSelected = "IC-E005";
    public const string UnsupportedObjectType = "IC-E006";
    public const string PerformanceLimitCancelled = "IC-E007";
    public const string AuxWriteFailed = "IC-E008";
    public const string HostCapabilityUnsupported = "IC-E009";
    public const string MetadataIoFailed = "IC-E010";
    public const string InsufficientSampleOrStat = "IC-E011";
    public const string HostBusyOrEditing = "IC-E012";
    public const string BoundaryDegradationWarning = "IC-W001";
}
