export interface SeriesRoleEntry {
  index: number;
  role: 'primary' | 'accent' | 'transparentSpacer' | 'thresholdBand' | 'referenceLine' | 'outlier' | 'labelHelper';
}

export interface ChartWarning {
  code: string;
  message: string;
}

export interface ChartCalculationResult<T> {
  success: boolean;
  value?: T;
  errorCode?: string;
  errorMessage?: string;
  warnings: ChartWarning[];
  seriesRoles: SeriesRoleEntry[];
}

export function calcOk<T>(
  value: T,
  seriesRoles: SeriesRoleEntry[] = [],
  warnings: ChartWarning[] = []
): ChartCalculationResult<T> {
  return { success: true, value, warnings, seriesRoles };
}

export function calcFail<T>(errorCode: string, errorMessage: string): ChartCalculationResult<T> {
  return { success: false, errorCode, errorMessage, warnings: [], seriesRoles: [] };
}

export const ErrorCodes = {
  EmptyOrInvalidSelection: 'IC-E001',
  InvalidNumericOrDomainValue: 'IC-E002',
  MergedCellsNotSupported: 'IC-E003',
  WorksheetProtected: 'IC-E004',
  NoSupportedObjectSelected: 'IC-E005',
  UnsupportedObjectType: 'IC-E006',
  PerformanceLimitCancelled: 'IC-E007',
  AuxWriteFailed: 'IC-E008',
  HostCapabilityUnsupported: 'IC-E009',
  MetadataIoFailed: 'IC-E010',
  InsufficientSampleOrStat: 'IC-E011',
  HostBusyOrEditing: 'IC-E012',
  BoundaryDegradationWarning: 'IC-W001'
} as const;
