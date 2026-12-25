import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export type RoseScalingMode = 'area' | 'radius';

export interface RoseItemInput {
  name: string;
  value: number;
}

export interface RoseOptions {
  scaling?: RoseScalingMode;
  totalVertices?: number;
}

export interface RoseSectorPlan {
  name: string;
  value: number;
  radius: number;
}

export interface RoseVertex {
  index: number;
  label: string;
  sectorIndex: number;
  radius: number;
  isSectorDivider: boolean;
}

export interface RosePlan {
  scaling: RoseScalingMode;
  sectors: RoseSectorPlan[];
  vertices: RoseVertex[];
}

export function calculateRose(
  items: RoseItemInput[],
  options: RoseOptions = {}
): ChartCalculationResult<RosePlan> {
  const scaling: RoseScalingMode = options.scaling ?? 'area';
  if (!items || items.length < 2) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '南丁格尔玫瑰图至少需要 2 个分类。');
  }

  let total = 0;
  for (const item of items) {
    if (!Number.isFinite(item.value) || item.value < 0) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `分类「${item.name}」数值必须为非负有限数。`);
    }
    total += item.value;
  }
  if (total <= 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '南丁格尔玫瑰图数值总和必须大于 0。');
  }

  const totalVertices = Math.max(items.length * 6, options.totalVertices ?? 360);
  const basePerSector = Math.floor(totalVertices / items.length);
  const extra = totalVertices % items.length;

  const sectors: RoseSectorPlan[] = [];
  const vertices: RoseVertex[] = [];
  const roles: SeriesRoleEntry[] = [];
  let vertexIdx = 0;

  for (let s = 0; s < items.length; s++) {
    const radius = scaling === 'area' ? Math.sqrt(items[s].value) : items[s].value;
    sectors.push({ name: items[s].name, value: items[s].value, radius });
    roles.push({ index: s + 1, role: 'primary' });

    const countForSector = basePerSector + (s < extra ? 1 : 0);
    const mid = Math.floor((countForSector - 1) / 2);
    for (let k = 0; k < countForSector; k++) {
      const isDivider = k === countForSector - 1;
      vertices.push({
        index: vertexIdx++,
        label: k === mid ? items[s].name : '',
        sectorIndex: s,
        radius: isDivider ? 0 : radius,
        isSectorDivider: isDivider
      });
    }
  }

  return calcOk({ scaling, sectors, vertices }, roles);
}
