import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export interface GanttTaskInput {
  name: string;
  startSerial: number;
  durationDays?: number;
  endSerial?: number;
}

export interface GanttTaskRow {
  name: string;
  startSerial: number;
  offsetFromMin: number;
  durationDays: number;
  endSerialExclusive: number;
}

export interface GanttPlan {
  minStartSerial: number;
  maxEndSerial: number;
  tasks: GanttTaskRow[];
}

export function calculateGantt(tasks: GanttTaskInput[]): ChartCalculationResult<GanttPlan> {
  if (!tasks || tasks.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '甘特图至少需要 1 项有效任务数据。');
  }

  let minStart = Number.POSITIVE_INFINITY;
  let maxEnd = Number.NEGATIVE_INFINITY;
  const parsed: Array<{ name: string; start: number; duration: number; endExcl: number }> = [];

  for (let i = 0; i < tasks.length; i++) {
    const t = tasks[i];
    if (!Number.isFinite(t.startSerial)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `甘特图第 ${i + 1} 项开始日期无效。`);
    }

    let duration: number;
    if (t.durationDays !== undefined) {
      duration = t.durationDays;
      if (!Number.isFinite(duration) || duration <= 0) {
        return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `甘特图第 ${i + 1} 项持续天数必须大于 0。`);
      }
    } else if (t.endSerial !== undefined) {
      if (!Number.isFinite(t.endSerial) || t.endSerial < t.startSerial) {
        return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `甘特图第 ${i + 1} 项结束日期早于开始日期。`);
      }
      duration = t.endSerial - t.startSerial + 1;
    } else {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `甘特图第 ${i + 1} 项缺少持续天数或结束日期。`);
    }

    const endExcl = t.startSerial + duration;
    if (t.startSerial < minStart) minStart = t.startSerial;
    if (endExcl > maxEnd) maxEnd = endExcl;
    parsed.push({
      name: String(t.name ?? '').trim() || `任务${i + 1}`,
      start: t.startSerial,
      duration,
      endExcl
    });
  }

  const rows: GanttTaskRow[] = parsed.map((p) => ({
    name: p.name,
    startSerial: p.start,
    offsetFromMin: p.start - minStart,
    durationDays: p.duration,
    endSerialExclusive: p.endExcl
  }));

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'transparentSpacer' },
    { index: 2, role: 'primary' }
  ];

  return calcOk({ minStartSerial: minStart, maxEndSerial: maxEnd, tasks: rows }, roles);
}
