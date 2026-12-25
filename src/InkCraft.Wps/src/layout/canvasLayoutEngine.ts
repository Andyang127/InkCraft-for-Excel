import presetsConfig from '../../../../shared/rules/layout-presets.json';

export interface CanvasRect {
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
}

export interface CanvasPresetDefinition {
  id: string;
  label: string;
  widthPt: number;
  heightPt: number;
}

export function getCanvasPresets(): CanvasPresetDefinition[] {
  return presetsConfig.presets;
}

export function getCanvasPreset(presetId?: string): CanvasPresetDefinition {
  if (presetId) {
    const found = presetsConfig.presets.find((p) => p.id.toLowerCase() === presetId.toLowerCase());
    if (found) return found;
  }
  return presetsConfig.presets[0];
}

export function rectsIntersect(a: CanvasRect, b: CanvasRect, paddingPt = 0): boolean {
  return (
    a.leftPt < b.leftPt + b.widthPt + paddingPt &&
    a.leftPt + a.widthPt + paddingPt > b.leftPt &&
    a.topPt < b.topPt + b.heightPt + paddingPt &&
    a.topPt + a.heightPt + paddingPt > b.topPt
  );
}

export function findCanvasSlot(
  preferred: CanvasRect,
  occupied: CanvasRect[],
  presetId?: string,
  gapPt = presetsConfig.gutterPt
): CanvasRect {
  const preset = getCanvasPreset(presetId);
  const widthPt = preset.widthPt;
  const heightPt = preset.heightPt;
  const startLeft = Math.max(12, preferred.leftPt);
  const startTop = Math.max(12, preferred.topPt);

  for (let row = 0; row < 40; row++) {
    for (let col = 0; col < 2; col++) {
      const candidate: CanvasRect = {
        leftPt: startLeft + col * (widthPt + gapPt),
        topPt: startTop + row * (heightPt + gapPt),
        widthPt,
        heightPt
      };
      if (!occupied.some((o) => rectsIntersect(candidate, o, 4))) {
        return candidate;
      }
    }
  }

  const maxBottom = occupied.reduce((m, o) => Math.max(m, o.topPt + o.heightPt), 0);
  return { leftPt: startLeft, topPt: maxBottom + gapPt, widthPt, heightPt };
}
