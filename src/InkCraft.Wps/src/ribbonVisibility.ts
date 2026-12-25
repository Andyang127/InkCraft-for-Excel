export interface RibbonControlNode {
  id?: string;
  milestone?: string;
  controls?: RibbonControlNode[];
  items?: RibbonControlNode[];
}

export interface RibbonConfigLike {
  activeMilestone?: string;
  excludedControlIds?: string[];
  groups?: RibbonControlNode[];
  pocControls?: RibbonControlNode[];
}

const MILESTONE_ORDER: Record<string, number> = {
  POC1: 0,
  M1: 1,
  M2: 2,
  M3: 3
};

function resolveRank(milestone?: string): number {
  if (!milestone) return Number.MAX_SAFE_INTEGER;
  const rank = MILESTONE_ORDER[milestone.trim().toUpperCase()];
  return rank === undefined ? Number.MAX_SAFE_INTEGER : rank;
}

export function isRibbonControlVisible(config: RibbonConfigLike, controlId?: string): boolean {
  if (!controlId) return true;

  const excluded = new Set((config.excludedControlIds ?? []).map((s) => s.toLowerCase()));
  if (excluded.has(controlId.toLowerCase())) {
    return false;
  }

  const activeRank = resolveRank(config.activeMilestone ?? 'M1');
  const ranks = new Map<string, number>();

  const indexNode = (node: RibbonControlNode, inheritedRank: number): void => {
    const rank = node.milestone ? resolveRank(node.milestone) : inheritedRank;
    if (node.id) {
      ranks.set(node.id.toLowerCase(), rank);
    }
    for (const c of node.controls ?? []) indexNode(c, rank);
    for (const it of node.items ?? []) indexNode(it, rank);
  };

  for (const g of config.groups ?? []) indexNode(g, 1);
  for (const p of config.pocControls ?? []) indexNode(p, 0);

  const required = ranks.get(controlId.toLowerCase());
  return required === undefined ? true : required <= activeRank;
}
