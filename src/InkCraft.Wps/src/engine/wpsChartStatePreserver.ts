export interface WpsChartVisualState {
  left: number;
  top: number;
  width: number;
  height: number;
  hasTitle: boolean;
  titleText: string;
  userAltTextPrefix: string;
}

const META_BLOCK_RE = /<!--INKCRAFT:[\s\S]*?-->/g;

export function captureWpsChartState(chartObject: any): WpsChartVisualState {
  const state: WpsChartVisualState = {
    left: 0,
    top: 0,
    width: 0,
    height: 0,
    hasTitle: false,
    titleText: '',
    userAltTextPrefix: ''
  };

  try {
    state.left = Number(chartObject.Left ?? 0);
    state.top = Number(chartObject.Top ?? 0);
    state.width = Number(chartObject.Width ?? 0);
    state.height = Number(chartObject.Height ?? 0);
  } catch {
    // ignore
  }

  try {
    const ch = chartObject.Chart;
    state.hasTitle = Boolean(ch?.HasTitle);
    if (state.hasTitle) {
      state.titleText = String(ch.ChartTitle?.Text ?? '');
    }
  } catch {
    // ignore
  }

  try {
    const rawAlt = String(chartObject.ShapeRange?.AlternativeText ?? '');
    state.userAltTextPrefix = rawAlt.replace(META_BLOCK_RE, '').trim();
  } catch {
    // ignore
  }

  return state;
}

export function restoreWpsChartState(chartObject: any, state: WpsChartVisualState): void {
  try {
    if (state.width > 0 && state.height > 0) {
      chartObject.Left = state.left;
      chartObject.Top = state.top;
      chartObject.Width = state.width;
      chartObject.Height = state.height;
    }
  } catch {
    // ignore
  }

  try {
    if (state.hasTitle && state.titleText) {
      chartObject.Chart.HasTitle = true;
      chartObject.Chart.ChartTitle.Text = state.titleText;
    } else if (!state.hasTitle) {
      chartObject.Chart.HasTitle = false;
    }
  } catch {
    // ignore
  }
}
