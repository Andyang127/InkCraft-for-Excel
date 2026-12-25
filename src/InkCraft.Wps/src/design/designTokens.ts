import rawTokens from '../../../../shared/design/design-tokens.json';
import { hexToBgr } from '../styling/themeRegistry';

export const designTokens = {
  ...rawTokens,
  chartPaletteBgr: {
    primary: hexToBgr(rawTokens.chartPalette.primaryHex),
    primaryLight: hexToBgr(rawTokens.chartPalette.primaryLightHex),
    secondary: hexToBgr(rawTokens.chartPalette.secondaryHex),
    tertiary: hexToBgr(rawTokens.chartPalette.tertiaryHex),
    alert: hexToBgr(rawTokens.chartPalette.alertHex)
  },
  chartChromeBgr: {
    title: hexToBgr(rawTokens.chartChrome.titleHex),
    subtitle: hexToBgr(rawTokens.chartChrome.subtitleHex),
    axisText: hexToBgr(rawTokens.chartChrome.axisTextHex),
    axisLine: hexToBgr(rawTokens.chartChrome.axisLineHex),
    gridline: hexToBgr(rawTokens.chartChrome.gridlineHex),
    cardBorder: hexToBgr(rawTokens.chartChrome.cardBorderHex)
  },
  semanticBgr: {
    slopeUp: hexToBgr(rawTokens.semantic.slopeUpHex),
    slopeDown: hexToBgr(rawTokens.semantic.slopeDownHex),
    slopeFlat: hexToBgr(rawTokens.semantic.slopeFlatHex),
    bulletBand1: hexToBgr(rawTokens.semantic.bulletBand1Hex),
    bulletBand2: hexToBgr(rawTokens.semantic.bulletBand2Hex),
    bulletBand3: hexToBgr(rawTokens.semantic.bulletBand3Hex),
    bulletActual: hexToBgr(rawTokens.semantic.bulletActualHex),
    bulletTarget: hexToBgr(rawTokens.semantic.bulletTargetHex),
    gaugeBand1: hexToBgr(rawTokens.semantic.gaugeBand1Hex),
    gaugeBand2: hexToBgr(rawTokens.semantic.gaugeBand2Hex),
    gaugeBand3: hexToBgr(rawTokens.semantic.gaugeBand3Hex),
    gaugeNeedle: hexToBgr(rawTokens.semantic.gaugeNeedleHex),
    waffleActive: hexToBgr(rawTokens.semantic.waffleActiveHex),
    waffleEmpty: hexToBgr(rawTokens.semantic.waffleEmptyHex)
  }
} as const;

export function computeBulletTargetCapWidth(axisMax: number): number {
  return Math.max(1e-6, Math.abs(axisMax) * 0.0001);
}
