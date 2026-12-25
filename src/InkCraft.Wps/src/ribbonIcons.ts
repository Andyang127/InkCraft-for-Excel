const CONTROL_ICON_MAP: Record<string, string> = {
  ic_btn_pareto: 'images/pareto.png',
  ic_btn_spc: 'images/spc.png',
  ic_btn_histogram: 'images/histogram.png',
  ic_btn_boxplot: 'images/boxplot.png',
  ic_btn_gantt: 'images/gantt.png',
  ic_btn_dumbbell: 'images/dumbbell.png',
  ic_btn_tornado: 'images/tornado.png',
  ic_menu_more_derived: 'images/more_derived.png',
  ic_btn_quadrant: 'images/quadrant.png',
  ic_btn_lollipop: 'images/lollipop.png',
  ic_btn_poc_pane: 'images/audit_pane.png',
  ic_btn_audit_pane: 'images/audit_pane.png',
  ic_btn_denoise: 'images/denoise.png',
  ic_btn_theme: 'images/theme.png',
  ic_btn_unit_scale: 'images/unit_scale.png',
  ic_btn_restore_style: 'images/restore_style.png',
  ic_btn_export: 'images/export.png',
  ic_btn_settings: 'images/settings.png',
  ic_btn_about: 'images/about.png'
};

export function resolveWpsControlImage(controlId?: string | null): string {
  if (!controlId) return '';
  return CONTROL_ICON_MAP[controlId.toLowerCase()] ?? '';
}
