const CONTROL_ICON_MAP: Record<string, string> = {
  ic_btn_zero_y: 'images/zero_y.png',
  ic_btn_bar_reverse: 'images/bar_reverse.png',
  ic_btn_trend_error: 'images/trend_error.png',
  ic_btn_secondary_color: 'images/secondary_color.png',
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
  ic_btn_slope: 'images/slope.png',
  ic_btn_step: 'images/step.png',
  ic_btn_bullet: 'images/bullet.png',
  ic_btn_gauge: 'images/gauge.png',
  ic_btn_mekko: 'images/mekko.png',
  ic_btn_waffle: 'images/waffle.png',
  ic_btn_rose: 'images/rose.png',
  ic_btn_panel: 'images/panel.png',
  ic_btn_poc_pane: 'images/audit_pane.png',
  ic_btn_audit_pane: 'images/audit_pane.png',
  ic_btn_denoise: 'images/denoise.png',
  ic_btn_theme: 'images/theme.png',
  ic_btn_unit_scale: 'images/unit_scale.png',
  ic_btn_restore_style: 'images/restore_style.png',
  ic_btn_bind_table: 'images/bind_table.png',
  ic_btn_dyn_name: 'images/dyn_name.png',
  ic_btn_ctrl_link: 'images/ctrl_link.png',
  ic_btn_na_break: 'images/na_break.png',
  ic_btn_export: 'images/export.png',
  ic_btn_wizard: 'images/wizard.png',
  ic_btn_settings: 'images/settings.png',
  ic_btn_about: 'images/about.png'
};

export function resolveWpsControlImage(controlId?: string | null): string {
  if (!controlId) return '';
  return CONTROL_ICON_MAP[controlId.toLowerCase()] ?? '';
}
