const GRID = '<line x1="14" y1="20" x2="148" y2="20" stroke="#E6EBF1" stroke-dasharray="3,2"/><line x1="14" y1="42" x2="148" y2="42" stroke="#E6EBF1" stroke-dasharray="3,2"/><line x1="14" y1="64" x2="148" y2="64" stroke="#E6EBF1" stroke-dasharray="3,2"/><line x1="14" y1="78" x2="148" y2="78" stroke="#CFD8E3" stroke-width="1.2"/>';

export function renderChartSchematicSvg(chartKey: string): string {
  const key = (chartKey || '').toLowerCase();
  let body = '';

  switch (key) {
    case 'pareto':
      body = `${GRID}<rect x="20" y="26" width="20" height="52" rx="2" fill="#2B88D8"/><rect x="46" y="42" width="20" height="36" rx="2" fill="#2B88D8"/><rect x="72" y="56" width="20" height="22" rx="2" fill="#2B88D8"/><rect x="98" y="65" width="20" height="13" rx="2" fill="#2B88D8"/><rect x="124" y="71" width="18" height="7" rx="2" fill="#6CB8F6"/><line x1="14" y1="24" x2="148" y2="24" stroke="#D9535F" stroke-dasharray="3,2"/><polyline points="30,52 56,36 82,26 108,20 133,17" fill="none" stroke="#E5874F" stroke-width="2"/><circle cx="30" cy="52" r="3" fill="#E5874F"/><circle cx="56" cy="36" r="3" fill="#E5874F"/><circle cx="82" cy="26" r="3" fill="#E5874F"/><circle cx="108" cy="20" r="3" fill="#E5874F"/>`;
      break;
    case 'histogram':
      body = `${GRID}<rect x="20" y="62" width="18" height="16" rx="1.5" fill="#6CB8F6"/><rect x="39" y="44" width="18" height="34" rx="1.5" fill="#2B88D8"/><rect x="58" y="22" width="18" height="56" rx="1.5" fill="#2B88D8"/><rect x="77" y="18" width="18" height="60" rx="1.5" fill="#2B88D8"/><rect x="96" y="38" width="18" height="40" rx="1.5" fill="#2B88D8"/><rect x="115" y="58" width="18" height="20" rx="1.5" fill="#6CB8F6"/>`;
      break;
    case 'boxplot':
      body = `${GRID}<line x1="38" y1="18" x2="38" y2="68" stroke="#94A3B8" stroke-width="1.3"/><rect x="28" y="30" width="20" height="24" rx="2" fill="#2B88D8"/><line x1="28" y1="42" x2="48" y2="42" stroke="#FFF" stroke-width="1.8"/><line x1="80" y1="24" x2="80" y2="72" stroke="#94A3B8" stroke-width="1.3"/><rect x="70" y="34" width="20" height="24" rx="2" fill="#2B88D8"/><line x1="70" y1="46" x2="90" y2="46" stroke="#FFF" stroke-width="1.8"/><line x1="122" y1="16" x2="122" y2="64" stroke="#94A3B8" stroke-width="1.3"/><rect x="112" y="26" width="20" height="22" rx="2" fill="#2B88D8"/><line x1="112" y1="36" x2="132" y2="36" stroke="#FFF" stroke-width="1.8"/><circle cx="122" cy="11" r="3" fill="#D9535F"/>`;
      break;
    case 'spc':
      body = `${GRID}<line x1="14" y1="22" x2="148" y2="22" stroke="#D9535F" stroke-dasharray="3,2"/><line x1="14" y1="48" x2="148" y2="48" stroke="#94A3B8"/><line x1="14" y1="72" x2="148" y2="72" stroke="#D9535F" stroke-dasharray="3,2"/><polyline points="20,52 38,44 56,56 74,36 92,14 110,48 128,42 144,50" fill="none" stroke="#2B88D8" stroke-width="1.8"/><circle cx="92" cy="14" r="3.8" fill="#D9535F"/>`;
      break;
    case 'gantt':
      body = `${GRID}<rect x="22" y="18" width="46" height="10" rx="3" fill="#2B88D8"/><rect x="50" y="33" width="52" height="10" rx="3" fill="#2B88D8"/><rect x="78" y="48" width="44" height="10" rx="3" fill="#6CB8F6"/><rect x="104" y="63" width="38" height="10" rx="3" fill="#E5874F"/>`;
      break;
    case 'dumbbell':
      body = `${GRID}<line x1="34" y1="24" x2="116" y2="24" stroke="#94A3B8" stroke-width="2"/><circle cx="34" cy="24" r="4.5" fill="#FFF" stroke="#2B88D8" stroke-width="2"/><circle cx="116" cy="24" r="4.5" fill="#E5874F"/><line x1="48" y1="44" x2="134" y2="44" stroke="#94A3B8" stroke-width="2"/><circle cx="48" cy="44" r="4.5" fill="#FFF" stroke="#2B88D8" stroke-width="2"/><circle cx="134" cy="44" r="4.5" fill="#E5874F"/><line x1="28" y1="64" x2="96" y2="64" stroke="#94A3B8" stroke-width="2"/><circle cx="28" cy="64" r="4.5" fill="#FFF" stroke="#2B88D8" stroke-width="2"/><circle cx="96" cy="64" r="4.5" fill="#E5874F"/>`;
      break;
    case 'tornado':
      body = `${GRID}<line x1="81" y1="14" x2="81" y2="78" stroke="#CFD8E3" stroke-width="1.2"/><rect x="26" y="18" width="54" height="11" rx="2" fill="#2B88D8"/><rect x="82" y="18" width="48" height="11" rx="2" fill="#E5874F"/><rect x="40" y="34" width="40" height="11" rx="2" fill="#2B88D8"/><rect x="82" y="34" width="36" height="11" rx="2" fill="#E5874F"/><rect x="52" y="50" width="28" height="11" rx="2" fill="#2B88D8"/><rect x="82" y="50" width="26" height="11" rx="2" fill="#E5874F"/>`;
      break;
    case 'quadrant':
      body = `${GRID}<line x1="81" y1="14" x2="81" y2="78" stroke="#94A3B8" stroke-dasharray="3,2"/><line x1="14" y1="46" x2="148" y2="46" stroke="#94A3B8" stroke-dasharray="3,2"/><circle cx="116" cy="24" r="4.2" fill="#2B88D8"/><circle cx="132" cy="34" r="4.2" fill="#2B88D8"/><circle cx="98" cy="28" r="3.8" fill="#3AA886"/><circle cx="46" cy="30" r="3.8" fill="#E5874F"/><circle cx="34" cy="62" r="3.8" fill="#94A3B8"/><circle cx="112" cy="64" r="3.8" fill="#8B72BE"/>`;
      break;
    case 'lollipop':
      body = `${GRID}<line x1="30" y1="78" x2="30" y2="26" stroke="#2B88D8" stroke-width="2"/><circle cx="30" cy="26" r="4.5" fill="#2B88D8"/><line x1="56" y1="78" x2="56" y2="38" stroke="#2B88D8" stroke-width="2"/><circle cx="56" cy="38" r="4.5" fill="#2B88D8"/><line x1="82" y1="78" x2="82" y2="20" stroke="#E5874F" stroke-width="2"/><circle cx="82" cy="20" r="4.5" fill="#E5874F"/><line x1="108" y1="78" x2="108" y2="48" stroke="#2B88D8" stroke-width="2"/><circle cx="108" cy="48" r="4.5" fill="#2B88D8"/><line x1="134" y1="78" x2="134" y2="32" stroke="#3AA886" stroke-width="2"/><circle cx="134" cy="32" r="4.5" fill="#3AA886"/>`;
      break;
    case 'slope':
      body = `${GRID}<line x1="38" y1="16" x2="38" y2="76" stroke="#CFD8E3"/><line x1="124" y1="16" x2="124" y2="76" stroke="#CFD8E3"/><line x1="38" y1="50" x2="124" y2="22" stroke="#2B88D8" stroke-width="2.2"/><circle cx="38" cy="50" r="3.5" fill="#2B88D8"/><circle cx="124" cy="22" r="3.5" fill="#2B88D8"/><line x1="38" y1="26" x2="124" y2="54" stroke="#E5874F" stroke-width="2.2"/><circle cx="38" cy="26" r="3.5" fill="#E5874F"/><circle cx="124" cy="54" r="3.5" fill="#E5874F"/><line x1="38" y1="66" x2="124" y2="66" stroke="#94A3B8" stroke-width="1.6"/>`;
      break;
    case 'step':
      body = `${GRID}<polyline points="20,64 48,64 48,48 82,48 82,28 114,28 114,38 144,38" fill="none" stroke="#2B88D8" stroke-width="2.3"/>`;
      break;
    case 'bullet':
      body = `${GRID}<rect x="16" y="22" width="46" height="18" fill="#D9E1EA"/><rect x="62" y="22" width="36" height="18" fill="#E8EEF5"/><rect x="98" y="22" width="46" height="18" fill="#F4F7FA"/><rect x="16" y="27" width="86" height="8" rx="1.5" fill="#2B88D8"/><line x1="114" y1="24" x2="114" y2="38" stroke="#D9535F" stroke-width="2.5"/><rect x="16" y="50" width="46" height="18" fill="#D9E1EA"/><rect x="62" y="50" width="36" height="18" fill="#E8EEF5"/><rect x="98" y="50" width="46" height="18" fill="#F4F7FA"/><rect x="16" y="55" width="66" height="8" rx="1.5" fill="#2B88D8"/><line x1="92" y1="52" x2="92" y2="66" stroke="#D9535F" stroke-width="2.5"/>`;
      break;
    case 'gauge':
      body = `<path d="M 32,74 A 48,48 0 0,1 65,28" fill="none" stroke="#E47A82" stroke-width="14"/><path d="M 65,28 A 48,48 0 0,1 112,38" fill="none" stroke="#F0B96B" stroke-width="14"/><path d="M 112,38 A 48,48 0 0,1 128,74" fill="none" stroke="#58B99B" stroke-width="14"/><line x1="80" y1="74" x2="114" y2="38" stroke="#2C3540" stroke-width="2.6" stroke-linecap="round"/><circle cx="80" cy="74" r="4.5" fill="#2C3540"/>`;
      break;
    case 'mekko':
      body = `${GRID}<rect x="18" y="22" width="46" height="26" fill="#2B88D8"/><rect x="18" y="48" width="46" height="30" fill="#6CB8F6"/><rect x="66" y="22" width="32" height="34" fill="#E5874F"/><rect x="66" y="56" width="32" height="22" fill="#F3B58B"/><rect x="100" y="22" width="42" height="18" fill="#3AA886"/><rect x="100" y="40" width="42" height="38" fill="#88CEB8"/>`;
      break;
    case 'waffle': {
      const cells: string[] = [];
      for (let r = 0; r < 5; r++) {
        for (let c = 0; c < 10; c++) {
          const idx = (4 - r) * 10 + c + 1;
          cells.push(`<rect x="${(22 + c * 11.5).toFixed(1)}" y="${16 + r * 12}" width="9.5" height="10" rx="2" fill="${idx <= 36 ? '#2B88D8' : '#E8EEF5'}"/>`);
        }
      }
      body = cells.join('');
      break;
    }
    case 'rose':
      body = `<path d="M80,46 L80,12 A34,34 0 0,1 112,35 Z" fill="#2B88D8" stroke="#FFF"/><path d="M80,46 L106,37 A27,27 0 0,1 96,68 Z" fill="#E5874F" stroke="#FFF"/><path d="M80,46 L98,70 A30,30 0 0,1 62,70 Z" fill="#3AA886" stroke="#FFF"/><path d="M80,46 L67,64 A22,22 0 0,1 59,39 Z" fill="#8B72BE" stroke="#FFF"/><path d="M80,46 L56,38 A25,25 0 0,1 80,21 Z" fill="#6CB8F6" stroke="#FFF"/>`;
      break;
    case 'panel':
      body = `<rect x="10" y="10" width="66" height="33" rx="4" fill="#FFF" stroke="#CFD8E3"/><polyline points="16,36 34,28 52,24 68,17" fill="none" stroke="#2B88D8" stroke-width="1.8"/><rect x="84" y="10" width="66" height="33" rx="4" fill="#FFF" stroke="#CFD8E3"/><polyline points="90,26 108,20 126,30 142,18" fill="none" stroke="#E5874F" stroke-width="1.8"/><rect x="10" y="50" width="66" height="33" rx="4" fill="#FFF" stroke="#CFD8E3"/><polyline points="16,75 34,70 52,65 68,59" fill="none" stroke="#3AA886" stroke-width="1.8"/><rect x="84" y="50" width="66" height="33" rx="4" fill="#FFF" stroke="#CFD8E3"/><polyline points="90,76 108,72 126,66 142,60" fill="none" stroke="#8B72BE" stroke-width="1.8"/>`;
      break;
    default:
      body = `${GRID}<rect x="24" y="48" width="20" height="30" rx="2" fill="#6CB8F6"/><rect x="54" y="32" width="20" height="46" rx="2" fill="#2B88D8"/><rect x="84" y="22" width="20" height="56" rx="2" fill="#2B88D8"/><rect x="114" y="38" width="20" height="40" rx="2" fill="#E5874F"/>`;
      break;
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 160 92" width="160" height="92">${body}</svg>`;
}
