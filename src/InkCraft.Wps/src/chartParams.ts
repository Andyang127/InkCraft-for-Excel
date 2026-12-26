import { getChartParamSchema, type ChartSchemaField } from './schemas/chartSchemaCatalog';
import {
  readBridgeItem,
  WPS_CHART_PARAMS_REQ_KEY,
  WPS_CHART_PARAMS_RES_KEY,
  writeBridgeItem,
  type WpsChartParamsRequest,
  type WpsChartParamsResponse
} from './ui/wpsDialogBridge';

const stateValues: Record<string, string | number | boolean> = {};
const fieldEls = new Map<string, HTMLElement>();

function refreshVisibleWhen(fields: ChartSchemaField[]): void {
  for (const f of fields) {
    const cond = f['x-ui-visibleWhen'];
    const el = fieldEls.get(f.key);
    if (!cond || !el) continue;
    const cur = String(stateValues[cond.field] ?? '');
    el.classList.toggle('hidden', cur.toLowerCase() !== String(cond.equals).toLowerCase());
  }
}

function buildFieldDom(field: ChartSchemaField, allFields: ChartSchemaField[]): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'winui-field';

  if (field['x-ui-control'] !== 'checkbox') {
    const lbl = document.createElement('label');
    lbl.textContent = field.title;
    wrap.appendChild(lbl);
  }

  const ctrl = field['x-ui-control'];
  if (ctrl === 'radioGroup') {
    const vals = field.enum ?? [];
    const labels = field.enumLabels ?? vals.map(String);
    const grp = field['x-ui-exclusiveGroup'] ?? `grp_${field.key}`;
    vals.forEach((v, idx) => {
      const row = document.createElement('label');
      row.className = 'radio-row';
      const input = document.createElement('input');
      input.type = 'radio';
      input.name = grp;
      input.value = String(v);
      input.checked = String(stateValues[field.key]) === String(v);
      input.addEventListener('change', () => {
        if (input.checked) {
          stateValues[field.key] = typeof v === 'number' ? Number(input.value) : input.value;
          refreshVisibleWhen(allFields);
        }
      });
      row.appendChild(input);
      row.appendChild(document.createTextNode(labels[idx] ?? String(v)));
      wrap.appendChild(row);
    });
  } else if (ctrl === 'checkbox') {
    const row = document.createElement('label');
    row.className = 'radio-row';
    const input = document.createElement('input');
    input.type = 'checkbox';
    input.checked = Boolean(stateValues[field.key]);
    input.addEventListener('change', () => {
      stateValues[field.key] = input.checked;
      refreshVisibleWhen(allFields);
    });
    row.appendChild(input);
    row.appendChild(document.createTextNode(field.title));
    wrap.appendChild(row);
  } else if (ctrl === 'number' || ctrl === 'thresholds') {
    const input = document.createElement('input');
    input.type = 'text';
    input.value = String(stateValues[field.key] ?? '');
    input.addEventListener('input', () => {
      stateValues[field.key] = ctrl === 'number' ? Number(input.value) : input.value.trim();
    });
    wrap.appendChild(input);
  } else {
    const sel = document.createElement('select');
    const vals = field.enum ?? [];
    const labels = field.enumLabels ?? vals.map(String);
    vals.forEach((v, idx) => {
      const opt = document.createElement('option');
      opt.value = String(v);
      opt.textContent = labels[idx] ?? String(v);
      sel.appendChild(opt);
    });
    sel.value = String(stateValues[field.key] ?? '');
    sel.addEventListener('change', () => {
      stateValues[field.key] = sel.value;
      refreshVisibleWhen(allFields);
    });
    wrap.appendChild(sel);
  }

  return wrap;
}

window.addEventListener('DOMContentLoaded', () => {
  const req = readBridgeItem<WpsChartParamsRequest>(WPS_CHART_PARAMS_REQ_KEY);
  const schema = getChartParamSchema(req?.chartType ?? 'spc');
  if (!schema) {
    window.close();
    return;
  }

  document.title = `墨语 · ${schema.title}`;
  const hint = document.getElementById('mappingHint');
  if (hint) hint.textContent = schema.mappingHint;

  if (req?.hasExistingManaged) {
    document.getElementById('reeditBanner')?.classList.remove('hidden');
    document.getElementById('btnDeleteManaged')?.classList.remove('hidden');
    const titleEl = document.getElementById('reeditTitle');
    if (titleEl) {
      titleEl.textContent = req.existingGroupId
        ? `检测到已选中的受控图表组（${schema.title}）`
        : `检测到已选中的受控图表（${schema.title}）`;
    }
    const confirmBtn = document.getElementById('btnConfirm');
    if (confirmBtn) confirmBtn.textContent = '应用并执行';
  }

  for (const f of schema.fields) {
    stateValues[f.key] = f.default;
  }
  const paramFields = schema.fields.filter((f) => f['x-ui-section'] === 'params');
  const host = document.getElementById('dynamicParamsHost');
  if (paramFields.length === 0) {
    document.getElementById('paramsCard')?.classList.add('hidden');
  } else if (host) {
    for (const f of paramFields) {
      const el = buildFieldDom(f, schema.fields);
      fieldEls.set(f.key, el);
      host.appendChild(el);
    }
    refreshVisibleWhen(schema.fields);
  }

  const auxSel = document.getElementById('selAuxMode') as HTMLSelectElement | null;
  const hiddenChk = document.getElementById('chkHiddenRows') as HTMLInputElement | null;
  if (auxSel && req?.defaultAuxMode) auxSel.value = req.defaultAuxMode;
  if (hiddenChk) hiddenChk.checked = Boolean(req?.defaultIncludeHiddenRows);

  const finish = (action: WpsChartParamsResponse['action']) => {
    const out: WpsChartParamsResponse = {
      action,
      auxMode: auxSel?.value === 'sameSheetRight' ? 'sameSheetRight' : 'dedicatedSheet',
      includeHiddenRows: Boolean(hiddenChk?.checked),
      params: { ...stateValues }
    };
    writeBridgeItem(WPS_CHART_PARAMS_RES_KEY, out);
    window.close();
  };

  document.getElementById('btnConfirm')?.addEventListener('click', () => {
    if (req?.hasExistingManaged) {
      const checked = document.querySelector<HTMLInputElement>('input[name="reeditAction"]:checked')?.value;
      finish(checked === 'create' ? 'create' : 'reedit');
    } else {
      finish('create');
    }
  });
  document.getElementById('btnDeleteManaged')?.addEventListener('click', () => finish('delete'));
  document.getElementById('btnCancel')?.addEventListener('click', () => finish('cancel'));
});
