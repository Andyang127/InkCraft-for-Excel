import {
  WPS_DIALOG_REQ_KEY,
  WPS_DIALOG_RES_KEY,
  type WpsChoiceDialogRequest,
  type WpsChoiceDialogResult
} from './ui/wpsDialogBridge';

function finish(reqId: string, confirmed: boolean, selectedKey?: string): void {
  const payload: WpsChoiceDialogResult = { id: reqId, confirmed, selectedKey };
  try {
    window.localStorage?.setItem(WPS_DIALOG_RES_KEY, JSON.stringify(payload));
  } catch {
    // ignore
  }
  window.close();
}

function initChoiceDialog(): void {
  let req: WpsChoiceDialogRequest = {
    id: 'fallback',
    title: '墨语 · InkCraft',
    heading: '提示',
    body: '',
    severity: 'info',
    mode: 'message',
    primaryText: '知道了'
  };
  try {
    const raw = window.localStorage?.getItem(WPS_DIALOG_REQ_KEY);
    if (raw) req = JSON.parse(raw) as WpsChoiceDialogRequest;
  } catch {
    // ignore
  }

  const titleBar = document.getElementById('titleBarText');
  const iconBox = document.getElementById('iconBox');
  const headingEl = document.getElementById('headingText');
  const bodyEl = document.getElementById('bodyText');
  const warnEl = document.getElementById('warningsBox');
  const choicesEl = document.getElementById('choiceContainer');
  const btnPrimary = document.getElementById('btnPrimary') as HTMLButtonElement | null;
  const btnSecondary = document.getElementById('btnSecondary') as HTMLButtonElement | null;
  const btnClose = document.getElementById('btnTitleClose') as HTMLButtonElement | null;

  document.title = req.title;
  if (titleBar) titleBar.textContent = req.title;
  if (headingEl) headingEl.textContent = req.heading;
  if (bodyEl) bodyEl.textContent = req.body;

  if (iconBox) {
    iconBox.className = `icon-box ${req.severity}`;
    iconBox.textContent = req.severity === 'success' ? '✓' : req.severity === 'warning' ? '!' : req.severity === 'error' ? '×' : 'i';
  }

  if (warnEl && req.warnings && req.warnings.length > 0) {
    warnEl.classList.remove('hidden');
    warnEl.textContent = `提示：\n• ${req.warnings.join('\n• ')}`;
  }

  if (req.mode === 'choice' && choicesEl && req.choices) {
    choicesEl.innerHTML = '';
    for (const opt of req.choices) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'winui-choice-card';

      const top = document.createElement('div');
      top.style.display = 'flex';
      top.style.justifyContent = 'space-between';
      top.style.alignItems = 'center';

      const t = document.createElement('div');
      t.className = 'winui-choice-card-title';
      t.textContent = opt.title;
      top.appendChild(t);

      if (opt.badge) {
        const b = document.createElement('span');
        b.className = 'winui-badge';
        b.textContent = opt.badge;
        top.appendChild(b);
      }
      btn.appendChild(top);

      if (opt.description) {
        const d = document.createElement('div');
        d.className = 'winui-choice-card-desc';
        d.textContent = opt.description;
        btn.appendChild(d);
      }

      btn.onclick = () => finish(req.id, true, opt.key);
      choicesEl.appendChild(btn);
    }
    btnPrimary?.classList.add('hidden');
    if (btnSecondary) {
      btnSecondary.classList.remove('hidden');
      btnSecondary.textContent = req.secondaryText || '取消';
    }
  } else {
    if (btnPrimary) {
      btnPrimary.textContent = req.primaryText || '确定';
      if (req.isDestructive) btnPrimary.className = 'winui-btn danger';
      btnPrimary.onclick = () => finish(req.id, true);
    }
    if (req.mode === 'confirm' && btnSecondary) {
      btnSecondary.classList.remove('hidden');
      btnSecondary.textContent = req.secondaryText || '取消';
    }
  }

  let autoTimer: number | null = null;
  const finishWithCleanup = (confirmed: boolean, selectedKey?: string) => {
    if (autoTimer !== null) {
      window.clearTimeout(autoTimer);
      autoTimer = null;
    }
    finish(req.id, confirmed, selectedKey);
  };

  if (btnSecondary) btnSecondary.onclick = () => finishWithCleanup(false);
  if (btnClose) btnClose.onclick = () => finishWithCleanup(false);
  if (req.mode !== 'choice' && btnPrimary) {
    btnPrimary.onclick = () => finishWithCleanup(true);
  }
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') finishWithCleanup(false);
  });

  if (req.mode === 'message' && typeof req.autoCloseMs === 'number' && req.autoCloseMs > 0) {
    autoTimer = window.setTimeout(() => finishWithCleanup(true), req.autoCloseMs);
  }
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initChoiceDialog);
}
