import { invoke } from '@tauri-apps/api/core';
import { listen } from '@tauri-apps/api/event';
import { getCurrentWindow } from '@tauri-apps/api/window';

const isTauri = Boolean(window.__TAURI_INTERNALS__);
const appWindow = isTauri ? getCurrentWindow() : null;

const HUD_LEAVE_WINDOW_MS = 100;
const HUD_LEAVE_BAR_MS = 280;
const HUD_STAGE_IDLE_MS = 800;

const COLOR_STORAGE_KEY = 'greentimer.clockColor';
const PPT_SLIDE_STORAGE_KEY = 'greentimer.pptTargetSlide';
const PPT_AUTOSTART_STORAGE_KEY = 'greentimer.pptAutoStart';
const PPT_ALIGN_STORAGE_KEY = 'greentimer.pptAlign';
const DEFAULT_CLOCK_COLOR = '#00ff66';

const ALIGN_LABELS = {
  center: '正中',
  'top-center': '上中',
  'bottom-center': '下中',
  'top-left': '左上',
  'top-right': '右上',
  'bottom-left': '左下',
  'bottom-right': '右下',
  custom: '自由',
};

// --- Timer & Overlay State ---
const state = {
  initialMs: 5 * 60 * 1000, // default 00:05:00
  remainingMs: 5 * 60 * 1000,
  running: false,
  finished: false,
  endTimestamp: 0,
  rafId: null,

  // Overlay modes
  isTransparent: false,
  isFullscreen: false,
  clickThrough: false,

  // Digit color customization
  clockColor: DEFAULT_CLOCK_COLOR,
  colorPanelOpen: false,

  // PowerPoint slide-binding state
  pptPanelOpen: false,
  pptBindEnabled: false,
  pptTargetSlide: 1,
  pptAutoStart: false,
  pptAlign: 'center',
  pptCurrentSlide: null,
  pptInSlideshow: false,
  pptPermissionDenied: false,

  // Transparent fullscreen clock transform (free drag & scale inside fullscreen transparent canvas)
  clockX: 0,
  clockY: 0,
  clockScale: 1,

  // Direct keyboard editing on a segment ('hours' | 'minutes' | 'seconds' | null)
  editingUnit: null,
  editBuffer: '',
};

const MAX_BY_UNIT = { hours: 99, minutes: 59, seconds: 59 };
const UNIT_ORDER = ['hours', 'minutes', 'seconds'];

// --- DOM References ---
const body = document.body;
const segEls = {
  hours: document.getElementById('seg-hours'),
  minutes: document.getElementById('seg-minutes'),
  seconds: document.getElementById('seg-seconds'),
};
const clockStage = document.getElementById('clock-stage');
const clockAnchor = document.getElementById('clock-anchor');
const clockScaleHandle = document.getElementById('clock-scale-handle');
const topBar = document.getElementById('top-bar');
const hudDock = document.getElementById('hud-dock');
const controlsBar = document.getElementById('controls-bar');
const dragHint = document.getElementById('drag-hint');
const toastEl = document.getElementById('toast');

const btnToggle = document.getElementById('btn-toggle');
const btnToggleLabel = document.getElementById('btn-toggle-label');
const btnReset = document.getElementById('btn-reset');
const btnBgBlack = document.getElementById('btn-bg-black');
const btnBgTransparent = document.getElementById('btn-bg-transparent');
const btnColor = document.getElementById('btn-color');
const colorRow = document.getElementById('color-row');
const colorPickerInput = document.getElementById('color-picker-input');
const colorSwatches = Array.from(document.querySelectorAll('.color-swatch'));
const btnFullscreen = document.getElementById('btn-fullscreen');
const btnFsLabel = document.getElementById('btn-fs-label');
const btnTopExitFs = document.getElementById('btn-top-exit-fs');
const btnClickThrough = document.getElementById('btn-click-through');
const btnPptBind = document.getElementById('btn-ppt-bind');
const btnPptLabel = document.getElementById('btn-ppt-label');
const pptRow = document.getElementById('ppt-row');
const pptSlideInput = document.getElementById('ppt-slide-input');
const btnPptDec = document.getElementById('btn-ppt-dec');
const btnPptInc = document.getElementById('btn-ppt-inc');
const btnPptDetect = document.getElementById('btn-ppt-detect');
const btnPptAutostart = document.getElementById('btn-ppt-autostart');
const btnPptToggleBind = document.getElementById('btn-ppt-toggle-bind');
const pptAlignBtns = Array.from(document.querySelectorAll('.ppt-align-btn'));
const btnMinimize = document.getElementById('btn-minimize');
const btnClose = document.getElementById('btn-close');
const uiTooltip = document.getElementById('ui-tooltip');
const btnScaleDown = document.getElementById('btn-scale-down');
const btnScaleUp = document.getElementById('btn-scale-up');
const btnRecenter = document.getElementById('btn-recenter');
const presetBtns = Array.from(document.querySelectorAll('.preset-btn'));
const stepBtns = Array.from(document.querySelectorAll('.seg-step'));

// --- Helpers ---
function pad2(n) {
  return String(Math.max(0, Math.floor(n))).padStart(2, '0');
}

function msToParts(ms) {
  const totalSec = Math.ceil(Math.max(0, ms) / 1000);
  const hours = Math.min(99, Math.floor(totalSec / 3600));
  const minutes = Math.floor((totalSec % 3600) / 60);
  const seconds = totalSec % 60;
  return { hours, minutes, seconds };
}

function partsToMs({ hours, minutes, seconds }) {
  return (hours * 3600 + minutes * 60 + seconds) * 1000;
}

let toastTimer = null;
function showToast(message, durationMs = 2400) {
  toastEl.textContent = message;
  toastEl.classList.add('visible');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    toastEl.classList.remove('visible');
  }, durationMs);
}

function syncTimerStateToBackend() {
  if (!isTauri) return;
  invoke('sync_timer_state', { running: state.running }).catch(console.error);
}

// --- HUD Auto-Hide (instant hide on mouse leave; quick hide when moving off bars) ---
let hudIdleTimer = null;
let hudPointerOver = false;

function hideHudNow() {
  if (!state.editingUnit && !hudPointerOver && !state.colorPanelOpen && !state.pptPanelOpen) {
    hideTooltip();
    body.classList.add('hud-idle');
  }
}

function scheduleHudHide(delayMs = HUD_STAGE_IDLE_MS) {
  clearTimeout(hudIdleTimer);
  if (
    state.clickThrough ||
    hudPointerOver ||
    state.editingUnit ||
    state.colorPanelOpen ||
    state.pptPanelOpen
  ) {
    return;
  }
  if (state.isFullscreen || state.running) {
    hudIdleTimer = setTimeout(hideHudNow, delayMs);
  }
}

function wakeHud(delayMs = HUD_STAGE_IDLE_MS) {
  if (state.clickThrough) return;
  body.classList.remove('hud-idle');
  scheduleHudHide(delayMs);
}

for (const hudEl of [topBar, hudDock, ...stepBtns]) {
  hudEl.addEventListener('mouseenter', () => {
    hudPointerOver = true;
    if (!state.clickThrough) {
      body.classList.remove('hud-idle');
      clearTimeout(hudIdleTimer);
    }
  });
  hudEl.addEventListener('mouseleave', () => {
    hudPointerOver = false;
    scheduleHudHide(HUD_LEAVE_BAR_MS);
  });
}

// Hide immediately when cursor leaves the window or focus moves to another app (e.g. PPT)
document.documentElement.addEventListener('mouseleave', () => {
  hudPointerOver = false;
  if (state.clickThrough || state.editingUnit || state.colorPanelOpen || state.pptPanelOpen) return;
  clearTimeout(hudIdleTimer);
  hudIdleTimer = setTimeout(hideHudNow, HUD_LEAVE_WINDOW_MS);
});

document.documentElement.addEventListener('mouseenter', () => {
  wakeHud();
});

window.addEventListener('blur', () => {
  hudPointerOver = false;
  if (state.clickThrough || state.editingUnit || state.colorPanelOpen || state.pptPanelOpen) return;
  clearTimeout(hudIdleTimer);
  hudIdleTimer = setTimeout(hideHudNow, HUD_LEAVE_WINDOW_MS);
});

// --- Custom Hover Shortcut Tooltip ---
const isMacPlatform = /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent || '');
const TOOLTIP_DELAY_MS = 180;
let tooltipTimer = null;
let tooltipTarget = null;

function formatShortcutKey(raw) {
  const k = raw.trim();
  if (isMacPlatform) return k;
  return k.replace(/⌘/g, 'Ctrl+').replace(/⇧/g, 'Shift+');
}

function hideTooltip() {
  clearTimeout(tooltipTimer);
  tooltipTimer = null;
  tooltipTarget = null;
  if (uiTooltip) {
    uiTooltip.classList.remove('visible');
    uiTooltip.setAttribute('aria-hidden', 'true');
  }
}

function showTooltipFor(el) {
  if (!uiTooltip || !el || state.clickThrough || body.classList.contains('hud-idle')) return;
  const label = el.dataset.tip;
  if (!label) return;

  const keysRaw = el.dataset.keys || '';
  const keys = keysRaw
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);

  uiTooltip.textContent = '';
  const textSpan = document.createElement('span');
  textSpan.textContent = label;
  uiTooltip.appendChild(textSpan);

  for (const key of keys) {
    const kbd = document.createElement('kbd');
    kbd.textContent = formatShortcutKey(key);
    uiTooltip.appendChild(kbd);
  }

  const pos = el.dataset.tipPos === 'bottom' ? 'bottom' : 'top';
  uiTooltip.dataset.pos = pos;
  uiTooltip.classList.remove('visible');

  const btnRect = el.getBoundingClientRect();
  const tipRect = uiTooltip.getBoundingClientRect();
  const margin = 8;

  let left = btnRect.left + (btnRect.width - tipRect.width) / 2;
  left = Math.max(margin, Math.min(left, window.innerWidth - tipRect.width - margin));

  let top = pos === 'bottom' ? btnRect.bottom + 8 : btnRect.top - tipRect.height - 8;
  if (pos === 'top' && top < margin) {
    top = btnRect.bottom + 8;
    uiTooltip.dataset.pos = 'bottom';
  } else if (pos === 'bottom' && top + tipRect.height > window.innerHeight - margin) {
    top = Math.max(margin, btnRect.top - tipRect.height - 8);
    uiTooltip.dataset.pos = 'top';
  }

  uiTooltip.style.left = `${Math.round(left)}px`;
  uiTooltip.style.top = `${Math.round(top)}px`;
  uiTooltip.setAttribute('aria-hidden', 'false');
  uiTooltip.classList.add('visible');
}

document.querySelectorAll('[data-tip]').forEach((el) => {
  el.addEventListener('mouseenter', () => {
    tooltipTarget = el;
    clearTimeout(tooltipTimer);
    tooltipTimer = setTimeout(() => {
      if (tooltipTarget === el) {
        showTooltipFor(el);
      }
    }, TOOLTIP_DELAY_MS);
  });

  el.addEventListener('mouseleave', () => {
    if (tooltipTarget === el) {
      hideTooltip();
    }
  });

  el.addEventListener('mousedown', () => {
    hideTooltip();
  });
});

window.addEventListener('blur', hideTooltip);

// --- Digit Color Customization ---
function hexLuminance(hex) {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return 1;
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function applyClockColor(hex, persist = true) {
  if (!/^#[0-9a-fA-F]{6}$/.test(hex)) return;
  const normalized = hex.toLowerCase();
  state.clockColor = normalized;
  document.documentElement.style.setProperty('--clock-color', normalized);
  body.dataset.clockTone = hexLuminance(normalized) < 0.22 ? 'dark' : 'light';
  colorPickerInput.value = normalized;
  colorSwatches.forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.color.toLowerCase() === normalized);
  });
  if (persist) {
    try {
      localStorage.setItem(COLOR_STORAGE_KEY, normalized);
    } catch {
      // ignore storage errors
    }
  }
}

function setColorPanelOpen(open) {
  if (open && state.pptPanelOpen) {
    setPptPanelOpen(false);
  }
  state.colorPanelOpen = open;
  colorRow.classList.toggle('hidden', !open);
  body.classList.toggle('color-open', open);
  btnColor.setAttribute('aria-expanded', String(open));
  if (open) {
    body.classList.remove('hud-idle');
    clearTimeout(hudIdleTimer);
  } else {
    scheduleHudHide(HUD_LEAVE_BAR_MS);
  }
}

// --- PowerPoint Slide Binding ---
function setPptPanelOpen(open) {
  if (open && state.colorPanelOpen) {
    setColorPanelOpen(false);
  }
  state.pptPanelOpen = open;
  pptRow.classList.toggle('hidden', !open);
  body.classList.toggle('ppt-open', open);
  btnPptBind.setAttribute('aria-expanded', String(open));
  if (open) {
    body.classList.remove('hud-idle');
    clearTimeout(hudIdleTimer);
  } else {
    scheduleHudHide(HUD_LEAVE_BAR_MS);
  }
}

function renderPptBindUi() {
  pptSlideInput.value = String(state.pptTargetSlide);
  btnPptAutostart.setAttribute('aria-pressed', String(state.pptAutoStart));
  btnPptBind.setAttribute('aria-pressed', String(state.pptBindEnabled));
  btnPptLabel.textContent = state.pptBindEnabled ? `P${state.pptTargetSlide}` : '绑页';
  btnPptToggleBind.textContent = state.pptBindEnabled ? '取消绑定' : '启用绑定';
  btnPptToggleBind.classList.toggle('primary', !state.pptBindEnabled);
  btnPptToggleBind.classList.toggle('danger', state.pptBindEnabled);
  pptAlignBtns.forEach((btn) => {
    btn.setAttribute('aria-pressed', String(btn.dataset.align === state.pptAlign));
  });
}

function savePptPrefs() {
  try {
    localStorage.setItem(PPT_SLIDE_STORAGE_KEY, String(state.pptTargetSlide));
    localStorage.setItem(PPT_AUTOSTART_STORAGE_KEY, String(state.pptAutoStart));
    localStorage.setItem(PPT_ALIGN_STORAGE_KEY, state.pptAlign);
  } catch {
    // ignore
  }
}

function loadSavedPptPrefs() {
  try {
    const s = parseInt(localStorage.getItem(PPT_SLIDE_STORAGE_KEY) || '', 10);
    if (!Number.isNaN(s) && s >= 1 && s <= 999) {
      state.pptTargetSlide = s;
    }
    state.pptAutoStart = localStorage.getItem(PPT_AUTOSTART_STORAGE_KEY) === 'true';
    const savedAlign = localStorage.getItem(PPT_ALIGN_STORAGE_KEY);
    if (savedAlign && ALIGN_LABELS[savedAlign]) {
      state.pptAlign = savedAlign;
    }
  } catch {
    // ignore
  }
  renderPptBindUi();
}

function applyFullscreenAlignPreset(align) {
  if (!state.isFullscreen || !state.isTransparent || align === 'custom') return;
  const w = window.innerWidth;
  const h = window.innerHeight;
  const xOff = Math.round(w * 0.28);
  const yOff = Math.round(h * 0.33);
  switch (align) {
    case 'center':
      state.clockX = 0;
      state.clockY = 0;
      break;
    case 'top-center':
      state.clockX = 0;
      state.clockY = -yOff;
      break;
    case 'bottom-center':
      state.clockX = 0;
      state.clockY = yOff;
      break;
    case 'top-left':
      state.clockX = -xOff;
      state.clockY = -yOff;
      break;
    case 'top-right':
      state.clockX = xOff;
      state.clockY = -yOff;
      break;
    case 'bottom-left':
      state.clockX = -xOff;
      state.clockY = yOff;
      break;
    case 'bottom-right':
      state.clockX = xOff;
      state.clockY = yOff;
      break;
    default:
      break;
  }
  applyClockTransform();
}

function syncPptBindToBackend() {
  if (!isTauri) return;
  invoke('set_ppt_bind', {
    enabled: state.pptBindEnabled,
    targetSlide: state.pptTargetSlide,
    autoStart: state.pptAutoStart,
    align: state.pptAlign,
  }).catch(console.error);
}

async function applyPptBindConfig(enabled) {
  const parsed = Math.max(1, Math.min(999, parseInt(pptSlideInput.value, 10) || state.pptTargetSlide || 1));
  state.pptTargetSlide = parsed;
  state.pptBindEnabled = enabled;
  savePptPrefs();
  renderPptBindUi();
  renderOverlayModes();

  if (isTauri) {
    try {
      await invoke('set_ppt_bind', {
        enabled,
        targetSlide: state.pptTargetSlide,
        autoStart: state.pptAutoStart,
        align: state.pptAlign,
      });
    } catch (err) {
      console.error(err);
    }
  }

  if (enabled) {
    setPptPanelOpen(false);
    const alignName = ALIGN_LABELS[state.pptAlign] || '正中';
    showToast(
      `已绑定 PowerPoint 第 ${state.pptTargetSlide} 页 · 放映自动「${alignName}」对齐，切其他页自动隐藏`,
      3400
    );
  } else {
    showToast('已取消 PowerPoint 绑页');
  }
}

async function detectCurrentPptSlide() {
  if (!isTauri) return;
  try {
    const res = await invoke('detect_ppt_slide');
    if (res.permissionDenied) {
      showToast('需授权访问 PowerPoint：已为你打开「系统设置 → 自动化」，请勾选 CueTimer', 4800);
      invoke('open_automation_settings').catch(console.error);
      return;
    }
    if (res.error) {
      showToast(`读取 PowerPoint 失败：${res.error}`, 4000);
      return;
    }
    if (!res.running) {
      showToast('请先打开 Microsoft PowerPoint', 2400);
      return;
    }
    if (res.slide) {
      state.pptTargetSlide = res.slide;
      savePptPrefs();
      renderPptBindUi();
      if (state.pptBindEnabled) {
        syncPptBindToBackend();
      }
      showToast(`已读取 PowerPoint 当前第 ${res.slide} 页`, 2400);
    } else {
      showToast('未检测到打开的幻灯片，请先在 PowerPoint 中打开一份 PPT', 2600);
    }
  } catch (err) {
    console.error(err);
    showToast(`读取失败：${err}`, 3500);
  }
}

function loadSavedClockColor() {
  try {
    const saved = localStorage.getItem(COLOR_STORAGE_KEY);
    if (saved && /^#[0-9a-fA-F]{6}$/.test(saved)) {
      applyClockColor(saved, false);
      return;
    }
  } catch {
    // ignore storage errors
  }
  applyClockColor(DEFAULT_CLOCK_COLOR, false);
}

// --- Toolbar Roving Tabindex Fallback (when native focusgroup is unavailable) ---
if (!('focusGroup' in HTMLElement.prototype) && controlsBar) {
  const getToolbarButtons = () =>
    Array.from(controlsBar.querySelectorAll('button')).filter(
      (b) => b.offsetParent !== null
    );

  const initButtons = getToolbarButtons();
  initButtons.forEach((b, i) => {
    b.tabIndex = i === 0 ? 0 : -1;
  });

  controlsBar.addEventListener('focusin', ({ target }) => {
    const items = getToolbarButtons();
    if (items.includes(target)) {
      items.forEach((b) => {
        b.tabIndex = b === target ? 0 : -1;
      });
    }
  });

  controlsBar.addEventListener('keydown', (e) => {
    const items = getToolbarButtons();
    const idx = items.indexOf(document.activeElement);
    if (idx === -1 || items.length === 0) return;

    let nextIdx = -1;
    if (e.key === 'ArrowRight') nextIdx = (idx + 1) % items.length;
    else if (e.key === 'ArrowLeft') nextIdx = (idx - 1 + items.length) % items.length;
    else if (e.key === 'Home') nextIdx = 0;
    else if (e.key === 'End') nextIdx = items.length - 1;

    if (nextIdx !== -1) {
      e.preventDefault();
      items[nextIdx].focus();
    }
  });
}

// --- Render ---
function renderClock() {
  const parts = msToParts(state.remainingMs);
  for (const unit of UNIT_ORDER) {
    const el = segEls[unit];
    const displayVal =
      state.editingUnit === unit && state.editBuffer.length > 0
        ? state.editBuffer.padStart(2, '0')
        : pad2(parts[unit]);
    if (el.textContent !== displayVal) {
      el.textContent = displayVal;
      el.setAttribute('aria-valuenow', String(parts[unit]));
    }
    el.classList.toggle('editing', state.editingUnit === unit);
  }

  body.dataset.running = String(state.running);
  body.classList.toggle('is-finished', state.finished);
  btnToggleLabel.textContent = state.running ? '暂停' : '开始';

  presetBtns.forEach((btn) => {
    const mins = Number(btn.dataset.minutes);
    const matches = !state.running && state.remainingMs === mins * 60 * 1000;
    btn.classList.toggle('active', matches);
  });
}

function renderOverlayModes() {
  body.dataset.bg = state.isTransparent ? 'transparent' : 'black';
  body.dataset.fullscreen = String(state.isFullscreen);
  body.dataset.clickThrough = String(state.clickThrough);

  btnBgBlack.setAttribute('aria-pressed', String(!state.isTransparent));
  btnBgTransparent.setAttribute('aria-pressed', String(state.isTransparent));

  btnFsLabel.textContent = state.isFullscreen ? '退出全屏' : '全屏';
  btnFullscreen.setAttribute('aria-pressed', String(state.isFullscreen));

  btnClickThrough.setAttribute('aria-pressed', String(state.clickThrough));
  const ctDisabled = !state.isTransparent && !state.clickThrough;
  btnClickThrough.setAttribute('aria-disabled', String(ctDisabled));
  btnClickThrough.dataset.tip = ctDisabled
    ? '穿透仅支持透明底，请先切为「透明」'
    : '开启 / 解除鼠标穿透';
  btnClickThrough.dataset.keys = ctDisabled ? '' : '⌘⇧L';

  if (state.pptBindEnabled) {
    const alignName = ALIGN_LABELS[state.pptAlign] || '正中';
    const liveNote = state.pptPermissionDenied
      ? '需授权访问 PowerPoint'
      : state.pptCurrentSlide
        ? `当前第 ${state.pptCurrentSlide} 页`
        : '等待 PowerPoint';
    dragHint.textContent = `PPT 第 ${state.pptTargetSlide} 页 · 放映「${alignName}」（${liveNote}）`;
  } else if (state.isFullscreen && state.isTransparent) {
    dragHint.textContent = '全屏透明底 · 鼠标移开即隐藏菜单 · 拖动数字调位置';
  } else if (state.isFullscreen) {
    dragHint.textContent = '全屏黑底 · 鼠标移开即隐藏菜单 · 移动鼠标随时呼出';
  } else if (state.isTransparent) {
    dragHint.textContent = '透明悬浮窗 · 鼠标移出窗口即隐藏菜单 · 可点「穿透」操作 PPT';
  } else {
    dragHint.textContent = '拖动窗口移动 · 边缘缩放 · 鼠标移开即隐藏菜单';
  }

  applyClockTransform();
  if (state.clickThrough) {
    clearTimeout(hudIdleTimer);
    body.classList.add('hud-idle');
  } else {
    wakeHud();
  }
}

function applyClockTransform() {
  if (state.isFullscreen && state.isTransparent) {
    document.documentElement.style.setProperty('--clock-x', `${state.clockX}px`);
    document.documentElement.style.setProperty('--clock-y', `${state.clockY}px`);
    document.documentElement.style.setProperty('--clock-scale', String(state.clockScale));
  } else {
    document.documentElement.style.setProperty('--clock-x', '0px');
    document.documentElement.style.setProperty('--clock-y', '0px');
    document.documentElement.style.setProperty('--clock-scale', '1');
  }
}

// --- Timer Core ---
function tick() {
  if (!state.running) return;
  const now = performance.now();
  const left = Math.max(0, state.endTimestamp - now);
  state.remainingMs = left;

  if (left <= 0) {
    state.running = false;
    state.finished = true;
    state.remainingMs = 0;
    cancelAnimationFrame(state.rafId);
    state.rafId = null;
    renderClock();
    syncTimerStateToBackend();
    wakeHud();
    return;
  }

  renderClock();
  state.rafId = requestAnimationFrame(tick);
}

function startTimer() {
  commitEdit();
  if (state.remainingMs <= 0) {
    if (state.initialMs > 0) {
      state.remainingMs = state.initialMs;
    } else {
      showToast('请先设置倒计时时间');
      return;
    }
  }
  state.finished = false;
  state.running = true;
  state.endTimestamp = performance.now() + state.remainingMs;
  renderClock();
  syncTimerStateToBackend();
  wakeHud();
  cancelAnimationFrame(state.rafId);
  state.rafId = requestAnimationFrame(tick);
}

function pauseTimer() {
  if (!state.running) return;
  state.remainingMs = Math.max(0, state.endTimestamp - performance.now());
  state.running = false;
  cancelAnimationFrame(state.rafId);
  state.rafId = null;
  renderClock();
  syncTimerStateToBackend();
  wakeHud();
}

function toggleTimer() {
  if (state.running) {
    pauseTimer();
  } else {
    startTimer();
  }
}

function resetTimer() {
  commitEdit();
  state.running = false;
  state.finished = false;
  cancelAnimationFrame(state.rafId);
  state.rafId = null;
  state.remainingMs = state.initialMs;
  renderClock();
  syncTimerStateToBackend();
  wakeHud();
}

function setDurationMs(ms) {
  commitEdit();
  const clamped = Math.max(0, Math.min(ms, partsToMs({ hours: 99, minutes: 59, seconds: 59 })));
  state.running = false;
  state.finished = false;
  cancelAnimationFrame(state.rafId);
  state.rafId = null;
  state.initialMs = clamped;
  state.remainingMs = clamped;
  renderClock();
  syncTimerStateToBackend();
  wakeHud();
}

function adjustUnit(unit, delta) {
  if (state.running) return;
  commitEdit();
  const parts = msToParts(state.remainingMs);
  const max = MAX_BY_UNIT[unit];
  let next = parts[unit] + delta;
  if (next > max) next = 0;
  if (next < 0) next = max;
  parts[unit] = next;
  const ms = partsToMs(parts);
  state.finished = false;
  state.initialMs = ms;
  state.remainingMs = ms;
  renderClock();
  wakeHud();
}

// --- Direct Segment Editing ---
function beginEdit(unit) {
  if (state.running || state.clickThrough) return;
  if (state.colorPanelOpen) setColorPanelOpen(false);
  if (state.pptPanelOpen) setPptPanelOpen(false);
  if (state.editingUnit && state.editingUnit !== unit) {
    commitEdit();
  }
  state.finished = false;
  state.editingUnit = unit;
  state.editBuffer = '';
  segEls[unit].focus();
  renderClock();
  body.classList.remove('hud-idle');
  clearTimeout(hudIdleTimer);
}

function commitEdit() {
  if (!state.editingUnit) return;
  const unit = state.editingUnit;
  if (state.editBuffer.length > 0) {
    const val = Math.min(MAX_BY_UNIT[unit], parseInt(state.editBuffer, 10) || 0);
    const parts = msToParts(state.remainingMs);
    parts[unit] = val;
    const ms = partsToMs(parts);
    state.initialMs = ms;
    state.remainingMs = ms;
  }
  state.editingUnit = null;
  state.editBuffer = '';
  renderClock();
  wakeHud();
}

function handleSegmentKeydown(unit, e) {
  if (state.running) return;

  if (e.key >= '0' && e.key <= '9') {
    e.preventDefault();
    e.stopPropagation();
    if (state.editingUnit !== unit) {
      state.editingUnit = unit;
      state.editBuffer = '';
    }
    state.editBuffer = (state.editBuffer + e.key).slice(-2);
    const rawVal = parseInt(state.editBuffer, 10);
    const clamped = Math.min(MAX_BY_UNIT[unit], rawVal);
    if (clamped !== rawVal) {
      state.editBuffer = pad2(clamped);
    }
    renderClock();

    if (state.editBuffer.length === 2) {
      const idx = UNIT_ORDER.indexOf(unit);
      commitEdit();
      if (idx < UNIT_ORDER.length - 1) {
        beginEdit(UNIT_ORDER[idx + 1]);
      } else {
        segEls[unit].blur();
      }
    }
    return;
  }

  if (e.key === 'Backspace') {
    e.preventDefault();
    e.stopPropagation();
    if (state.editingUnit !== unit) {
      state.editingUnit = unit;
      state.editBuffer = '';
    } else {
      state.editBuffer = state.editBuffer.slice(0, -1);
    }
    renderClock();
    return;
  }

  if (e.key === 'ArrowUp') {
    e.preventDefault();
    e.stopPropagation();
    adjustUnit(unit, 1);
    return;
  }

  if (e.key === 'ArrowDown') {
    e.preventDefault();
    e.stopPropagation();
    adjustUnit(unit, -1);
    return;
  }

  if (e.key === 'ArrowLeft') {
    e.preventDefault();
    e.stopPropagation();
    const idx = UNIT_ORDER.indexOf(unit);
    commitEdit();
    if (idx > 0) beginEdit(UNIT_ORDER[idx - 1]);
    return;
  }

  if (e.key === 'ArrowRight') {
    e.preventDefault();
    e.stopPropagation();
    const idx = UNIT_ORDER.indexOf(unit);
    commitEdit();
    if (idx < UNIT_ORDER.length - 1) beginEdit(UNIT_ORDER[idx + 1]);
    return;
  }

  if (e.key === 'Enter') {
    e.preventDefault();
    e.stopPropagation();
    commitEdit();
    segEls[unit].blur();
    return;
  }

  if (e.key === 'Escape') {
    e.preventDefault();
    e.stopPropagation();
    state.editingUnit = null;
    state.editBuffer = '';
    segEls[unit].blur();
    renderClock();
    wakeHud();
  }
}

// Smooth trackpad & mouse wheel accumulator per segment
const wheelAccum = { hours: 0, minutes: 0, seconds: 0 };
const WHEEL_THRESHOLD = 32;

for (const unit of UNIT_ORDER) {
  const el = segEls[unit];

  el.addEventListener('click', (e) => {
    e.stopPropagation();
    if (!state.running) {
      beginEdit(unit);
    }
  });

  el.addEventListener('keydown', (e) => handleSegmentKeydown(unit, e));

  el.addEventListener('blur', () => {
    if (state.editingUnit === unit) {
      commitEdit();
    }
  });

  el.addEventListener(
    'wheel',
    (e) => {
      if (state.running || state.clickThrough) return;
      e.preventDefault();
      e.stopPropagation();
      wheelAccum[unit] += e.deltaY;
      if (Math.abs(wheelAccum[unit]) >= WHEEL_THRESHOLD) {
        const steps = Math.trunc(wheelAccum[unit] / WHEEL_THRESHOLD);
        wheelAccum[unit] -= steps * WHEEL_THRESHOLD;
        adjustUnit(unit, -steps);
      }
    },
    { passive: false }
  );
}

// Physical ▲ / ▼ stepper buttons with press-and-hold auto-repeat
stepBtns.forEach((btn) => {
  const unit = btn.dataset.unit;
  const delta = Number(btn.dataset.delta);
  let holdDelay = null;
  let holdInterval = null;
  let didHold = false;

  const stopHold = () => {
    clearTimeout(holdDelay);
    clearInterval(holdInterval);
    holdDelay = null;
    holdInterval = null;
  };

  btn.addEventListener('mousedown', (e) => {
    if (e.button !== 0 || state.running || state.clickThrough) return;
    e.stopPropagation();
    didHold = false;
    holdDelay = setTimeout(() => {
      didHold = true;
      adjustUnit(unit, delta);
      holdInterval = setInterval(() => adjustUnit(unit, delta), 95);
    }, 360);
  });

  btn.addEventListener('mouseup', stopHold);
  btn.addEventListener('mouseleave', stopHold);
  window.addEventListener('blur', stopHold);

  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    if (didHold) {
      didHold = false;
      return;
    }
    adjustUnit(unit, delta);
  });
});

// --- Native Overlay Bridges ---
async function setTransparent(transparent) {
  state.isTransparent = transparent;
  if (!transparent && state.clickThrough) {
    state.clickThrough = false;
  }
  renderOverlayModes();
  showToast(
    transparent
      ? '已切换为透明底 · 可叠放在 PPT 上并支持鼠标穿透'
      : '已切换为纯黑底（黑底不支持穿透，确保操作安全）'
  );
  if (isTauri) {
    try {
      await invoke('set_transparent_mode', { transparent });
    } catch (err) {
      console.error(err);
    }
  }
}

async function setFullscreen(enabled) {
  if (isTauri) {
    try {
      await invoke('set_fullscreen_overlay', { enabled });
    } catch (err) {
      console.error(err);
    }
  } else {
    state.isFullscreen = enabled;
    renderOverlayModes();
    if (enabled) {
      showToast('已进入全屏 · 鼠标移开菜单自动隐身，移动鼠标随时呼出', 2200);
    }
  }
}

async function setClickThrough(enabled) {
  commitEdit();
  if (state.colorPanelOpen) setColorPanelOpen(false);
  if (state.pptPanelOpen) setPptPanelOpen(false);
  if (enabled && !state.isTransparent) {
    showToast('鼠标穿透必须使用透明底，请先点击「透明」切换', 2600);
    return;
  }

  if (isTauri) {
    try {
      await invoke('set_click_through', { enabled });
    } catch (err) {
      console.error(err);
    }
  } else {
    state.clickThrough = enabled;
    renderOverlayModes();
  }
}

function recenterClock() {
  state.clockX = 0;
  state.clockY = 0;
  state.clockScale = 1;
  applyClockTransform();
  if (state.pptAlign !== 'center') {
    state.pptAlign = 'center';
    savePptPrefs();
    renderPptBindUi();
    renderOverlayModes();
    if (state.pptBindEnabled) syncPptBindToBackend();
  }
}

function adjustClockScale(delta) {
  state.clockScale = Math.max(0.25, Math.min(2.2, Number((state.clockScale + delta).toFixed(2))));
  applyClockTransform();
}

// --- Dragging & Resizing ---
const appEl = document.getElementById('app');
appEl.addEventListener('mousedown', async (e) => {
  if (e.button !== 0 || state.clickThrough) return;
  if (
    e.target.closest('.segment-value') ||
    e.target.closest('button') ||
    e.target.closest('.resize-edge') ||
    e.target.closest('.controls-bar') ||
    e.target.closest('.presets-row') ||
    e.target.closest('.color-row') ||
    e.target.closest('.ppt-row')
  ) {
    return;
  }

  // If HUD was idle when clicked over the dock/top-bar area, wake HUD instead of starting a drag
  if (body.classList.contains('hud-idle')) {
    const dockRect = hudDock.getBoundingClientRect();
    const topRect = topBar.getBoundingClientRect();
    const inDock =
      e.clientX >= dockRect.left &&
      e.clientX <= dockRect.right &&
      e.clientY >= dockRect.top &&
      e.clientY <= dockRect.bottom;
    const inTop =
      e.clientX >= topRect.left &&
      e.clientX <= topRect.right &&
      e.clientY >= topRect.top &&
      e.clientY <= topRect.bottom;
    if (inDock || inTop) {
      wakeHud();
      return;
    }
  }

  commitEdit();
  if (state.colorPanelOpen) {
    setColorPanelOpen(false);
  }
  if (state.pptPanelOpen) {
    setPptPanelOpen(false);
  }

  if (!state.isFullscreen && appWindow) {
    try {
      await appWindow.startDragging();
    } catch (err) {
      console.error(err);
    }
  }
});

// Transparent fullscreen mode: drag the clock block freely anywhere over the PPT slide
clockAnchor.addEventListener('mousedown', (e) => {
  if (e.button !== 0 || state.clickThrough) return;
  if (!state.isFullscreen || !state.isTransparent) return;
  if (e.target.closest('.clock-scale-handle') || e.target.closest('.seg-step')) return;

  const startX = e.clientX;
  const startY = e.clientY;
  const origX = state.clockX;
  const origY = state.clockY;
  let moved = false;

  const onMove = (ev) => {
    const dx = ev.clientX - startX;
    const dy = ev.clientY - startY;
    if (!moved && Math.hypot(dx, dy) > 4) {
      moved = true;
      commitEdit();
      clockAnchor.classList.add('dragging-clock');
    }
    if (moved) {
      state.clockX = origX + dx;
      state.clockY = origY + dy;
      applyClockTransform();
      if (state.pptAlign !== 'custom') {
        state.pptAlign = 'custom';
        savePptPrefs();
        renderPptBindUi();
        if (state.pptBindEnabled) syncPptBindToBackend();
      }
    }
  };

  const onUp = () => {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
    clockAnchor.classList.remove('dragging-clock');
  };

  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
});

clockAnchor.addEventListener('dblclick', (e) => {
  if (
    state.isFullscreen &&
    state.isTransparent &&
    !e.target.closest('.segment-value') &&
    !e.target.closest('button')
  ) {
    recenterClock();
    showToast('已恢复居中与默认大小');
  }
});

clockScaleHandle.addEventListener('mousedown', (e) => {
  e.preventDefault();
  e.stopPropagation();
  if (!state.isFullscreen || !state.isTransparent) return;

  const startX = e.clientX;
  const startY = e.clientY;
  const origScale = state.clockScale;
  clockAnchor.classList.add('dragging-clock');

  const onMove = (ev) => {
    const delta = (ev.clientX - startX + (ev.clientY - startY)) / 240;
    state.clockScale = Math.max(0.25, Math.min(2.2, origScale + delta));
    applyClockTransform();
  };

  const onUp = () => {
    window.removeEventListener('mousemove', onMove);
    window.removeEventListener('mouseup', onUp);
    clockAnchor.classList.remove('dragging-clock');
  };

  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp);
});

document.querySelectorAll('.resize-edge').forEach((edge) => {
  edge.addEventListener('mousedown', async (e) => {
    if (e.button !== 0 || state.isFullscreen || state.clickThrough || !appWindow) return;
    e.preventDefault();
    e.stopPropagation();
    const dir = edge.dataset.resize;
    try {
      await appWindow.startResizeDragging(dir);
    } catch (err) {
      console.error(err);
    }
  });
});

// --- Button Events ---
btnToggle.addEventListener('click', () => {
  toggleTimer();
  btnToggle.blur();
});
btnReset.addEventListener('click', () => {
  resetTimer();
  btnReset.blur();
});
btnBgBlack.addEventListener('click', () => setTransparent(false));
btnBgTransparent.addEventListener('click', () => setTransparent(true));
btnColor.addEventListener('click', (e) => {
  e.stopPropagation();
  setColorPanelOpen(!state.colorPanelOpen);
});
colorSwatches.forEach((btn) => {
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    applyClockColor(btn.dataset.color);
    setColorPanelOpen(false);
  });
});
colorPickerInput.addEventListener('input', (e) => {
  applyClockColor(e.target.value);
});
colorPickerInput.addEventListener('change', (e) => {
  applyClockColor(e.target.value);
  setColorPanelOpen(false);
});
btnFullscreen.addEventListener('click', () => setFullscreen(!state.isFullscreen));
btnTopExitFs.addEventListener('click', () => setFullscreen(false));
btnClickThrough.addEventListener('click', () => setClickThrough(!state.clickThrough));
btnPptBind.addEventListener('click', (e) => {
  e.stopPropagation();
  setPptPanelOpen(!state.pptPanelOpen);
});
btnPptDec.addEventListener('click', (e) => {
  e.stopPropagation();
  state.pptTargetSlide = Math.max(1, state.pptTargetSlide - 1);
  savePptPrefs();
  renderPptBindUi();
  if (state.pptBindEnabled) syncPptBindToBackend();
});
btnPptInc.addEventListener('click', (e) => {
  e.stopPropagation();
  state.pptTargetSlide = Math.min(999, state.pptTargetSlide + 1);
  savePptPrefs();
  renderPptBindUi();
  if (state.pptBindEnabled) syncPptBindToBackend();
});
pptSlideInput.addEventListener('change', () => {
  const val = Math.max(1, Math.min(999, parseInt(pptSlideInput.value, 10) || 1));
  state.pptTargetSlide = val;
  savePptPrefs();
  renderPptBindUi();
  if (state.pptBindEnabled) syncPptBindToBackend();
});
btnPptDetect.addEventListener('click', (e) => {
  e.stopPropagation();
  detectCurrentPptSlide();
});
btnPptAutostart.addEventListener('click', (e) => {
  e.stopPropagation();
  state.pptAutoStart = !state.pptAutoStart;
  savePptPrefs();
  renderPptBindUi();
  if (state.pptBindEnabled) syncPptBindToBackend();
});
pptAlignBtns.forEach((btn) => {
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    const align = btn.dataset.align;
    state.pptAlign = align;
    savePptPrefs();
    renderPptBindUi();
    renderOverlayModes();
    if (state.isFullscreen && state.isTransparent && align !== 'custom') {
      applyFullscreenAlignPreset(align);
    } else if (!state.isFullscreen && align !== 'custom' && isTauri && !state.pptInSlideshow) {
      // Also snap immediately when previewing alignment on screen
      invoke('snap_window_position', { align }).catch(console.error);
    }
    if (state.pptBindEnabled) {
      syncPptBindToBackend();
    }
    const label = ALIGN_LABELS[align] || align;
    showToast(
      align === 'custom'
        ? '已设为「自由」定位：放映时拖动到任意位置会自动记住'
        : `放映定位已设为「${label}」· 放映到绑定页时将自动精确对齐`,
      2400
    );
  });
});
btnPptToggleBind.addEventListener('click', (e) => {
  e.stopPropagation();
  applyPptBindConfig(!state.pptBindEnabled);
});
btnScaleDown.addEventListener('click', () => adjustClockScale(-0.12));
btnScaleUp.addEventListener('click', () => adjustClockScale(0.12));
btnRecenter.addEventListener('click', recenterClock);

btnMinimize.addEventListener('click', async () => {
  hideTooltip();
  if (isTauri) {
    try {
      await invoke('minimize_app');
      return;
    } catch (err) {
      console.error(err);
    }
  }
  if (appWindow) {
    await appWindow.minimize();
  }
});

btnClose.addEventListener('click', async () => {
  if (isTauri) {
    try {
      await invoke('quit_app');
      return;
    } catch (err) {
      console.error(err);
    }
  }
  if (appWindow) {
    await appWindow.close();
  }
});

presetBtns.forEach((btn) => {
  btn.addEventListener('click', () => {
    const mins = Number(btn.dataset.minutes);
    setDurationMs(mins * 60 * 1000);
  });
});

// --- Keyboard Shortcuts (when window has focus) ---
window.addEventListener('keydown', (e) => {
  if (state.editingUnit) return;
  if (e.target && e.target.tagName === 'INPUT') {
    if (e.key === 'Escape' && state.pptPanelOpen) {
      e.preventDefault();
      setPptPanelOpen(false);
    } else if (e.key === 'Enter' && e.target === pptSlideInput) {
      e.preventDefault();
      applyPptBindConfig(true);
    }
    return;
  }

  if (e.code === 'Space') {
    e.preventDefault();
    toggleTimer();
    return;
  }

  const key = e.key.toLowerCase();
  if (key === 'r' && !e.metaKey && !e.ctrlKey) {
    e.preventDefault();
    resetTimer();
  } else if (key === 'b' && !e.metaKey && !e.ctrlKey) {
    e.preventDefault();
    setTransparent(!state.isTransparent);
  } else if (key === 'f' && !e.metaKey && !e.ctrlKey) {
    e.preventDefault();
    setFullscreen(!state.isFullscreen);
  } else if (e.key === 'Escape' && state.pptPanelOpen) {
    e.preventDefault();
    setPptPanelOpen(false);
  } else if (e.key === 'Escape' && state.colorPanelOpen) {
    e.preventDefault();
    setColorPanelOpen(false);
  } else if (e.key === 'Escape' && state.isFullscreen) {
    e.preventDefault();
    setFullscreen(false);
  } else if ((e.key === '+' || e.key === '=') && state.isFullscreen && state.isTransparent) {
    e.preventDefault();
    adjustClockScale(0.1);
  } else if (e.key === '-' && state.isFullscreen && state.isTransparent) {
    e.preventDefault();
    adjustClockScale(-0.1);
  }
});

// Wake HUD immediately on hover, movement, click, or touch; keep hudPointerOver synced even after waking from pointer-events: none
function handlePointerMove(e) {
  if (state.clickThrough) return;
  const overHud = Boolean(
    e.target && e.target.closest && e.target.closest('#top-bar, #hud-dock, .seg-step')
  );
  hudPointerOver = overHud;
  body.classList.remove('hud-idle');
  if (overHud) {
    clearTimeout(hudIdleTimer);
  } else {
    scheduleHudHide(HUD_STAGE_IDLE_MS);
  }
}

window.addEventListener('mousemove', handlePointerMove, { passive: true });
window.addEventListener('pointermove', handlePointerMove, { passive: true });
window.addEventListener('pointerdown', (e) => handlePointerMove(e), { passive: true });
window.addEventListener('touchstart', () => wakeHud(), { passive: true });

// --- Tauri Event Sync (from global shortcuts, tray menu & floating pill) ---
async function initTauriListeners() {
  if (!isTauri) return;

  try {
    const initial = await invoke('get_overlay_state');
    state.clickThrough = initial.clickThrough;
    state.isFullscreen = initial.isFullscreen;
    state.isTransparent = initial.isTransparent;
    state.pptBindEnabled = initial.pptBindEnabled;
    if (initial.pptBindEnabled) {
      state.pptTargetSlide = initial.pptTargetSlide;
      state.pptAutoStart = initial.pptAutoStart;
      if (initial.pptAlign && ALIGN_LABELS[initial.pptAlign]) {
        state.pptAlign = initial.pptAlign;
      }
    }
    state.pptCurrentSlide = initial.pptCurrentSlide;
    state.pptInSlideshow = initial.pptInSlideshow;
    state.pptPermissionDenied = initial.pptPermissionDenied;
    renderPptBindUi();
    renderOverlayModes();
  } catch (err) {
    console.error(err);
  }

  await listen('overlay-state', (event) => {
    const next = event.payload;
    const ctChanged = next.clickThrough !== state.clickThrough;
    const bgChanged = next.isTransparent !== state.isTransparent;
    const fsChanged = next.isFullscreen !== state.isFullscreen;
    const permDeniedNow = next.pptPermissionDenied && !state.pptPermissionDenied;

    state.clickThrough = next.clickThrough;
    state.isFullscreen = next.isFullscreen;
    state.isTransparent = next.isTransparent;
    state.pptBindEnabled = next.pptBindEnabled;
    if (next.pptBindEnabled) {
      state.pptTargetSlide = next.pptTargetSlide;
      state.pptAutoStart = next.pptAutoStart;
      if (next.pptAlign && ALIGN_LABELS[next.pptAlign]) {
        state.pptAlign = next.pptAlign;
      }
    }
    state.pptCurrentSlide = next.pptCurrentSlide;
    state.pptInSlideshow = next.pptInSlideshow;
    state.pptPermissionDenied = next.pptPermissionDenied;
    renderPptBindUi();
    renderOverlayModes();

    if (permDeniedNow) {
      showToast('请在「系统设置 → 隐私与安全性 → 自动化」允许 CueTimer 访问 PowerPoint', 4200);
    } else if (ctChanged) {
      showToast(
        next.clickThrough
          ? '已开启透明穿透 · 可直接操作底层 PPT，点底部「解除穿透」随时恢复'
          : '已解除鼠标穿透 · 可自由拖动与调节',
        3000
      );
    } else if (fsChanged && next.isFullscreen) {
      showToast('已进入全屏 · 鼠标移开菜单自动隐身，移动鼠标随时呼出', 2200);
    } else if (bgChanged) {
      showToast(next.isTransparent ? '已切换为透明底' : '已切换为纯黑底');
    }
  });

  await listen('ppt-slide-event', (event) => {
    if (event.payload === 'entered-target') {
      if (state.isFullscreen && state.isTransparent && state.pptAlign !== 'custom') {
        applyFullscreenAlignPreset(state.pptAlign);
      }
      if (state.pptAutoStart && !state.running) {
        startTimer();
      }
    } else if (event.payload === 'left-target') {
      if (state.running) {
        pauseTimer();
      }
    }
  });

  await listen('tray-action', (event) => {
    switch (event.payload) {
      case 'toggle-run':
        toggleTimer();
        break;
      case 'reset':
        resetTimer();
        break;
      case 'recenter-clock':
        recenterClock();
        break;
      default:
        break;
    }
  });
}

// --- Boot ---
loadSavedClockColor();
loadSavedPptPrefs();
renderClock();
renderOverlayModes();
initTauriListeners();
