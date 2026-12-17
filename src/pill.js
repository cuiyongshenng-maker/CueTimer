import { invoke } from '@tauri-apps/api/core';
import { listen } from '@tauri-apps/api/event';
import { getCurrentWindow } from '@tauri-apps/api/window';

const isTauri = Boolean(window.__TAURI_INTERNALS__);
const appWindow = isTauri ? getCurrentWindow() : null;

const pillBar = document.getElementById('pill-bar');
const pillDrag = document.getElementById('pill-drag');
const btnUnlock = document.getElementById('pill-unlock');
const btnToggle = document.getElementById('pill-toggle');
const btnReset = document.getElementById('pill-reset');
const btnExitFs = document.getElementById('pill-exit-fs');

const isMacPlatform = /Mac|iPhone|iPad/i.test(navigator.platform || navigator.userAgent || '');
const scMod = isMacPlatform ? '⌘⇧' : 'Ctrl+Shift+';
btnUnlock.title = `立即解除鼠标穿透 (${scMod}L)`;
btnToggle.title = `开始 / 暂停倒计时 (${scMod}P)`;

if (!('focusGroup' in HTMLElement.prototype) && pillBar) {
  const getItems = () =>
    Array.from(pillBar.querySelectorAll('button')).filter(
      (b) => !b.classList.contains('hidden')
    );

  getItems().forEach((b, i) => {
    b.tabIndex = i === 0 ? 0 : -1;
  });

  pillBar.addEventListener('focusin', ({ target }) => {
    const items = getItems();
    if (items.includes(target)) {
      items.forEach((b) => {
        b.tabIndex = b === target ? 0 : -1;
      });
    }
  });

  pillBar.addEventListener('keydown', (e) => {
    const items = getItems();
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

function applyState(state) {
  btnToggle.textContent = state.timerRunning ? '暂停' : '开始';
  btnExitFs.classList.toggle('hidden', !state.isFullscreen);
}

pillDrag.addEventListener('mousedown', async (e) => {
  if (e.button !== 0 || !appWindow) return;
  try {
    await appWindow.startDragging();
  } catch (err) {
    console.error(err);
  }
});

btnUnlock.addEventListener('click', () => {
  if (isTauri) invoke('pill_action', { action: 'unlock' }).catch(console.error);
});

btnToggle.addEventListener('click', () => {
  if (isTauri) invoke('pill_action', { action: 'toggle-run' }).catch(console.error);
});

btnReset.addEventListener('click', () => {
  if (isTauri) invoke('pill_action', { action: 'reset' }).catch(console.error);
});

btnExitFs.addEventListener('click', () => {
  if (isTauri) invoke('pill_action', { action: 'exit-fullscreen' }).catch(console.error);
});

async function init() {
  if (!isTauri) return;
  try {
    const initial = await invoke('get_overlay_state');
    applyState(initial);
  } catch (err) {
    console.error(err);
  }

  await listen('overlay-state', (event) => {
    applyState(event.payload);
  });
}

init();
