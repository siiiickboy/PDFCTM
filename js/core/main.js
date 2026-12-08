/* =========================================================================
   PDFCTM · Arranque: intro, orientación, instalación (PWA), arrastrar y
   soltar, donaciones y router.
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;

  /* ---------------------------------------------------------------- Íconos */
  document.querySelectorAll('[data-icon]').forEach((el) => {
    el.innerHTML = App.icon(el.dataset.icon, el.classList.contains('tool-icon') ? 26 : 16);
  });
  document.querySelector('.brand-logo').innerHTML = App.icon('fileText', 18);
  const backBtn = document.getElementById('btn-back');
  backBtn.innerHTML = App.icon('back', 22);
  backBtn.addEventListener('click', () => App.go('home'));

  /* ----------------------------------------------------------------- Intro */
  const intro = document.getElementById('intro');
  let introShown = false;
  try { introShown = sessionStorage.getItem('pdfctm:intro') === '1'; } catch (_) { /* nada */ }
  const closeIntro = () => {
    intro.classList.add('gone');
    try { sessionStorage.setItem('pdfctm:intro', '1'); } catch (_) { /* nada */ }
  };
  if (introShown) closeIntro();
  else {
    intro.addEventListener('click', closeIntro);
    intro.addEventListener('animationend', (e) => { if (e.target === intro) closeIntro(); });
    setTimeout(closeIntro, 1500);
  }

  /* ------------------------------------------------------------ Orientación */
  const isStandalone = () => window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
  function tryLockPortrait() {
    if (!App.isTouch() || !screen.orientation || !screen.orientation.lock) return;
    if (!isStandalone() && !document.fullscreenElement) return; // los navegadores solo lo permiten instalada o en pantalla completa
    screen.orientation.lock('portrait').catch(() => { /* el aviso de "gira tu celular" cubre este caso */ });
  }
  tryLockPortrait();
  document.addEventListener('fullscreenchange', tryLockPortrait);

  /* ------------------------------------------------------- Instalación (PWA) */
  const btnInstall = document.getElementById('btn-install');
  const installHint = document.getElementById('install-hint');
  let deferredPrompt = null;
  btnInstall.innerHTML = App.icon('install', 18) + '<span>Instalar en este equipo</span>';

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredPrompt = e;
    if (!isStandalone()) btnInstall.hidden = false;
  });
  btnInstall.addEventListener('click', async () => {
    if (!deferredPrompt) return;
    deferredPrompt.prompt();
    const choice = await deferredPrompt.userChoice;
    if (choice && choice.outcome === 'accepted') App.toast('¡Instalada! Búscala como PDFCTM en tu equipo.', 'success');
    deferredPrompt = null;
    btnInstall.hidden = true;
  });
  window.addEventListener('appinstalled', () => { btnInstall.hidden = true; installHint.hidden = true; });

  const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  if (isIOS && !isStandalone()) {
    installHint.hidden = false;
    installHint.textContent = 'Para instalarla en iPhone o iPad: toca Compartir y luego "Agregar a inicio".';
  }
  if (location.protocol === 'file:') {
    installHint.hidden = false;
    installHint.textContent = 'Estás abriendo el archivo directamente. Para instalarla como app y usarla sin internet, publícala en un servidor con HTTPS (por ejemplo GitHub Pages). Revisa el README.';
  }

  // Ajuste de íconos de archivos: solo en PC con Windows
  if (/Windows/i.test(navigator.userAgent) && !App.isTouch() && location.protocol !== 'file:') {
    document.getElementById('win-icons').hidden = false;
  }

  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('sw.js').then((reg) => {
        reg.addEventListener('updatefound', () => {
          const nw = reg.installing;
          if (!nw) return;
          nw.addEventListener('statechange', () => {
            if (nw.state === 'installed' && navigator.serviceWorker.controller) {
              App.toast('Hay una versión nueva de PDFCTM.', 'info', { label: 'Actualizar', onClick: () => location.reload() });
            }
          });
        });
      }).catch((err) => console.warn('Service worker no registrado:', err));
    });
  }

  /* --------------------------------------------- Abrir archivos con la app (PC) */
  if ('launchQueue' in window && window.launchQueue) {
    window.launchQueue.setConsumer(async (params) => {
      if (!params.files || !params.files.length) return;
      const file = await params.files[0].getFile();
      App.openFileInEditor(file);
    });
  }

  /* --------------------------------------------------- Arrastrar y soltar */
  const dropOverlay = document.getElementById('drop-overlay');
  let dragDepth = 0;
  const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
  window.addEventListener('dragenter', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth++;
    dropOverlay.hidden = false;
  });
  window.addEventListener('dragleave', (e) => {
    if (!hasFiles(e)) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) dropOverlay.hidden = true;
  });
  window.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('drop', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth = 0;
    dropOverlay.hidden = true;
    const files = Array.from(e.dataTransfer.files || []);
    if (!files.length) return;
    const v = App.views[App.currentView()];
    if (v && v.onDrop && v.onDrop(files) !== false) return;
    App.openFileInEditor(files[0]);
  });

  /* ------------------------------------------------------------ Donaciones */
  App.openDonate = function () {
    const tpl = document.getElementById('tpl-donate');
    const body = tpl.content.cloneNode(true);
    const wrap = document.createElement('div');
    wrap.appendChild(body);
    wrap.addEventListener('click', async (e) => {
      const b = e.target.closest('[data-copy]');
      if (!b) return;
      await App.copyText(b.dataset.copy);
      const old = b.textContent;
      b.textContent = '¡Copiado!';
      setTimeout(() => { b.textContent = old; }, 1500);
    });
    App.dialog({ title: 'Apoya el desarrollo de PDFCTM', body: wrap, wide: true });
  };
  document.getElementById('btn-donate').addEventListener('click', App.openDonate);

  /* ---------------------------------------------------------------- Router */
  App.registerView('home', { title: 'Inicio' });
  App.startRouter();
})();
