// Píldora flotante discreta en iinvision (abajo a la derecha, sin chocar con Autollenado ni Notas VOID)
// para abrir el tablero Aut Super en un clic tras descargar el Excel del proyecto.
(() => {
  'use strict';
  if (window.__autSuperIinvisionCargado) return;
  window.__autSuperIinvisionCargado = true;

  const dock = document.createElement('div');
  dock.className = 'as-dock';
  dock.setAttribute('translate', 'no');

  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'as-pill';
  btn.title = 'Abrir Aut Super — Tabla dinámica y verificador de evidencias Grado C/D';
  btn.innerHTML =
    '<span class="as-pill-logo"><svg viewBox="0 0 128 128" aria-hidden="true">' +
    '<linearGradient id="as-gi" x1="38" y1="82" x2="89" y2="46" gradientUnits="userSpaceOnUse">' +
    '<stop offset="0" stop-color="#00E5FF"/><stop offset="1" stop-color="#10B981"/></linearGradient>' +
    '<rect x="2.5" y="2.5" width="123" height="123" rx="26" fill="#0B1930" stroke="#00C7D9" stroke-width="6"/>' +
    '<path d="M38.4 25v78M64 25v78M89.4 25v78" stroke="#E6F4FF" stroke-width="7" stroke-linecap="round"/>' +
    '<path d="M38.4 82 89.4 46" stroke="url(#as-gi)" stroke-width="7"/>' +
    '<circle cx="38.4" cy="82" r="8" fill="#00E5FF"/><circle cx="64" cy="64" r="8" fill="#08CFBF"/><circle cx="89.4" cy="46" r="8" fill="#10B981"/></svg></span>' +
    '<span>Aut Super</span>' +
    '<span class="as-pill-badge">Cierre C/D</span>';

  btn.addEventListener('click', () => {
    chrome.runtime.sendMessage({ type: 'OPEN_DASHBOARD' });
  });

  dock.append(btn);
  document.body.append(dock);
})();
