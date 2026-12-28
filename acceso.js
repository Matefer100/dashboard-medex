// Acceso seguro a los dashboards: inicio de sesión con Google + servicio de datos (Apps Script).
// Se activa solo si google-config.js define SERVICIO_URL y GOOGLE_CLIENT_ID; si no, la página
// sigue leyendo las hojas como antes (modo abierto).
const Acceso = (() => {
  const on = typeof SERVICIO_URL !== 'undefined' && !!SERVICIO_URL && typeof GOOGLE_CLIENT_ID !== 'undefined' && !!GOOGLE_CLIENT_ID;
  const K = 'mx_acceso';
  let ses = null;
  try { ses = JSON.parse(sessionStorage.getItem(K) || 'null') } catch (e) {}
  let pend = null, capa = null;

  const valida = () => ses && ses.token && Date.now() < ses.exp - 60000;
  const correo = () => (ses && ses.correo) || '';

  function guardar(token) {
    const b = token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
    const p = JSON.parse(decodeURIComponent(escape(atob(b))));
    ses = { token, exp: p.exp * 1000, correo: p.email || '' };
    sessionStorage.setItem(K, JSON.stringify(ses));
  }
  function olvidar() { ses = null; sessionStorage.removeItem(K) }

  function cargarGIS() {
    return new Promise((ok, ko) => {
      if (window.google && google.accounts && google.accounts.id) return ok();
      const s = document.createElement('script');
      s.src = 'https://accounts.google.com/gsi/client';
      s.async = true; s.onload = ok; s.onerror = () => ko(new Error('No se pudo cargar el inicio de sesión de Google'));
      document.head.appendChild(s);
    });
  }

  // Pantalla de inicio de sesión (tapa la página hasta que la persona entra)
  function mostrar(texto, conBoton) {
    if (!capa) {
      capa = document.createElement('div');
      capa.id = 'acceso';
      capa.setAttribute('role', 'dialog');
      capa.setAttribute('aria-modal', 'true');
      capa.setAttribute('aria-labelledby', 'acceso-t');
      capa.innerHTML = '<div class="acc-caja"><img src="logo-medexpert.png" alt="Logo MedExpert">' +
        '<h2 id="acceso-t">Dashboard MedExpert</h2><p id="acceso-m"></p><div id="acceso-b"></div>' +
        '<button type="button" id="acceso-otra" hidden>Usar otra cuenta</button></div>';
      const st = document.createElement('style');
      st.textContent = '#acceso{position:fixed;inset:0;z-index:50;background:#3a3b3d;display:grid;place-items:center;padding:24px}' +
        '.acc-caja{background:#fff;border-radius:16px;box-shadow:inset 0 6px 0 #EA6533;padding:36px 28px 32px;max-width:420px;width:100%;text-align:center;font:16px/1.5 Figtree,system-ui,sans-serif;color:#2b2c2e}' +
        '.acc-caja img{width:72px;height:72px}.acc-caja h2{margin:8px 0 4px;font-size:24px;font-weight:800}' +
        '.acc-caja p{margin:0 0 20px;color:#66686b}#acceso-b{display:flex;justify-content:center;min-height:44px}' +
        '#acceso-otra{margin-top:16px;font:inherit;font-weight:600;color:#EA6533;background:none;border:1px solid #e6e3e1;border-radius:8px;padding:8px 16px;min-height:44px;cursor:pointer}' +
        '#acceso[hidden],#acceso-b[hidden],#acceso-otra[hidden]{display:none}';
      document.head.appendChild(st);
      document.body.appendChild(capa);
      capa.querySelector('#acceso-otra').addEventListener('click', salir);
    }
    capa.hidden = false;
    capa.querySelector('#acceso-m').textContent = texto;
    capa.querySelector('#acceso-b').hidden = !conBoton;
    capa.querySelector('#acceso-otra').hidden = conBoton;
  }
  function ocultar() { if (capa) capa.hidden = true }

  async function entrar() {
    if (valida()) return ses.token;
    if (pend) return pend;
    pend = (async () => {
      mostrar('Inicia sesión con tu cuenta de Google para ver los datos.', true);
      await cargarGIS();
      return new Promise(res => {
        google.accounts.id.initialize({
          client_id: GOOGLE_CLIENT_ID,
          auto_select: true,
          use_fedcm_for_prompt: true,
          callback: r => { guardar(r.credential); ocultar(); res(ses.token) },
        });
        google.accounts.id.renderButton(capa.querySelector('#acceso-b'),
          { theme: 'filled_blue', size: 'large', text: 'signin_with', shape: 'pill', locale: 'es' });
        google.accounts.id.prompt();
      });
    })();
    try { return await pend } finally { pend = null }
  }

  // Pide algo al servicio de datos. Si la sesión venció, vuelve a pedir inicio de sesión una vez.
  async function pedir(datos, reintento) {
    const token = await entrar();
    const r = await fetch(SERVICIO_URL, { method: 'POST', body: JSON.stringify(Object.assign({}, datos, { token })) });
    if (!r.ok) throw new Error('Servicio de datos: HTTP ' + r.status);
    const j = await r.json();
    if (j.error === 'sesion' && !reintento) { olvidar(); return pedir(datos, true) }
    if (j.error) throw j;
    return j;
  }

  function sinPermiso(c) {
    mostrar('La cuenta ' + (c || correo()) + ' no tiene acceso a este dashboard. Pide acceso a MedExpert o entra con otra cuenta.', false);
  }

  function salir() {
    olvidar();
    try { google.accounts.id.disableAutoSelect() } catch (e) {}
    location.reload();
  }

  return { on, pedir, entrar, sinPermiso, salir, correo };
})();
