// Acceso con clave por dispensario.
// Se activa solo si google-config.js define SERVICIO_URL; si no, la página sigue leyendo las hojas
// compartidas como antes (modo abierto). La clave se pide una vez y se recuerda en este equipo
// (o solo en esta pestaña, si la persona desmarca "Recordar").
const Acceso = (() => {
  const on = typeof SERVICIO_URL !== 'undefined' && !!SERVICIO_URL;
  const K = a => 'mx_clave_' + a;
  const leer = a => localStorage.getItem(K(a)) || sessionStorage.getItem(K(a)) || '';
  const olvidar = a => { localStorage.removeItem(K(a)); sessionStorage.removeItem(K(a)) };
  let capa = null;

  function crearCapa() {
    capa = document.createElement('div');
    capa.id = 'acceso';
    capa.setAttribute('role', 'dialog');
    capa.setAttribute('aria-modal', 'true');
    capa.setAttribute('aria-labelledby', 'acceso-t');
    capa.innerHTML = '<form class="acc-caja" novalidate><img src="logo-medexpert.png" alt="Logo MedExpert">' +
      '<h2 id="acceso-t">Dashboard MedExpert</h2><small id="acceso-s" hidden>de MedExpert</small><p id="acceso-m"></p>' +
      '<label for="acceso-c">Clave de acceso</label>' +
      '<input id="acceso-c" type="password" autocomplete="current-password" required>' +
      '<p id="acceso-e" role="alert"></p>' +
      '<label class="acc-rec"><input id="acceso-r" type="checkbox" checked> Recordar en este equipo</label>' +
      '<button type="submit">Entrar</button></form>';
    const st = document.createElement('style');
    st.textContent = '#acceso{position:fixed;inset:0;z-index:50;background:#3a3b3d;display:grid;place-items:center;padding:24px}' +
      '#acceso[hidden]{display:none}' +
      '.acc-caja{background:#fff;border-radius:16px;box-shadow:inset 0 6px 0 #EA6533;padding:36px 28px 28px;max-width:400px;width:100%;text-align:center;font:16px/1.5 Figtree,system-ui,sans-serif;color:#2b2c2e;display:flex;flex-direction:column;gap:8px}' +
      '.acc-caja img{width:72px;height:72px;align-self:center}.acc-caja h2{margin:4px 0 0;font-size:24px;font-weight:800}#acceso-s{margin:-6px 0 10px;color:#EA6533;font-weight:700;font-size:14px;letter-spacing:.3px}#acceso-s[hidden],#acceso-m[hidden]{display:none}' +
      '#acceso-m{margin:0 0 12px;color:#66686b}.acc-caja>label{text-align:left;font-weight:600;font-size:14px}' +
      '#acceso-c{font:inherit;padding:10px 14px;border:1px solid #c9c6c3;border-radius:8px;min-height:44px}' +
      '#acceso-c:focus{outline:2px solid #EA6533;outline-offset:1px}' +
      '#acceso-e{margin:0;min-height:1.5em;color:#B8461C;font-size:14px;text-align:left}' +
      '.acc-rec{display:flex;align-items:center;gap:8px;font-size:14px;color:#66686b;text-align:left}' +
      '.acc-rec input{width:18px;height:18px;accent-color:#EA6533}' +
      '.acc-caja button{margin-top:8px;font:inherit;font-weight:700;color:#fff;background:#EA6533;border:0;border-radius:8px;min-height:44px;cursor:pointer}' +
      '.acc-caja button:hover{background:#B8461C}.acc-caja button:disabled{opacity:.6;cursor:wait}';
    document.head.appendChild(st);
    document.body.appendChild(capa);
  }

  // Muestra el formulario y resuelve con la clave escrita
  function pedirClave(texto, error, titulo) {
    if (!capa) crearCapa();
    capa.hidden = false;
    capa.querySelector('#acceso-t').textContent = titulo ? 'Dashboard ' + titulo : 'Dashboard MedExpert';
    capa.querySelector('#acceso-s').hidden = !titulo;
    const m = capa.querySelector('#acceso-m'); m.textContent = texto || ''; m.hidden = !texto;
    capa.querySelector('#acceso-e').textContent = error || '';
    const form = capa.querySelector('form'), inp = capa.querySelector('#acceso-c'), btn = capa.querySelector('button');
    btn.disabled = false; inp.value = ''; inp.focus();
    return new Promise(res => {
      form.onsubmit = ev => {
        ev.preventDefault();
        const clave = inp.value.trim();
        if (!clave) { capa.querySelector('#acceso-e').textContent = 'Escribe la clave.'; return }
        btn.disabled = true;
        res({ clave, recordar: capa.querySelector('#acceso-r').checked });
      };
    });
  }

  async function llamar(datos) {
    const r = await fetch(SERVICIO_URL, { method: 'POST', body: JSON.stringify(datos) });
    if (!r.ok) throw new Error('Servicio de datos: HTTP ' + r.status);
    return r.json();
  }

  // ambito: id del dispensario, o '_lista' para la lista completa (clave maestra)
  // titulo: nombre del cliente para el encabezado (opcional)
  async function pedir(datos, ambito, texto, titulo) {
    let clave = leer(ambito), error = '';
    for (;;) {
      if (!clave) {
        const r = await pedirClave(texto, error, titulo);
        clave = r.clave;
        olvidar(ambito);
        (r.recordar ? localStorage : sessionStorage).setItem(K(ambito), clave);
      }
      const j = await llamar(Object.assign({}, datos, { clave }));
      if (!j.error) { if (capa) capa.hidden = true; return j }
      olvidar(ambito); clave = '';
      if (j.error === 'clave') error = 'Clave incorrecta.' + (j.quedan ? ' Te quedan ' + j.quedan + (j.quedan === 1 ? ' intento' : ' intentos') + ' antes de un bloqueo.' : '');
      else if (j.error === 'bloqueado') error = 'Acceso bloqueado por demasiados intentos. Vuelve a intentar en ' + tiempo(j.minutos) + '.';
      else throw j;
    }
  }

  function tiempo(m) {
    m = Math.max(1, Number(m) || 1);
    if (m < 60) return m + (m === 1 ? ' minuto' : ' minutos');
    const h = Math.round(m / 60);
    return h + (h === 1 ? ' hora' : ' horas');
  }

  function salir(ambito) { olvidar(ambito); location.reload() }

  // true si el dispensario existe (no pide clave)
  async function existe(id) {
    try { return (await llamar({ accion: 'existe', cliente: id })).existe !== false } catch (e) { return true }
  }
  return { on, pedir, salir, existe, leida: a => !!leer(a) };
})();
