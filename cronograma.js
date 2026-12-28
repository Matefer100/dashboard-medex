// Sección "Cronograma de actividades": avance del plan anual del dispensario.
// Una tarea = una actividad programada en un mes (así cuenta también la hoja Indicadores del plan).
//   cerrada   → 1 en el plan (en pantalla: "Realizada")
//   reprogramada → R: pasó a otro mes, donde vuelve a contar; no baja el cumplimiento de su mes original
//   retrasada → 0 en un mes que ya terminó
//   pendiente → 0 en el mes en curso o en uno que aún no llega
const Cronograma = (() => {
  const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
  const EST = { retrasada: { n: 'Retrasada', pl: 'Retrasadas', c: '#EA6533' }, pendiente: { n: 'Pendiente', pl: 'Pendientes', c: '#C9CACC' }, cerrada: { n: 'Realizada', pl: 'Realizadas', c: '#4B4D4F' }, reprogramada: { n: 'Reprogramada', pl: 'Reprogramadas', c: '#F4B79B' } };
  const PASO = 40;
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const filtro = { estado: null, mes: '', proceso: '', ver: PASO };
  let abierto = false;

  // Los planes traen textos pegados a la barra: "LEGALES |RENOVACION" → "LEGALES | RENOVACION"
  const aire = s => String(s || '').replace(/\s*\|\s*/g, ' | ').trim();

  function hoy() {
    const p = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Guayaquil', year: 'numeric', month: 'numeric' }).formatToParts(new Date());
    const v = t => Number(p.find(x => x.type === t).value);
    return { anio: v('year'), mes: v('month') - 1 };
  }

  function calcular(cr, h = hoy()) {
    // Mes en curso contado desde enero del plan: negativo si aún no empieza, 12 o más si ya terminó
    const actual = (h.anio - cr.anio) * 12 + h.mes;
    const tareas = [];
    cr.tareas.forEach(t => t.m.forEach((v, i) => {
      if (v === null) return;
      tareas.push({ mes: i, estado: v === 1 ? 'cerrada' : v === 'R' ? 'reprogramada' : i < actual ? 'retrasada' : 'pendiente', p: aire(t.p) || 'Sin proceso', a: aire(t.a), d: aire(t.d), r: t.r });
    }));
    const cuenta = l => { const o = { total: l.length, cerrada: 0, retrasada: 0, pendiente: 0, reprogramada: 0 }; l.forEach(t => o[t.estado]++); const n = o.total - o.reprogramada; o.pct = n ? o.cerrada / n : null; return o };
    return { actual, tareas, cuenta, anual: cuenta(tareas), meses: MESES.map((_, i) => cuenta(tareas.filter(t => t.mes === i))), aLaFecha: cuenta(tareas.filter(t => t.mes <= actual)) };
  }

  const pct = v => v === null ? '—' : (v * 100).toLocaleString('es', { maximumFractionDigits: 1 }) + '%';
  const kpi = (t, v) => `<div class="kpi"><b>${esc(t)}</b><div><strong>${esc(v)}</strong></div></div>`;

  function estilos() {
    if (document.getElementById('cron-css')) return;
    const st = document.createElement('style'); st.id = 'cron-css';
    st.textContent = '.cr-res{background:#fff;border:1px solid #e2dfdc;border-radius:12px;overflow:hidden}.cr-res table{width:100%;border-collapse:collapse;font-size:15px;font-variant-numeric:tabular-nums}' +
      '.cr-res th,.cr-res td{padding:9px 16px;text-align:right;border-bottom:1px solid var(--line)}.cr-res th:first-child,.cr-res td:first-child{text-align:left}.cr-res thead th{font-size:13px;color:var(--mut)}.cr-res tbody th{font-weight:500}' +
      '.cr-res tfoot th,.cr-res tfoot td{font-weight:700;border-bottom:0;border-top:2px solid #c9c6c3}.cr-res .hoy{background:#FDF1EB}.cr-res .hoy th{font-weight:700}.cr-res .tarde{color:#B8461C;font-weight:700}.cr-res .cc{display:none}' +
      '.cr-det{margin-top:18px}.cr-det>summary{cursor:pointer;font-weight:600;color:#B8461C;background:#fff;border:1px solid #c9c6c3;border-radius:8px;padding:11px 16px;display:inline-block;list-style:none}.cr-det>summary::-webkit-details-marker{display:none}.cr-det>summary:focus-visible{outline:2px solid var(--acc);outline-offset:1px}' +
      '@media(max-width:820px){.cr-res table{font-size:14px}.cr-res th,.cr-res td{padding:9px 7px}.cr-res thead th{font-size:12px}.cr-res .cl{display:none}.cr-res .cc{display:inline}}' +
      '.cr-nota{color:var(--mut);font-size:14px;margin:10px 0 0}' +
      '.cr-fil{display:flex;flex-wrap:wrap;gap:16px 24px;margin:4px 0 20px}.cr-fil label{font-size:13px;font-weight:600;color:var(--mut);display:flex;flex-direction:column;gap:8px;max-width:100%}' +
      '.cr-fil select{font:inherit;font-size:15px;font-weight:400;color:var(--ink);background:#fff url("data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%2712%27 height=%278%27%3E%3Cpath d=%27M1 1l5 5 5-5%27 fill=%27none%27 stroke=%27%234B4D4F%27 stroke-width=%272%27/%3E%3C/svg%3E") no-repeat right 16px center;appearance:none;-webkit-appearance:none;text-overflow:ellipsis;border:1px solid #c9c6c3;border-radius:8px;padding:8px 44px 8px 16px;min-height:44px;max-width:440px}' +
      '.cr-fil select:focus-visible,.cr-mas:focus-visible{outline:2px solid var(--acc);outline-offset:1px}' +
      '.cr-tab{background:#fff;border:1px solid #e2dfdc;border-radius:12px;overflow-x:auto}.cr-tab table{width:100%;border-collapse:collapse;font-size:14px}' +
      '.cr-tab th{text-align:left;font-size:13px;color:var(--mut);padding:10px 14px;border-bottom:1px solid var(--line);white-space:nowrap}' +
      '.cr-tab td{padding:10px 14px;border-bottom:1px solid var(--line);vertical-align:top}.cr-tab tr:last-child td{border-bottom:0}.cr-tab td small{display:block;color:var(--mut);font-size:13px}' +
      '.cr-est{display:inline-flex;align-items:center;gap:7px;white-space:nowrap}.cr-est i{width:10px;height:10px;border-radius:50%}' +
      '.cr-mas{margin-top:12px;font:inherit;font-weight:600;color:#B8461C;background:#fff;border:1px solid #c9c6c3;border-radius:8px;padding:8px 16px;min-height:44px;cursor:pointer}' +
      '@media(max-width:820px){.cr-tab thead{display:none}.cr-tab tr{display:block;padding:10px 14px;border-bottom:1px solid var(--line)}.cr-tab tr:last-child{border-bottom:0}.cr-tab td{display:block;border:0;padding:2px 0}.cr-fil label,.cr-fil select{width:100%;max-width:none}}';
    document.head.appendChild(st);
  }

  // cr: lo que manda el servicio (undefined = el servicio aún no lo envía)
  function render(cr, body, charts) {
    estilos();
    if (!cr || !cr.tareas || !cr.tareas.length) {
      body.innerHTML = '<div class="msg">' + (cr && (cr.error || cr.tareas)
        ? 'No pudimos leer el cronograma. Revisa que el archivo tenga una columna por mes, con 0 para pendiente, 1 para realizada y R para reprogramada.'
        : 'Este dispensario todavía no tiene cronograma. Aparecerá aquí cuando su plan anual esté en la carpeta.') + '</div>';
      return;
    }
    const k = calcular(cr), A = k.anual, enCurso = k.actual >= 0 && k.actual < 12;
    if (filtro.estado === null) filtro.estado = A.retrasada ? 'retrasada' : '';
    const procesos = [...new Set(k.tareas.map(t => t.p))];
    if (filtro.proceso && !procesos.includes(filtro.proceso)) filtro.proceso = '';
    const op = (v, t, s) => `<option value="${esc(v)}"${v === s ? ' selected' : ''}>${esc(t)}</option>`;
    const sinIniciar = k.actual < 0;
    const fila = (t, m, c) => `<tr${c ? ` class="${c}"` : ''}><th scope="row">${t}</th><td>${m.total}</td><td>${m.cerrada}</td><td${m.retrasada ? ' class="tarde"' : ''}>${m.pendiente + m.retrasada}</td><td>${m.reprogramada}</td><td>${pct(m.pct)}</td></tr>`;
    const col = (l, c) => `<th scope="col"><span class="cl">${l}</span><span class="cc" aria-label="${l}">${c}</span></th>`;
    body.innerHTML = `<div class="band">Avance del plan ${cr.anio}</div><div class="kpis">` +
      kpi('Programadas', A.total) + kpi('Realizadas', A.cerrada) + kpi('Pendientes', A.pendiente + A.retrasada) + kpi('Reprogramadas', A.reprogramada) +
      kpi('Cumplimiento anual', pct(A.pct)) + '</div>' +
      '<div class="band">Resumen por mes</div><div class="cr-res"><table><thead><tr>' + col('Mes', 'Mes') + col('Programadas', 'Prog.') + col('Realizadas', 'Real.') + col('Pendientes', 'Pend.') + col('Reprogramadas', 'Repr.') + col('Cumplimiento', 'Cumpl.') +
      '</tr></thead><tbody>' + k.meses.map((m, i) => fila(MESES[i], m, i === k.actual ? 'hoy' : '')).join('') + '</tbody><tfoot>' + fila('Total', { ...A, pendiente: A.pendiente + A.retrasada, retrasada: 0 }, '') + '</tfoot></table></div>' +
      `<p class="cr-nota">${sinIniciar ? `El plan empieza en enero de ${cr.anio}, por eso todavía no hay tareas retrasadas. ` : ''}${A.retrasada ? `Las pendientes en naranja son de meses que ya terminaron: ${A.retrasada} en total están retrasadas. ` : ''}Una tarea reprogramada vuelve a contar en su mes nuevo y no baja el cumplimiento del mes original.</p>` +
      `<details class="cr-det"${abierto ? ' open' : ''}><summary>Ver gráficos y lista de tareas</summary>` +
      '<div class="band">Cumplimiento por mes</div><div class="charts">' +
      '<div class="chart"><h3>Cumplimiento mensual (%)</h3><div class="c" id="cr-1"></div></div>' +
      '<div class="chart"><h3>Tareas por mes</h3><div class="c" id="cr-2"></div></div></div>' +
      `<div class="charts"><div class="chart" style="grid-column:1/-1;height:${Math.max(260, 110 + procesos.length * 38)}px"><h3>Tareas por proceso</h3><div class="c" id="cr-3"></div></div></div>` +
      '<div class="band">Detalle de tareas</div><div class="cr-fil">' +
      `<label>Estado<select id="cr-e">${op('', 'Todas', filtro.estado)}${Object.entries(EST).map(([v, e]) => op(v, e.pl, filtro.estado)).join('')}</select></label>` +
      `<label>Mes<select id="cr-m">${op('', 'Todo el año', filtro.mes)}${MESES.map((m, i) => op(String(i), m, filtro.mes)).join('')}</select></label>` +
      `<label>Proceso<select id="cr-p">${op('', 'Todos', filtro.proceso)}${procesos.map(p => op(p, p, filtro.proceso)).join('')}</select></label></div><div id="cr-lista"></div></details>`;
    const det = body.querySelector('.cr-det');
    det.ontoggle = () => { abierto = det.open; if (det.open) dibujar() };
    let hecho = false;
    const dibujar = () => {
    if (hecho) return; hecho = true;


    const F = { family: 'Figtree' }, largo = innerWidth < 600 ? 18 : 34, corto = s => s.length > largo ? s.slice(0, largo - 1) + '…' : s;
    const chart = (id, cfg) => { const cv = document.createElement('canvas'); document.getElementById(id).appendChild(cv); charts.push(new Chart(cv, cfg)) };
    const series = de => ['cerrada', 'retrasada', 'pendiente', 'reprogramada'].map(e => ({ label: EST[e].pl, data: de.map(x => x[e]), backgroundColor: EST[e].c }));
    const ley = { position: 'bottom', labels: { boxWidth: 12, font: F } };
    const cat = { stacked: true, grid: { display: false }, ticks: { font: F, autoSkip: false } }, val = { stacked: true, beginAtZero: true, grid: { color: '#eceeed' }, ticks: { font: F, precision: 0 } };
    const cortos = MESES.map(m => m.slice(0, 3));
    chart('cr-1', { type: 'bar', data: { labels: cortos, datasets: [{ label: 'Cumplimiento', data: k.meses.map(m => m.pct), backgroundColor: '#EA6533', borderRadius: 4 }] },
      options: { maintainAspectRatio: false, plugins: { legend: { display: false }, tooltip: { callbacks: { title: x => MESES[x[0].dataIndex], label: x => { const m = k.meses[x.dataIndex]; return `${pct(m.pct)} · ${m.cerrada} de ${m.total - m.reprogramada} realizadas` } } } },
        scales: { x: cat, y: { min: 0, max: 1, grid: { color: '#eceeed' }, ticks: { font: F, callback: v => Math.round(v * 100) + '%' } } } } });
    chart('cr-2', { type: 'bar', data: { labels: cortos, datasets: series(k.meses) }, options: { maintainAspectRatio: false, plugins: { legend: ley, tooltip: { callbacks: { title: x => MESES[x[0].dataIndex] } } }, scales: { x: cat, y: val } } });
    chart('cr-3', { type: 'bar', data: { labels: procesos.map(corto), datasets: series(procesos.map(p => k.cuenta(k.tareas.filter(t => t.p === p)))) },
      options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { legend: ley, tooltip: { callbacks: { title: x => procesos[x[0].dataIndex] } } }, scales: { x: val, y: cat } } });

    const lista = () => {
      const l = k.tareas.filter(t => (!filtro.estado || t.estado === filtro.estado) && (filtro.mes === '' || t.mes === +filtro.mes) && (!filtro.proceso || t.p === filtro.proceso)).sort((a, b) => a.mes - b.mes);
      const caja = document.getElementById('cr-lista');
      if (!l.length) { caja.innerHTML = '<p class="cr-nota">No hay tareas con estos filtros.</p>'; return }
      caja.innerHTML = '<div class="cr-tab"><table><thead><tr><th>Mes</th><th>Actividad</th><th>Proceso</th><th>Responsable</th><th>Estado</th></tr></thead><tbody>' +
        l.slice(0, filtro.ver).map(t => { const igual = !t.a || t.a.toLowerCase() === t.p.toLowerCase(), tit = igual && t.d ? t.d : t.a, sub = igual ? '' : t.d;
          return `<tr><td>${MESES[t.mes]}</td><td>${esc(tit)}${sub ? `<small>${esc(sub)}</small>` : ''}</td><td>${esc(t.p)}</td><td>${esc(t.r)}</td><td><span class="cr-est"><i style="background:${EST[t.estado].c}"></i>${EST[t.estado].n}</span></td></tr>` }).join('') +
        `</tbody></table></div><p class="cr-nota">${Math.min(filtro.ver, l.length)} de ${l.length} tareas</p>` + (l.length > filtro.ver ? '<button type="button" class="cr-mas">Ver más</button>' : '');
      const b = caja.querySelector('.cr-mas'); if (b) b.onclick = () => { filtro.ver += PASO; lista() };
    };
    [['cr-e', 'estado'], ['cr-m', 'mes'], ['cr-p', 'proceso']].forEach(([id, c]) => { document.getElementById(id).onchange = e => { filtro[c] = e.target.value; filtro.ver = PASO; lista() } });
    lista();
    };
    if (abierto) dibujar();
  }
  return { render, calcular };
})();
