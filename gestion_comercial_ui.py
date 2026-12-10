"""Vista Gestión comercial del dashboard unificado."""

from __future__ import annotations

from chart_tools import panel_chart

PUERTO_GESTION = 8766
SHAREPOINT_GESTIONES = (
    "https://adldiagnosticcl-my.sharepoint.com/:x:/g/personal/"
    "jpaillaguala_adldiagnostic_cl/cQpdM0Bm2hT0SoBe6D3B_9FdEgUDQM83u4jSmw_SCigye3_z2A"
)

CSS_GESTION = r"""
table.pivot td.g-cell { cursor: pointer; }
table.pivot td.g-cell:hover { background: #FFF4EC; }
table.pivot td.g-cell.sel, table.pivot td.g-cli.sel { background: #FFE4D0; box-shadow: inset 0 0 0 2px #F37021; }
table.pivot td.g-cli { cursor: pointer; font-weight: 700; }
table.pivot th.r-aldia { color: #1B7A52; }
table.pivot th.r-d30 { color: #1D4E89; }
table.pivot th.r-d60 { color: #8A6D1D; }
table.pivot th.r-d90 { color: #9A3412; }
table.pivot th.r-dmas { color: #9B1C1C; }
.g-sub { display: block; font-size: .68rem; color: var(--muted); font-weight: 600; }
#vista-gestion .g-tabla-wrap { overflow-x: auto; overflow-y: auto; max-height: 70vh; }
#tabla-gestion { width: 100%; table-layout: fixed; }
#tabla-gestion.pivot th, #tabla-gestion.pivot td { white-space: normal; min-width: 0; padding: 8px 4px; }
#tabla-gestion.pivot th:first-child, #tabla-gestion.pivot td.g-cli { width: 20%; }
#tabla-gestion.pivot th.num, #tabla-gestion.pivot td.num { width: 11.4%; min-width: 0; }
.g-ids { display: flex; flex-wrap: wrap; gap: 6px; margin: 8px 0; }
.g-id { font-family: ui-monospace, Consolas, monospace; font-size: .78rem; background: #EAF0F6; color: var(--adl-navy); border-radius: 8px; padding: 3px 7px; }
.g-actions { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 10px; }
.g-msg { min-height: 1.2em; font-size: .82rem; margin: 8px 0 0; font-weight: 600; }
.g-msg.ok { color: #1B7A52; }
.g-msg.err { color: #9B1C1C; }
.g-modal[hidden] { display: none !important; }
.g-modal { position: fixed; inset: 0; z-index: 90; background: rgba(15,42,64,.45); display: flex; align-items: center; justify-content: center; padding: 18px; }
#modal-gestion { z-index: 100; }
.g-card { width: min(680px, 100%); max-height: min(92vh, 860px); overflow: auto; background: #fff; border-radius: 18px; padding: 18px 18px 16px; box-shadow: 0 24px 60px rgba(0,42,74,.28); }
.g-card-sel { width: min(980px, 100%); }
.g-card h2 { margin: 0 0 4px; }
.g-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
@media (max-width: 700px) { .g-grid { grid-template-columns: 1fr; } }
.g-field { display: flex; flex-direction: column; gap: 6px; font-size: .72rem; font-weight: 700; color: var(--muted); text-transform: uppercase; letter-spacing: .03em; }
.g-field.full { grid-column: 1 / -1; }
.g-field input, .g-field select, .g-field textarea { text-transform: none; letter-spacing: 0; font-weight: 500; font-size: .92rem; color: var(--ink); border: 1px solid var(--line); border-radius: 12px; padding: 10px 12px; font-family: inherit; background: #fff; }
.g-field textarea { min-height: 72px; resize: vertical; }
.g-field input[readonly] { background: #F4F8FB; }
.g-radios { display: flex; flex-wrap: wrap; gap: 8px; }
.g-radios label { display: flex; align-items: center; gap: 6px; text-transform: none; letter-spacing: 0; font-weight: 650; font-size: .84rem; color: var(--ink); background: #F4F8FB; border-radius: 999px; padding: 7px 12px; cursor: pointer; }
.g-caras { display: flex; flex-wrap: wrap; gap: 8px; }
.g-cara {
  position: relative; display: flex; flex-direction: column; align-items: center; gap: 2px;
  min-width: 76px; padding: 8px 8px 7px; border-radius: 16px;
  border: 1px solid var(--line); background: #fff; cursor: pointer;
  text-transform: none; letter-spacing: 0; font-weight: 700; font-size: .72rem; color: var(--adl-navy);
}
.g-cara input { position: absolute; opacity: 0; width: 1px; height: 1px; }
.g-cara .g-emoji { font-size: 1.85rem; line-height: 1; }
.g-cara:hover { border-color: var(--adl-orange); transform: translateY(-1px); }
.g-cara:has(input:checked) { border-color: var(--adl-orange); background: #FFF4EC; box-shadow: 0 0 0 2px rgba(243,112,33,.28); }
#g-compromiso-fecha[hidden] { display: none !important; }
.g-card .g-actions { justify-content: flex-end; }
"""


def html_seccion_gestion(activa: bool = False) -> str:
    ciclo = panel_chart(
        "Días promedio pre-factura → listo para facturar",
        "Solo lo que sigue en Falta OC/HES. Días desde la prefactura hasta hoy. No usa el histórico ya facturado.",
        "chartCicloGest",
        "tall",
    )
    cats = panel_chart(
        "Categoría de clientes",
        "Según ese promedio de espera. Rápido ≤30 · Normal 31–60 · Lento 61–90 · Crítico >90.",
        "chartCatGest",
        "sm",
    )
    return f"""
  <section id="vista-gestion" class="section{' active' if activa else ''}">
    <p class="hint-multi" style="margin:0 0 10px">Ciclo de clientes <strong>solo con Falta OC/HES</strong>. El promedio mide cuánto llevan sin pasar a <strong>Listo para facturar</strong> (prefactura → hoy). Respeta tipo, cliente, programa y fuente. No usa el filtro de año, mes ni estado, para no esconder pendientes viejos.</p>
    <p class="hint-multi" id="gest-promedio" style="margin:0 0 10px">Cargando los pendientes…</p>
    <div class="grid">
      {ciclo}
      {cats}
    </div>
    <div id="cat-resumen-gest" style="display:flex;flex-wrap:wrap;gap:8px;margin:8px 0 0"></div>
    <div class="panel" style="margin-top:12px">
      <h2>Ranking de ciclo</h2>
      <p class="desc" style="margin:0 0 8px">Solo Falta OC/HES con fecha de prefactura · ordenado por días de espera</p>
      <div class="scroll">
        <table>
          <thead><tr>
            <th>Cliente</th><th class="num">Docs</th><th class="num">Prom. días</th>
            <th class="num">Mediana</th><th class="num">P75</th><th>Categoría</th><th class="num">Monto</th>
          </tr></thead>
          <tbody id="tbl-ciclo-gest"></tbody>
        </table>
      </div>
    </div>
    <div class="panel" style="margin-top:12px">
      <div class="panel-head">
        <div class="titles">
          <h2>Cliente × rango de días</h2>
          <p class="desc">Misma idea que Cliente × Mes, con la antigüedad del pendiente. Al día = prefactura del mes en curso. &lt;30 = menos de 30 días de un mes anterior. &lt;60 = 30 a 59. &lt;90 = 60 a 89. ≥90 = 90 o más. Clic en una celda para abrir los ID.</p>
        </div>
        <div class="panel-tools">
          <button type="button" data-copy="gestionRango">Copiar</button>
          <button type="button" data-copy-image="tabla-gestion">Copiar imagen</button>
        </div>
      </div>
      <div class="g-tabla-wrap">
        <table id="tabla-gestion" class="pivot">
          <colgroup>
            <col class="c-cli" />
            <col span="7" class="c-num" />
          </colgroup>
          <thead id="gest-thead"></thead>
          <tbody id="gest-tbody"></tbody>
          <tfoot id="gest-tfoot"></tfoot>
        </table>
      </div>
    </div>
  </section>
"""


def html_modal_gestion() -> str:
    return f"""
  <div id="modal-seleccion" class="g-modal" hidden>
    <div class="g-card g-card-sel">
      <h2>IDs de facturación</h2>
      <p class="desc" id="gestion-resumen">Selecciona una celda para ver los ID del cliente.</p>
      <div class="g-ids" id="gestion-ids"></div>
      <div class="scroll" style="max-height:360px">
        <table>
          <thead><tr><th>ID</th><th>Fecha</th><th class="num">Días</th><th class="num">Monto</th></tr></thead>
          <tbody id="gestion-detalle"></tbody>
        </table>
      </div>
      <div class="g-actions">
        <button type="button" class="btn ghost" id="btn-gestion-copiar">Copiar IDs</button>
        <button type="button" class="btn ghost" id="btn-gestion-limpiar">Limpiar</button>
        <button type="button" class="btn ghost" id="btn-seleccion-cerrar">Cerrar</button>
        <button type="button" class="btn primary" id="btn-gestion-abrir" disabled>Añadir gestión</button>
      </div>
      <p class="g-msg" id="gestion-ultimo"></p>
      <p class="desc" style="margin-top:10px">El formulario guarda empresa, IDs y la gestión en el <a href="{SHAREPOINT_GESTIONES}" target="_blank" rel="noopener">Excel de SharePoint</a>. <span id="gestion-destino"></span></p>
    </div>
  </div>
  <div id="modal-gestion" class="g-modal" hidden>
    <form class="g-card" id="form-gestion">
      <h2>Añadir gestión</h2>
      <p class="desc">Queda una fila con la empresa, los ID seleccionados y este contacto.</p>
      <div class="g-grid">
        <label class="g-field full">Empresa
          <input id="g-empresa" name="empresa" readonly />
        </label>
        <label class="g-field full">IDs de facturación
          <textarea id="g-ids" name="ids" readonly rows="3"></textarea>
        </label>
        <div class="g-field full">Medio de contacto
          <div class="g-radios">
            <label><input type="radio" name="g-medio" value="Correo" required /> Correo</label>
            <label><input type="radio" name="g-medio" value="WhatsApp" /> WhatsApp</label>
            <label><input type="radio" name="g-medio" value="Llamada" /> Llamada</label>
          </div>
        </div>
        <label class="g-field full">Persona con quien tomó contacto
          <input id="g-persona" name="persona" required maxlength="200" placeholder="Grupo de veterinarios o nombre de la persona" />
        </label>
        <div class="g-field">Recibiste respuesta
          <div class="g-radios">
            <label><input type="radio" name="g-respuesta" value="Sí" required /> Sí</label>
            <label><input type="radio" name="g-respuesta" value="No" /> No</label>
          </div>
        </div>
        <div class="g-field full">Ánimo del cliente
          <div class="g-caras">
            <label class="g-cara"><input type="radio" name="g-animo" value="Feliz" required /><span class="g-emoji">😄</span>Feliz</label>
            <label class="g-cara"><input type="radio" name="g-animo" value="Tranquilo" /><span class="g-emoji">😌</span>Tranquilo</label>
            <label class="g-cara"><input type="radio" name="g-animo" value="Neutro" /><span class="g-emoji">😐</span>Neutro</label>
            <label class="g-cara"><input type="radio" name="g-animo" value="Preocupado" /><span class="g-emoji">😟</span>Preocupado</label>
            <label class="g-cara"><input type="radio" name="g-animo" value="Enojado" /><span class="g-emoji">😠</span>Enojado</label>
            <label class="g-cara"><input type="radio" name="g-animo" value="Otro" /><span class="g-emoji">🤔</span>Otro</label>
          </div>
        </div>
        <div class="g-field full">Fecha de compromiso
          <div class="g-radios">
            <label><input type="radio" name="g-compromiso" value="La próxima semana" required /> La próxima semana</label>
            <label><input type="radio" name="g-compromiso" value="Durante la semana" /> Durante la semana</label>
            <label><input type="radio" name="g-compromiso" value="No hubo" /> No hubo</label>
            <label><input type="radio" name="g-compromiso" value="Fecha" /> Elegir fecha</label>
          </div>
          <input type="date" id="g-compromiso-fecha" hidden />
        </div>
        <label class="g-field full">Otra observación (opcional)
          <textarea id="g-obs" name="observacion" maxlength="2000" placeholder="Opcional"></textarea>
        </label>
      </div>
      <p class="g-msg" id="g-msg"></p>
      <div class="g-actions">
        <button type="button" class="btn ghost" id="btn-gestion-cerrar">Cancelar</button>
        <button type="submit" class="btn primary" id="g-submit">Guardar gestión</button>
      </div>
    </form>
  </div>
"""


JS_GESTION = r"""
const RANGOS_GESTION = [
  { id: 'aldia', label: 'Al día', cls: 'r-aldia' },
  { id: 'd30', label: '<30', cls: 'r-d30' },
  { id: 'd60', label: '<60', cls: 'r-d60' },
  { id: 'd90', label: '<90', cls: 'r-d90' },
  { id: 'dmas', label: '≥90', cls: 'r-dmas' },
  { id: 'sinf', label: 'Sin fecha', cls: '' },
];
let gestionSel = new Set();
let gestionCache = [];

function escGest(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c]));
}
function fechaHoyGestion() {
  const g = String(RAW.generado || '').slice(0, 10);
  const d = g ? new Date(g + 'T12:00:00') : new Date();
  return Number.isNaN(d.getTime()) ? new Date() : d;
}
function rowsGestion() {
  return applyFilters(RAW.ventas, { skipPeriodo: true, skipEstado: true })
    .filter(r => r.estado_venta === 'pendiente_facturar');
}
function idFactura(r) {
  const v = r.id_caso;
  if (v == null || v === '') return '';
  const n = Number(v);
  if (Number.isFinite(n) && /^\d+(\.0+)?$/.test(String(v).trim())) return String(Math.trunc(n));
  return String(v).trim();
}
function diasDesdePrefactura(r, hoy) {
  if (!r.fecha_venta) return null;
  const f = new Date(String(r.fecha_venta).slice(0, 10) + 'T12:00:00');
  if (Number.isNaN(f.getTime())) return null;
  return Math.round((hoy - f) / 86400000);
}
function rangoDe(r, dias, hoy) {
  if (dias == null) return 'sinf';
  if (dias >= 90) return 'dmas';
  if (dias >= 60) return 'd90';
  if (dias >= 30) return 'd60';
  const mesActual = hoy.getFullYear() + '-' + String(hoy.getMonth() + 1).padStart(2, '0');
  if (dias < 0 || String(r.periodo || '') === mesActual) return 'aldia';
  return 'd30';
}
function labelRango(id) {
  const hit = RANGOS_GESTION.find(x => x.id === id);
  return hit ? hit.label : id;
}
function claveGest(cli, rango) { return cli + '\t' + rango; }

function renderGestion() {
  const hoy = fechaHoyGestion();
  const rows = rowsGestion();
  const porCli = new Map();
  rows.forEach(r => {
    const key = r.cliente_corto || '(sin empresa)';
    if (!porCli.has(key)) porCli.set(key, { key, dias: [], total: 0, docs: 0, byRango: {} });
    const o = porCli.get(key);
    const monto = Number(r.monto) || 0;
    const dias = diasDesdePrefactura(r, hoy);
    const rg = rangoDe(r, dias, hoy);
    o.total += monto;
    o.docs += 1;
    if (!o.byRango[rg]) o.byRango[rg] = { monto: 0, docs: 0, rows: [] };
    o.byRango[rg].monto += monto;
    o.byRango[rg].docs += 1;
    o.byRango[rg].rows.push({ ...r, _dias: dias, _rango: rg, _id: idFactura(r) });
    if (dias != null && dias >= 0) o.dias.push(dias);
  });
  gestionCache = [...porCli.values()];
  const validas = new Set();
  gestionCache.forEach(o => {
    Object.keys(o.byRango).forEach(rg => validas.add(claveGest(o.key, rg)));
  });
  [...gestionSel].forEach(k => { if (!validas.has(k)) gestionSel.delete(k); });

  const conDias = rows.map(r => diasDesdePrefactura(r, hoy)).filter(d => d != null && d >= 0);
  const prom = avg(conDias);
  const promEl = document.getElementById('gest-promedio');
  if (promEl) {
    promEl.innerHTML = prom == null
      ? 'No hay documentos en Falta OC/HES con fecha de prefactura en el filtro actual.'
      : 'Promedio general <strong>' + prom.toFixed(1) + ' días</strong> · ' + conDias.length + ' documentos en Falta OC/HES con fecha de prefactura. Lo ya facturado no entra en este promedio.';
  }

  const byCli = gestionCache.map(x => {
    const p = avg(x.dias);
    return { ...x, dias_promedio: p, dias_mediana: median(x.dias), dias_p75: percentile(x.dias, 75), categoria: categoria(p), n_ciclo: x.dias.length };
  }).filter(x => x.n_ciclo > 0).sort((a, b) => (b.dias_promedio || 0) - (a.dias_promedio || 0));

  const top = byCli.slice(0, 20);
  const canvas = document.getElementById('chartCicloGest');
  if (canvas && top.length) {
    fitHorizChart('chartCicloGest', top.length, 36);
    charts.cicloGest = new Chart(canvas, {
      type: 'bar',
      data: {
        labels: top.map(x => x.key),
        datasets: [{
          label: 'Días promedio',
          data: top.map(x => x.dias_promedio),
          backgroundColor: top.map(x => ({ Rapido:'#2F9E71', Normal:'#3E7CB1', Lento:'#E9B949', Critico:'#D64545' }[x.categoria] || '#829AB1')),
          borderRadius: 8,
          maxBarThickness: 18,
        }],
      },
      options: {
        indexAxis: 'y', responsive: true, maintainAspectRatio: false,
        interaction: interactIndexY,
        plugins: { legend: { display: false }, tooltip: tipGrupo(() => 'Espera Falta OC/HES (días)', { conTotal: false, axis: 'y' }), datalabels: dlDays() },
        scales: {
          x: { title: { display: true, text: 'Días desde la prefactura' }, grid: { color: '#E4EBF2' }, ticks: { color: '#627D98' } },
          y: { ticks: { color: '#102A43', font: { size: 12 }, autoSkip: false }, grid: { display: false } },
        },
      },
    });
  }
  const catCanvas = document.getElementById('chartCatGest');
  const cats = ['Rapido', 'Normal', 'Lento', 'Critico'];
  const catCount = cats.map(c => byCli.filter(x => x.categoria === c).length);
  if (catCanvas) {
    charts.catGest = new Chart(catCanvas, {
      type: 'doughnut',
      data: { labels: cats, datasets: [{ data: catCount, backgroundColor: ['#2F9E71', '#3E7CB1', '#E9B949', '#D64545'], borderWidth: 0 }] },
      options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => c.label + ': ' + c.raw + ' clientes' } }, datalabels: dlPiePct() } },
    });
  }
  const resumenCat = document.getElementById('cat-resumen-gest');
  if (resumenCat) {
    resumenCat.innerHTML = cats.map((c, i) =>
      '<span class="badge ' + ({ Rapido:'b-rapido', Normal:'b-normal', Lento:'b-lento', Critico:'b-critico' }[c]) + '">' + c + ': ' + catCount[i] + '</span>'
    ).join('');
  }
  const tblCiclo = document.getElementById('tbl-ciclo-gest');
  if (tblCiclo) {
    tblCiclo.innerHTML = byCli.map(r =>
      '<tr><td>' + escGest(r.key) + '</td><td class="num">' + r.n_ciclo + '</td><td class="num">' + r.dias_promedio.toFixed(1) + '</td><td class="num">' + r.dias_mediana.toFixed(1) + '</td><td class="num">' + r.dias_p75.toFixed(1) + '</td><td>' + badgeCat(r.categoria) + '</td><td class="num">' + fmt(r.total) + '</td></tr>'
    ).join('') || '<tr><td colspan="7" style="color:var(--muted)">Sin Falta OC/HES con fecha en el filtro actual</td></tr>';
  }

  const empresas = [...porCli.values()].sort((a, b) => b.total - a.total);
  const thead = document.getElementById('gest-thead');
  const tbody = document.getElementById('gest-tbody');
  const tfoot = document.getElementById('gest-tfoot');
  if (thead && tbody && tfoot) {
    thead.innerHTML = '<tr><th>Cliente</th>' + RANGOS_GESTION.map(r => '<th class="num ' + r.cls + '">' + escGest(r.label) + '</th>').join('') + '<th class="num">Total</th></tr>';
    tbody.innerHTML = empresas.map(o => {
      const celdas = RANGOS_GESTION.map(r => {
        const bucket = o.byRango[r.id];
        if (!bucket) return '<td class="num empty"></td>';
        const key = claveGest(o.key, r.id);
        return '<td class="num g-cell' + (gestionSel.has(key) ? ' sel' : '') + '" data-key="' + escGest(key) + '" data-cli="' + escGest(o.key) + '" data-rango="' + r.id + '" title="' + escGest(fmt(bucket.monto)) + '">' + fmtM(bucket.monto) + '<span class="g-sub">' + bucket.docs + (bucket.docs === 1 ? ' doc' : ' docs') + '</span></td>';
      }).join('');
      const keysCli = Object.keys(o.byRango).map(rg => claveGest(o.key, rg));
      const todo = keysCli.length > 0 && keysCli.every(k => gestionSel.has(k));
      return '<tr><td class="g-cli' + (todo ? ' sel' : '') + '" data-cli="' + escGest(o.key) + '">' + escGest(o.key) + '</td>' + celdas + '<td class="num" title="' + escGest(fmt(o.total)) + '"><strong>' + fmtM(o.total) + '</strong></td></tr>';
    }).join('') || '<tr><td colspan="' + (RANGOS_GESTION.length + 2) + '" style="color:var(--muted)">Sin Falta OC/HES con el filtro actual</td></tr>';
    const colTot = RANGOS_GESTION.map(r => empresas.reduce((a, e) => a + ((e.byRango[r.id] && e.byRango[r.id].monto) || 0), 0));
    const gran = colTot.reduce((a, b) => a + b, 0);
    tfoot.innerHTML = empresas.length ? '<tr><th>Total</th>' + colTot.map(v => '<th class="num" title="' + escGest(fmt(v)) + '">' + fmtM(v) + '</th>').join('') + '<th class="num" title="' + escGest(fmt(gran)) + '">' + fmtM(gran) + '</th></tr>' : '';
    registerChartTable('gestionRango',
      ['Cliente', ...RANGOS_GESTION.map(r => r.label), 'Total'],
      [
        ...empresas.map(o => [o.key, ...RANGOS_GESTION.map(r => (o.byRango[r.id] && o.byRango[r.id].monto) || 0), o.total]),
        ['Total', ...colTot, gran],
      ]
    );
  }
  pintarSeleccionGestion();
}

function filasSeleccion() {
  const out = [];
  gestionCache.forEach(o => {
    Object.entries(o.byRango).forEach(([rg, bucket]) => {
      if (gestionSel.has(claveGest(o.key, rg))) out.push(...bucket.rows);
    });
  });
  return out;
}
function pintarSeleccionGestion() {
  document.querySelectorAll('#tabla-gestion td.g-cell, #tabla-gestion td.g-cli').forEach(td => {
    if (td.classList.contains('g-cli')) {
      const cli = td.dataset.cli;
      const keys = [];
      gestionCache.forEach(o => {
        if (o.key === cli) Object.keys(o.byRango).forEach(rg => keys.push(claveGest(cli, rg)));
      });
      td.classList.toggle('sel', keys.length > 0 && keys.every(k => gestionSel.has(k)));
      return;
    }
    td.classList.toggle('sel', gestionSel.has(td.dataset.key));
  });
  const filas = filasSeleccion();
  const clientes = [...new Set(filas.map(r => r.cliente_corto || '(sin empresa)'))];
  const ids = [];
  const vistos = new Set();
  filas.forEach(r => {
    if (r._id && !vistos.has(r._id)) { vistos.add(r._id); ids.push(r._id); }
  });
  const resumen = document.getElementById('gestion-resumen');
  const box = document.getElementById('gestion-ids');
  const det = document.getElementById('gestion-detalle');
  const btn = document.getElementById('btn-gestion-abrir');
  if (resumen) {
    if (!filas.length) resumen.textContent = 'Selecciona una celda para ver los ID del cliente. Ctrl+clic suma celdas.';
    else if (clientes.length === 1) resumen.textContent = clientes[0] + ' · ' + ids.length + ' ID · ' + filas.length + ' documentos';
    else resumen.textContent = clientes.length + ' clientes en la selección. Para registrar la gestión elige un solo cliente.';
  }
  if (box) {
    const muestra = ids.slice(0, 80);
    box.innerHTML = muestra.map(id => '<span class="g-id">' + escGest(id) + '</span>').join('')
      + (ids.length > muestra.length ? '<span class="g-sub">y ' + (ids.length - muestra.length) + ' más</span>' : '');
  }
  if (det) {
    const show = filas.slice(0, 300);
    det.innerHTML = show.map(r =>
      '<tr><td>' + escGest(r._id || '—') + '</td><td>' + escGest(r.fecha_venta || '') + '</td><td class="num">' + (r._dias == null ? '—' : r._dias) + '</td><td class="num">' + fmt(r.monto) + '</td></tr>'
    ).join('') || '<tr><td colspan="4" style="color:var(--muted)">Sin selección</td></tr>';
  }
  if (btn) btn.disabled = !(clientes.length === 1 && ids.length);
  window.__gestionActual = { clientes, ids, filas };
  if (!filas.length) cerrarModalSeleccion();
}
function onGestionClick(ev) {
  const cliTd = ev.target.closest('td.g-cli');
  const cell = ev.target.closest('td.g-cell');
  if (!cliTd && !cell) return;
  const add = ev.ctrlKey || ev.metaKey;
  if (cliTd) {
    const cli = cliTd.dataset.cli;
    const keys = [];
    gestionCache.forEach(o => {
      if (o.key === cli) Object.keys(o.byRango).forEach(rg => keys.push(claveGest(cli, rg)));
    });
    const todo = keys.every(k => gestionSel.has(k));
    if (!add) gestionSel.clear();
    if (todo && add) keys.forEach(k => gestionSel.delete(k));
    else keys.forEach(k => gestionSel.add(k));
  } else {
    const key = cell.dataset.key;
    if (add) {
      if (gestionSel.has(key)) gestionSel.delete(key);
      else gestionSel.add(key);
    } else {
      gestionSel.clear();
      gestionSel.add(key);
    }
  }
  pintarSeleccionGestion();
  if (filasSeleccion().length) abrirModalSeleccion();
  else cerrarModalSeleccion();
}
function abrirModalSeleccion() {
  const modal = document.getElementById('modal-seleccion');
  if (modal) modal.hidden = false;
}
function cerrarModalSeleccion() {
  const modal = document.getElementById('modal-seleccion');
  if (modal) modal.hidden = true;
}
function copiarIdsGestion() {
  const ids = (window.__gestionActual && window.__gestionActual.ids) || [];
  if (!ids.length) { showToast('No hay IDs seleccionados'); return; }
  const texto = ids.join('\n');
  const ok = () => showToast('IDs copiados');
  if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(texto).then(ok).catch(() => {
    const ta = document.createElement('textarea');
    ta.value = texto;
    document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove();
    ok();
  });
  else {
    const ta = document.createElement('textarea');
    ta.value = texto;
    document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove();
    ok();
  }
}
function syncFechaCompromiso() {
  const elegido = (document.querySelector('input[name="g-compromiso"]:checked') || {}).value || '';
  const fecha = document.getElementById('g-compromiso-fecha');
  if (!fecha) return;
  const mostrar = elegido === 'Fecha';
  fecha.hidden = !mostrar;
  fecha.required = mostrar;
  if (!mostrar) fecha.value = '';
}
function compromisoElegido() {
  const elegido = (document.querySelector('input[name="g-compromiso"]:checked') || {}).value || '';
  if (elegido !== 'Fecha') return elegido;
  const iso = (document.getElementById('g-compromiso-fecha') || {}).value || '';
  if (!iso) return '';
  const partes = iso.split('-');
  if (partes.length !== 3) return '';
  return partes[2] + '-' + partes[1] + '-' + partes[0];
}
function abrirModalGestion() {
  const actual = window.__gestionActual || { clientes: [], ids: [] };
  if (actual.clientes.length !== 1 || !actual.ids.length) return;
  document.getElementById('g-empresa').value = actual.clientes[0];
  document.getElementById('g-ids').value = actual.ids.join(', ');
  const msg = document.getElementById('g-msg');
  if (msg) { msg.textContent = ''; msg.className = 'g-msg'; }
  syncFechaCompromiso();
  document.getElementById('modal-gestion').hidden = false;
}
function cerrarModalGestion() {
  const modal = document.getElementById('modal-gestion');
  if (modal) modal.hidden = true;
}
function b64urlGest(obj) {
  const bytes = new TextEncoder().encode(JSON.stringify(obj));
  let bin = '';
  bytes.forEach(b => { bin += String.fromCharCode(b); });
  return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}
function pedirGestion(url) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), 800);
  return fetch(url, { signal: ctrl.signal, cache: 'no-store' })
    .then(res => res.ok ? res.json() : null)
    .catch(() => null)
    .finally(() => clearTimeout(timer));
}
function candidatosGestion() {
  const vistos = [];
  const agregar = (url) => {
    if (!url) return;
    const limpio = String(url).replace(/\/$/, '');
    if (vistos.indexOf(limpio) < 0) vistos.push(limpio);
  };
  if (location.protocol === 'http:' || location.protocol === 'https:') agregar(location.origin);
  agregar('http://127.0.0.1:__PUERTO_GESTION__');
  if (window.GESTION_SERVIDOR && window.GESTION_SERVIDOR !== location.origin) agregar(window.GESTION_SERVIDOR);
  return vistos;
}
async function baseGestion() {
  if (window.__gestionBase) return window.__gestionBase;
  for (const base of candidatosGestion()) {
    const data = await pedirGestion(base + '/api/salud');
    if (data) {
      window.__gestionBase = base;
      window.__gestionSalud = data;
      return base;
    }
  }
  return '';
}
async function consultarServidorGestion() {
  const el = document.getElementById('gestion-destino');
  const base = await baseGestion();
  if (!el) return;
  if (!base) {
    el.textContent = 'El guardado no está escuchando. En el equipo servidor ejecuta iniciar_gestion_comercial.bat una vez: queda en segundo plano todo el día y esa ventana se puede cerrar. Luego abre http://192.168.10.5:__PUERTO_GESTION__/gestion_comercial.html';
    return;
  }
  el.textContent = (window.__gestionSalud && window.__gestionSalud.nota) || '';
}
async function enviarGestion(payload) {
  const base = window.__gestionBase || await baseGestion();
  if (!base) throw new Error('No está corriendo el guardado. En el equipo servidor ejecuta iniciar_gestion_comercial.bat una vez.');
  const mismoOrigen = (location.protocol === 'http:' || location.protocol === 'https:') && location.origin === base;
  if (mismoOrigen) {
    const res = await fetch(base + '/api/gestion', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.ok) throw new Error(data.error || 'No se pudo guardar');
    return data;
  }
  const cbName = '__gg' + Date.now();
  const data = await new Promise((resolve, reject) => {
    const s = document.createElement('script');
    const timer = setTimeout(() => { s.remove(); reject(new Error('No responde el guardado en ' + base)); }, 8000);
    window[cbName] = (resp) => {
      clearTimeout(timer);
      delete window[cbName];
      s.remove();
      resolve(resp);
    };
    s.onerror = () => {
      clearTimeout(timer);
      delete window[cbName];
      s.remove();
      reject(new Error('No está corriendo el guardado. En el equipo servidor ejecuta iniciar_gestion_comercial.bat una vez.'));
    };
    s.src = base + '/api/gestion.js?cb=' + cbName + '&d=' + encodeURIComponent(b64urlGest(payload));
    document.body.appendChild(s);
  });
  if (!data || !data.ok) throw new Error((data && data.error) || 'No se pudo guardar');
  return data;
}
function bindGestion() {
  if (window.__gestionBound) return;
  window.__gestionBound = true;
  const tabla = document.getElementById('tabla-gestion');
  if (tabla) tabla.addEventListener('click', onGestionClick);
  const copiar = document.getElementById('btn-gestion-copiar');
  const limpiar = document.getElementById('btn-gestion-limpiar');
  const abrir = document.getElementById('btn-gestion-abrir');
  const cerrar = document.getElementById('btn-gestion-cerrar');
  const cerrarSel = document.getElementById('btn-seleccion-cerrar');
  const form = document.getElementById('form-gestion');
  const modal = document.getElementById('modal-gestion');
  const modalSel = document.getElementById('modal-seleccion');
  if (copiar) copiar.addEventListener('click', copiarIdsGestion);
  if (limpiar) limpiar.addEventListener('click', () => { gestionSel.clear(); pintarSeleccionGestion(); cerrarModalSeleccion(); });
  if (abrir) abrir.addEventListener('click', abrirModalGestion);
  if (cerrar) cerrar.addEventListener('click', cerrarModalGestion);
  if (cerrarSel) cerrarSel.addEventListener('click', cerrarModalSeleccion);
  if (modal) modal.addEventListener('click', (ev) => { if (ev.target === modal) cerrarModalGestion(); });
  if (modalSel) modalSel.addEventListener('click', (ev) => { if (ev.target === modalSel) cerrarModalSeleccion(); });
  document.addEventListener('keydown', (ev) => {
    if (ev.key !== 'Escape') return;
    if (modal && !modal.hidden) { cerrarModalGestion(); return; }
    cerrarModalSeleccion();
  });
  if (form) {
    form.addEventListener('change', (ev) => {
      if (ev.target && ev.target.name === 'g-compromiso') syncFechaCompromiso();
    });
    form.addEventListener('submit', async (ev) => {
    ev.preventDefault();
    const actual = window.__gestionActual || { clientes: [], ids: [] };
    const msg = document.getElementById('g-msg');
    const btn = document.getElementById('g-submit');
    const medio = (form.querySelector('input[name="g-medio"]:checked') || {}).value || '';
    const respuesta = (form.querySelector('input[name="g-respuesta"]:checked') || {}).value || '';
    const animo = (form.querySelector('input[name="g-animo"]:checked') || {}).value || '';
    const compromiso = compromisoElegido();
    if (compromiso === '' && (form.querySelector('input[name="g-compromiso"]:checked') || {}).value === 'Fecha') {
      if (msg) { msg.className = 'g-msg err'; msg.textContent = 'Elige el día del compromiso.'; }
      return;
    }
    const payload = {
      empresa: actual.clientes[0] || '',
      ids: actual.ids.slice(),
      medio,
      persona: document.getElementById('g-persona').value,
      respuesta,
      animo,
      compromiso,
      observacion: document.getElementById('g-obs').value,
    };
    if (btn) btn.disabled = true;
    if (msg) { msg.className = 'g-msg'; msg.textContent = 'Guardando…'; }
    try {
      const data = await enviarGestion(payload);
      if (msg) { msg.className = 'g-msg ok'; msg.textContent = 'Guardado.'; }
      const ultimo = document.getElementById('gestion-ultimo');
      if (ultimo) ultimo.textContent = 'Última gestión guardada en ' + (data.archivo || 'el Excel') + '.';
      showToast('Gestión guardada');
      form.reset();
      syncFechaCompromiso();
      setTimeout(cerrarModalGestion, 700);
    } catch (err) {
      if (msg) { msg.className = 'g-msg err'; msg.textContent = err.message || 'No se pudo guardar'; }
    } finally {
      if (btn) btn.disabled = false;
    }
    });
  }
  consultarServidorGestion();
}
"""


def js_gestion() -> str:
    return JS_GESTION.replace("__PUERTO_GESTION__", str(PUERTO_GESTION))
