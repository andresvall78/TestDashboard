"""
actualizar_dashboard.py
=======================
Lee el archivo Prueba.xlsx y genera dashboard.html con todos los datos embebidos.
Ejecutar este script cada vez que actualices el Excel para refrescar el dashboard.

Uso:
  - Doble clic en actualizar_dashboard.bat  (más fácil)
  - O desde terminal: python actualizar_dashboard.py
"""

import os
import json
import sys
from datetime import datetime, date

# Detectar directorio del script
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "Prueba.xlsx")
HTML_FILE = os.path.join(BASE_DIR, "dashboard.html")


def leer_excel():
    try:
        import openpyxl
    except ImportError:
        print("Instalando openpyxl...")
        os.system(f"{sys.executable} -m pip install openpyxl --quiet")
        import openpyxl

    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb.active

    # Leer encabezados (fila 3)
    headers = [cell.value for cell in ws[3] if cell.value]

    proyectos = []
    for row in ws.iter_rows(min_row=4, values_only=True):
        if not row[0]:  # Saltar filas vacías
            continue
        p = {}
        for i, h in enumerate(headers):
            val = row[i]
            if isinstance(val, (datetime, date)):
                val = val.strftime("%Y-%m-%d")
            p[h] = val
        proyectos.append(p)

    return proyectos


def calcular_kpis(proyectos):
    estados = {}
    departamentos = {}
    prioridades = {}
    total_presupuesto = 0
    total_costo = 0

    for p in proyectos:
        est = p.get("Estado", "Sin estado")
        estados[est] = estados.get(est, 0) + 1

        dep = p.get("Departamento", "Sin departamento")
        departamentos[dep] = departamentos.get(dep, 0) + 1

        pri = p.get("Prioridad", "Sin prioridad")
        prioridades[pri] = prioridades.get(pri, 0) + 1

        total_presupuesto += p.get("Presupuesto", 0) or 0
        total_costo += p.get("Costo Real", 0) or 0

    return {
        "total": len(proyectos),
        "estados": estados,
        "departamentos": departamentos,
        "prioridades": prioridades,
        "total_presupuesto": total_presupuesto,
        "total_costo": total_costo,
        "variacion": total_presupuesto - total_costo,
        "pct_presupuesto": round((total_costo / total_presupuesto * 100), 1) if total_presupuesto else 0,
    }


def generar_html(proyectos, kpis, actualizado_en):
    datos_json = json.dumps(proyectos, ensure_ascii=False, default=str)
    kpis_json = json.dumps(kpis, ensure_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Dashboard Portafolio de Proyectos 2026</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
  <style>
    :root {{
      --bg: #0f172a;
      --surface: #1e293b;
      --surface2: #263044;
      --border: #334155;
      --text: #e2e8f0;
      --text-muted: #94a3b8;
      --blue: #3b82f6;
      --green: #10b981;
      --red: #ef4444;
      --amber: #f59e0b;
      --purple: #8b5cf6;
      --pink: #ec4899;
      --gray: #64748b;
      --cyan: #06b6d4;
    }}
    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{
      font-family: 'Segoe UI', system-ui, sans-serif;
      background: var(--bg);
      color: var(--text);
      min-height: 100vh;
    }}

    /* ── HEADER ── */
    header {{
      background: linear-gradient(135deg, #1e3a5f 0%, #0f172a 100%);
      border-bottom: 1px solid var(--border);
      padding: 20px 28px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 12px;
    }}
    header h1 {{
      font-size: 1.5rem;
      font-weight: 700;
      color: #fff;
      display: flex;
      align-items: center;
      gap: 10px;
    }}
    header h1 span {{ font-size: 1.6rem; }}
    .header-meta {{
      font-size: 0.8rem;
      color: var(--text-muted);
      text-align: right;
    }}
    .header-meta b {{ color: var(--cyan); }}

    /* ── MAIN LAYOUT ── */
    main {{ padding: 24px 28px; max-width: 1600px; margin: 0 auto; }}

    /* ── FILTERS ── */
    .filters {{
      display: flex;
      gap: 12px;
      flex-wrap: wrap;
      margin-bottom: 24px;
      align-items: center;
    }}
    .filters label {{ font-size: 0.8rem; color: var(--text-muted); }}
    .filters select {{
      background: var(--surface);
      border: 1px solid var(--border);
      color: var(--text);
      padding: 7px 12px;
      border-radius: 8px;
      font-size: 0.85rem;
      cursor: pointer;
      min-width: 160px;
    }}
    .filters select:focus {{ outline: 2px solid var(--blue); border-color: transparent; }}
    .btn-reset {{
      background: var(--blue);
      color: #fff;
      border: none;
      padding: 7px 18px;
      border-radius: 8px;
      font-size: 0.85rem;
      cursor: pointer;
      font-weight: 600;
      transition: opacity 0.2s;
    }}
    .btn-reset:hover {{ opacity: 0.85; }}

    /* ── KPI CARDS ── */
    .kpis {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 16px;
      margin-bottom: 28px;
    }}
    .kpi-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 20px;
      position: relative;
      overflow: hidden;
      transition: transform 0.2s;
    }}
    .kpi-card:hover {{ transform: translateY(-3px); }}
    .kpi-card::before {{
      content: '';
      position: absolute;
      top: 0; left: 0; right: 0;
      height: 3px;
      background: var(--accent, var(--blue));
    }}
    .kpi-label {{ font-size: 0.75rem; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.05em; margin-bottom: 8px; }}
    .kpi-value {{ font-size: 2rem; font-weight: 800; color: var(--accent, var(--text)); line-height: 1; }}
    .kpi-sub {{ font-size: 0.75rem; color: var(--text-muted); margin-top: 6px; }}
    .kpi-icon {{ position: absolute; right: 16px; top: 16px; font-size: 1.8rem; opacity: 0.15; }}

    /* ── CHARTS GRID ── */
    .charts-row {{
      display: grid;
      gap: 20px;
      margin-bottom: 24px;
    }}
    .charts-row.two {{ grid-template-columns: 1fr 1fr; }}
    .charts-row.three {{ grid-template-columns: 1fr 1fr 1fr; }}
    .charts-row.one {{ grid-template-columns: 1fr; }}
    .chart-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 20px;
    }}
    .chart-card h3 {{
      font-size: 0.9rem;
      font-weight: 600;
      color: var(--text-muted);
      margin-bottom: 16px;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      display: flex;
      align-items: center;
      gap: 6px;
    }}
    .chart-wrap {{ position: relative; }}

    /* ── PROGRESS BARS (avance) ── */
    .progress-list {{ display: flex; flex-direction: column; gap: 10px; }}
    .progress-item {{ display: flex; align-items: center; gap: 10px; }}
    .progress-name {{ font-size: 0.78rem; color: var(--text-muted); width: 170px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; flex-shrink: 0; }}
    .progress-bar-wrap {{ flex: 1; background: var(--surface2); border-radius: 6px; height: 20px; overflow: hidden; position: relative; }}
    .progress-bar-fill {{ height: 100%; border-radius: 6px; transition: width 0.5s ease; display: flex; align-items: center; justify-content: flex-end; padding-right: 6px; }}
    .progress-pct {{ font-size: 0.7rem; font-weight: 700; color: #fff; }}
    .progress-status {{ font-size: 0.7rem; width: 110px; flex-shrink: 0; text-align: right; }}

    /* ── TABLE ── */
    .table-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 20px;
      overflow-x: auto;
    }}
    .table-card h3 {{
      font-size: 0.9rem;
      font-weight: 600;
      color: var(--text-muted);
      margin-bottom: 16px;
      text-transform: uppercase;
      letter-spacing: 0.05em;
    }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.82rem; }}
    th {{
      background: var(--surface2);
      color: var(--text-muted);
      font-weight: 600;
      padding: 10px 12px;
      text-align: left;
      font-size: 0.75rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      border-bottom: 1px solid var(--border);
      white-space: nowrap;
      cursor: pointer;
      user-select: none;
    }}
    th:hover {{ color: var(--text); }}
    td {{
      padding: 10px 12px;
      border-bottom: 1px solid #1e293b;
      color: var(--text);
      vertical-align: middle;
    }}
    tr:hover td {{ background: var(--surface2); }}
    tr:last-child td {{ border-bottom: none; }}

    /* ── BADGES ── */
    .badge {{
      display: inline-block;
      padding: 3px 10px;
      border-radius: 20px;
      font-size: 0.7rem;
      font-weight: 600;
      white-space: nowrap;
    }}
    .badge-ejecucion {{ background: rgba(59,130,246,0.2); color: #93c5fd; }}
    .badge-completado {{ background: rgba(16,185,129,0.2); color: #6ee7b7; }}
    .badge-atrasado {{ background: rgba(239,68,68,0.2); color: #fca5a5; }}
    .badge-planificacion {{ background: rgba(245,158,11,0.2); color: #fcd34d; }}
    .badge-noiniciado {{ background: rgba(100,116,139,0.2); color: #94a3b8; }}
    .badge-cancelado {{ background: rgba(236,72,153,0.2); color: #f9a8d4; }}
    .badge-pausa {{ background: rgba(139,92,246,0.2); color: #c4b5fd; }}

    .badge-alta {{ background: rgba(239,68,68,0.15); color: #fca5a5; }}
    .badge-media {{ background: rgba(245,158,11,0.15); color: #fcd34d; }}
    .badge-baja {{ background: rgba(16,185,129,0.15); color: #6ee7b7; }}

    /* ── MINI PROGRESS IN TABLE ── */
    .mini-progress {{ background: var(--surface2); border-radius: 4px; height: 6px; width: 80px; display: inline-block; vertical-align: middle; }}
    .mini-fill {{ height: 100%; border-radius: 4px; }}

    /* ── FOOTER ── */
    footer {{
      text-align: center;
      padding: 20px;
      color: var(--text-muted);
      font-size: 0.75rem;
      border-top: 1px solid var(--border);
      margin-top: 24px;
    }}

    /* ── RESPONSIVE ── */
    @media (max-width: 900px) {{
      .charts-row.two, .charts-row.three {{ grid-template-columns: 1fr; }}
      .progress-name {{ width: 120px; }}
    }}
    @media (max-width: 600px) {{
      header {{ padding: 16px; }}
      main {{ padding: 16px; }}
    }}
  </style>
</head>
<body>

<header>
  <h1><span>📊</span> Portafolio de Proyectos 2026</h1>
  <div class="header-meta">
    Última actualización: <b id="tsActualizado">{actualizado_en}</b><br>
    Fuente: Prueba.xlsx &nbsp;|&nbsp; Recarga la página para ver cambios
  </div>
</header>

<main>

  <!-- FILTROS -->
  <div class="filters">
    <div>
      <label>Departamento</label><br>
      <select id="filtDep" onchange="aplicarFiltros()">
        <option value="">Todos</option>
      </select>
    </div>
    <div>
      <label>Estado</label><br>
      <select id="filtEst" onchange="aplicarFiltros()">
        <option value="">Todos</option>
      </select>
    </div>
    <div>
      <label>Prioridad</label><br>
      <select id="filtPri" onchange="aplicarFiltros()">
        <option value="">Todos</option>
      </select>
    </div>
    <div style="margin-top:18px">
      <button class="btn-reset" onclick="resetFiltros()">↺ Limpiar filtros</button>
    </div>
  </div>

  <!-- KPI CARDS -->
  <div class="kpis" id="kpiSection">
    <div class="kpi-card" style="--accent:var(--blue)">
      <div class="kpi-icon">📁</div>
      <div class="kpi-label">Total Proyectos</div>
      <div class="kpi-value" id="kpiTotal">-</div>
      <div class="kpi-sub">En el portafolio</div>
    </div>
    <div class="kpi-card" style="--accent:var(--green)">
      <div class="kpi-icon">✅</div>
      <div class="kpi-label">Completados</div>
      <div class="kpi-value" id="kpiCompletados">-</div>
      <div class="kpi-sub" id="kpiCompletadosPct">-</div>
    </div>
    <div class="kpi-card" style="--accent:var(--blue)">
      <div class="kpi-icon">⚙️</div>
      <div class="kpi-label">En Ejecución</div>
      <div class="kpi-value" id="kpiEjecucion">-</div>
      <div class="kpi-sub" id="kpiEjecucionPct">-</div>
    </div>
    <div class="kpi-card" style="--accent:var(--red)">
      <div class="kpi-icon">⚠️</div>
      <div class="kpi-label">Atrasados</div>
      <div class="kpi-value" id="kpiAtrasados">-</div>
      <div class="kpi-sub" id="kpiAtrasadosPct">-</div>
    </div>
    <div class="kpi-card" style="--accent:var(--cyan)">
      <div class="kpi-icon">💰</div>
      <div class="kpi-label">Presupuesto Total</div>
      <div class="kpi-value" id="kpiPresupuesto" style="font-size:1.35rem">-</div>
      <div class="kpi-sub">USD planificado</div>
    </div>
    <div class="kpi-card" style="--accent:var(--amber)">
      <div class="kpi-icon">📈</div>
      <div class="kpi-label">Costo Real</div>
      <div class="kpi-value" id="kpiCosto" style="font-size:1.35rem">-</div>
      <div class="kpi-sub" id="kpiCostoPct">-</div>
    </div>
    <div class="kpi-card" style="--accent:var(--purple)">
      <div class="kpi-icon">📉</div>
      <div class="kpi-label">Avance Promedio</div>
      <div class="kpi-value" id="kpiAvgAvance">-</div>
      <div class="kpi-sub">Del portafolio activo</div>
    </div>
  </div>

  <!-- FILA 1: Estado + Departamento -->
  <div class="charts-row two">
    <div class="chart-card">
      <h3>🎯 Proyectos por Estado</h3>
      <div class="chart-wrap" style="height:260px">
        <canvas id="chartEstado"></canvas>
      </div>
    </div>
    <div class="chart-card">
      <h3>🏢 Proyectos por Departamento</h3>
      <div class="chart-wrap" style="height:260px">
        <canvas id="chartDep"></canvas>
      </div>
    </div>
  </div>

  <!-- FILA 2: Presupuesto vs Costo -->
  <div class="charts-row one">
    <div class="chart-card">
      <h3>💵 Presupuesto vs Costo Real por Proyecto (USD)</h3>
      <div class="chart-wrap" style="height:300px">
        <canvas id="chartPresupuesto"></canvas>
      </div>
    </div>
  </div>

  <!-- FILA 3: Avance por proyecto -->
  <div class="chart-card" style="margin-bottom:24px">
    <h3>📶 % de Avance por Proyecto</h3>
    <div class="progress-list" id="progressList"></div>
  </div>

  <!-- TABLA DETALLE -->
  <div class="table-card">
    <h3>📋 Detalle de Proyectos</h3>
    <table id="tablaProyectos">
      <thead>
        <tr>
          <th onclick="sortTable('ID Proyecto')">ID ↕</th>
          <th onclick="sortTable('Nombre del Proyecto')">Proyecto ↕</th>
          <th onclick="sortTable('Departamento')">Departamento ↕</th>
          <th onclick="sortTable('Responsable')">Responsable ↕</th>
          <th onclick="sortTable('Fecha Fin Planificada')">Fin Planif. ↕</th>
          <th onclick="sortTable('% Avance')">Avance ↕</th>
          <th onclick="sortTable('Estado')">Estado ↕</th>
          <th onclick="sortTable('Prioridad')">Prioridad ↕</th>
          <th onclick="sortTable('Presupuesto')">Presupuesto ↕</th>
          <th onclick="sortTable('Costo Real')">Costo Real ↕</th>
          <th onclick="sortTable('Variación Costo')">Variación ↕</th>
        </tr>
      </thead>
      <tbody id="tablaTbody"></tbody>
    </table>
  </div>

</main>

<footer>
  Dashboard generado automáticamente desde <strong>Prueba.xlsx</strong> &nbsp;·&nbsp;
  Ejecuta <code>actualizar_dashboard.bat</code> después de editar el Excel para refrescar
</footer>

<script>
// ── DATOS EMBEBIDOS ──────────────────────────────────────────────────────────
const PROYECTOS_RAW = {datos_json};
const KPIS_GLOBAL   = {kpis_json};

// ── PALETA DE COLORES ────────────────────────────────────────────────────────
const COLORES_ESTADO = {{
  'En Ejecución':    '#3b82f6',
  'Completado':      '#10b981',
  'Atrasado':        '#ef4444',
  'En Planificación':'#f59e0b',
  'No Iniciado':     '#64748b',
  'Cancelado':       '#ec4899',
  'En Pausa':        '#8b5cf6',
}};

const BADGE_CLASS = {{
  'En Ejecución':    'badge-ejecucion',
  'Completado':      'badge-completado',
  'Atrasado':        'badge-atrasado',
  'En Planificación':'badge-planificacion',
  'No Iniciado':     'badge-noiniciado',
  'Cancelado':       'badge-cancelado',
  'En Pausa':        'badge-pausa',
}};

const BADGE_PRI = {{
  'Alta':  'badge-alta',
  'Media': 'badge-media',
  'Baja':  'badge-baja',
}};

// ── ESTADO ──────────────────────────────────────────────────────────────────
let sortField = null;
let sortAsc = true;
let chartEstadoInst, chartDepInst, chartPresInst;

// ── UTILS ────────────────────────────────────────────────────────────────────
const fmt = n => n == null ? '-' : '$' + Math.round(n).toLocaleString('es');
const pct = n => n == null ? '-' : (n * 100).toFixed(0) + '%';

function colorAvance(avance, estado) {{
  if (estado === 'Completado') return '#10b981';
  if (estado === 'Atrasado')   return '#ef4444';
  if (estado === 'Cancelado')  return '#ec4899';
  if (estado === 'En Pausa')   return '#8b5cf6';
  if (avance >= 0.7) return '#10b981';
  if (avance >= 0.4) return '#3b82f6';
  return '#f59e0b';
}}

// ── FILTROS ──────────────────────────────────────────────────────────────────
function poblarFiltros() {{
  const deps = [...new Set(PROYECTOS_RAW.map(p => p['Departamento']))].sort();
  const ests = [...new Set(PROYECTOS_RAW.map(p => p['Estado']))].sort();
  const pris = [...new Set(PROYECTOS_RAW.map(p => p['Prioridad']))].sort();

  deps.forEach(d => {{
    const o = document.createElement('option');
    o.value = d; o.textContent = d;
    document.getElementById('filtDep').appendChild(o);
  }});
  ests.forEach(e => {{
    const o = document.createElement('option');
    o.value = e; o.textContent = e;
    document.getElementById('filtEst').appendChild(o);
  }});
  pris.forEach(p => {{
    const o = document.createElement('option');
    o.value = p; o.textContent = p;
    document.getElementById('filtPri').appendChild(o);
  }});
}}

function getDatos() {{
  const dep = document.getElementById('filtDep').value;
  const est = document.getElementById('filtEst').value;
  const pri = document.getElementById('filtPri').value;
  return PROYECTOS_RAW.filter(p =>
    (!dep || p['Departamento'] === dep) &&
    (!est || p['Estado'] === est) &&
    (!pri || p['Prioridad'] === pri)
  );
}}

function resetFiltros() {{
  document.getElementById('filtDep').value = '';
  document.getElementById('filtEst').value = '';
  document.getElementById('filtPri').value = '';
  aplicarFiltros();
}}

function aplicarFiltros() {{
  const datos = getDatos();
  actualizarKPIs(datos);
  actualizarChartEstado(datos);
  actualizarChartDep(datos);
  actualizarChartPresupuesto(datos);
  actualizarProgressList(datos);
  actualizarTabla(datos);
}}

// ── KPIs ─────────────────────────────────────────────────────────────────────
function actualizarKPIs(datos) {{
  const total = datos.length;
  const completados = datos.filter(p => p['Estado'] === 'Completado').length;
  const ejecucion   = datos.filter(p => p['Estado'] === 'En Ejecución').length;
  const atrasados   = datos.filter(p => p['Estado'] === 'Atrasado').length;
  const presupuesto = datos.reduce((s, p) => s + (p['Presupuesto'] || 0), 0);
  const costo       = datos.reduce((s, p) => s + (p['Costo Real']  || 0), 0);
  const avances     = datos.filter(p => p['% Avance'] != null).map(p => p['% Avance']);
  const avgAvance   = avances.length ? avances.reduce((a,b)=>a+b,0)/avances.length : 0;

  document.getElementById('kpiTotal').textContent      = total;
  document.getElementById('kpiCompletados').textContent = completados;
  document.getElementById('kpiCompletadosPct').textContent = total ? (completados/total*100).toFixed(0)+'% del total' : '-';
  document.getElementById('kpiEjecucion').textContent  = ejecucion;
  document.getElementById('kpiEjecucionPct').textContent = total ? (ejecucion/total*100).toFixed(0)+'% del total' : '-';
  document.getElementById('kpiAtrasados').textContent  = atrasados;
  document.getElementById('kpiAtrasadosPct').textContent = total ? (atrasados/total*100).toFixed(0)+'% del total' : '-';
  document.getElementById('kpiPresupuesto').textContent = '$' + Math.round(presupuesto/1000) + 'K';
  document.getElementById('kpiCosto').textContent      = '$' + Math.round(costo/1000) + 'K';
  document.getElementById('kpiCostoPct').textContent   = presupuesto ? (costo/presupuesto*100).toFixed(1)+'% ejecutado' : '-';
  document.getElementById('kpiAvgAvance').textContent  = (avgAvance*100).toFixed(0)+'%';
}}

// ── CHART ESTADO (donut) ─────────────────────────────────────────────────────
function actualizarChartEstado(datos) {{
  const conteo = {{}};
  datos.forEach(p => {{ conteo[p['Estado']] = (conteo[p['Estado']] || 0) + 1; }});
  const labels = Object.keys(conteo);
  const values = labels.map(l => conteo[l]);
  const colors = labels.map(l => COLORES_ESTADO[l] || '#64748b');

  if (chartEstadoInst) chartEstadoInst.destroy();
  chartEstadoInst = new Chart(document.getElementById('chartEstado'), {{
    type: 'doughnut',
    data: {{ labels, datasets: [{{ data: values, backgroundColor: colors, borderWidth: 2, borderColor: '#1e293b', hoverOffset: 8 }}] }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{
        legend: {{ position: 'right', labels: {{ color: '#94a3b8', font: {{ size: 12 }} }} }},
        tooltip: {{ callbacks: {{
          label: ctx => ` ${{ctx.label}}: ${{ctx.raw}} proyecto${{ctx.raw>1?'s':''}}`
        }}}}
      }}
    }}
  }});
}}

// ── CHART DEPARTAMENTO (barras) ───────────────────────────────────────────────
function actualizarChartDep(datos) {{
  const conteo = {{}};
  datos.forEach(p => {{ conteo[p['Departamento']] = (conteo[p['Departamento']] || 0) + 1; }});
  const labels = Object.keys(conteo).sort((a,b) => conteo[b]-conteo[a]);
  const values = labels.map(l => conteo[l]);
  const depColors = ['#3b82f6','#8b5cf6','#10b981','#f59e0b','#ec4899','#06b6d4','#ef4444','#64748b'];

  if (chartDepInst) chartDepInst.destroy();
  chartDepInst = new Chart(document.getElementById('chartDep'), {{
    type: 'bar',
    data: {{ labels, datasets: [{{
      label: 'Proyectos',
      data: values,
      backgroundColor: labels.map((_, i) => depColors[i % depColors.length]),
      borderRadius: 6,
    }}] }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ display: false }}, tooltip: {{ callbacks: {{
        label: ctx => ` ${{ctx.raw}} proyecto${{ctx.raw>1?'s':''}}`
      }}}} }},
      scales: {{
        x: {{ ticks: {{ color: '#94a3b8', font: {{size: 11}} }}, grid: {{ display: false }} }},
        y: {{ ticks: {{ color: '#94a3b8', stepSize: 1 }}, grid: {{ color: '#334155' }}, beginAtZero: true }}
      }}
    }}
  }});
}}

// ── CHART PRESUPUESTO vs COSTO ────────────────────────────────────────────────
function actualizarChartPresupuesto(datos) {{
  const sorted = [...datos].sort((a,b) => (b['Presupuesto']||0) - (a['Presupuesto']||0)).slice(0, 12);
  const labels = sorted.map(p => p['Nombre del Proyecto'].length > 20
    ? p['Nombre del Proyecto'].substring(0,18)+'…' : p['Nombre del Proyecto']);

  if (chartPresInst) chartPresInst.destroy();
  chartPresInst = new Chart(document.getElementById('chartPresupuesto'), {{
    type: 'bar',
    data: {{
      labels,
      datasets: [
        {{ label: 'Presupuesto', data: sorted.map(p => p['Presupuesto']||0), backgroundColor: 'rgba(6,182,212,0.7)', borderRadius: 4 }},
        {{ label: 'Costo Real',  data: sorted.map(p => p['Costo Real'] ||0), backgroundColor: 'rgba(245,158,11,0.85)', borderRadius: 4 }}
      ]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{
        legend: {{ labels: {{ color: '#94a3b8' }} }},
        tooltip: {{ callbacks: {{ label: ctx => ` ${{ctx.dataset.label}}: ${{ctx.raw.toLocaleString('es')}}` }} }}
      }},
      scales: {{
        x: {{ ticks: {{ color: '#94a3b8', font: {{size: 10}} }}, grid: {{ display: false }} }},
        y: {{ ticks: {{ color: '#94a3b8', callback: v => '$'+Math.round(v/1000)+'K' }}, grid: {{ color: '#334155' }} }}
      }}
    }}
  }});
}}

// ── PROGRESS LIST ─────────────────────────────────────────────────────────────
function actualizarProgressList(datos) {{
  const sorted = [...datos].sort((a,b) => (b['% Avance']||0) - (a['% Avance']||0));
  const container = document.getElementById('progressList');
  container.innerHTML = '';
  sorted.forEach(p => {{
    const avance  = p['% Avance'] || 0;
    const estado  = p['Estado'] || '';
    const color   = colorAvance(avance, estado);
    const pctVal  = Math.round(avance * 100);
    const badgeCls = BADGE_CLASS[estado] || 'badge-noiniciado';
    container.innerHTML += `
      <div class="progress-item">
        <div class="progress-name" title="${{p['Nombre del Proyecto']}}">${{p['ID Proyecto']}} — ${{p['Nombre del Proyecto']}}</div>
        <div class="progress-bar-wrap">
          <div class="progress-bar-fill" style="width:${{pctVal}}%;background:${{color}}">
            ${{pctVal > 10 ? `<span class="progress-pct">${{pctVal}}%</span>` : ''}}
          </div>
        </div>
        ${{pctVal <= 10 ? `<span style="font-size:0.7rem;color:#94a3b8;width:28px">${{pctVal}}%</span>` : ''}}
        <div class="progress-status"><span class="badge ${{badgeCls}}">${{estado}}</span></div>
      </div>`;
  }});
}}

// ── TABLA ─────────────────────────────────────────────────────────────────────
function actualizarTabla(datos) {{
  let sorted = [...datos];
  if (sortField) {{
    sorted.sort((a,b) => {{
      let va = a[sortField], vb = b[sortField];
      if (va == null) va = sortAsc ? Infinity : -Infinity;
      if (vb == null) vb = sortAsc ? Infinity : -Infinity;
      if (typeof va === 'string') return sortAsc ? va.localeCompare(vb) : vb.localeCompare(va);
      return sortAsc ? va - vb : vb - va;
    }});
  }}
  const tbody = document.getElementById('tablaTbody');
  tbody.innerHTML = '';
  sorted.forEach(p => {{
    const avance    = p['% Avance'] || 0;
    const avancePct = Math.round(avance * 100);
    const color     = colorAvance(avance, p['Estado']);
    const variacion = p['Variación Costo'] || 0;
    const varColor  = variacion > 0 ? '#ef4444' : '#10b981';
    const varSign   = variacion > 0 ? '+' : '';
    const badgeCls  = BADGE_CLASS[p['Estado']] || 'badge-noiniciado';
    const priCls    = BADGE_PRI[p['Prioridad']] || '';

    tbody.innerHTML += `
      <tr>
        <td style="color:#94a3b8;font-family:monospace">${{p['ID Proyecto'] || '-'}}</td>
        <td style="font-weight:600">${{p['Nombre del Proyecto'] || '-'}}</td>
        <td>${{p['Departamento'] || '-'}}</td>
        <td style="color:#94a3b8">${{p['Responsable'] || '-'}}</td>
        <td style="color:#94a3b8">${{p['Fecha Fin Planificada'] || '-'}}</td>
        <td>
          <div style="display:flex;align-items:center;gap:6px">
            <div class="mini-progress"><div class="mini-fill" style="width:${{avancePct}}%;background:${{color}}"></div></div>
            <span style="font-size:0.75rem;font-weight:600">${{avancePct}}%</span>
          </div>
        </td>
        <td><span class="badge ${{badgeCls}}">${{p['Estado'] || '-'}}</span></td>
        <td><span class="badge ${{priCls}}">${{p['Prioridad'] || '-'}}</span></td>
        <td style="text-align:right">${{fmt(p['Presupuesto'])}}</td>
        <td style="text-align:right">${{fmt(p['Costo Real'])}}</td>
        <td style="text-align:right;color:${{varColor}};font-weight:600">${{varSign}}${{Math.round(variacion).toLocaleString('es')}}</td>
      </tr>`;
  }});
}}

function sortTable(field) {{
  if (sortField === field) sortAsc = !sortAsc;
  else {{ sortField = field; sortAsc = true; }}
  actualizarTabla(getDatos());
}}

// ── INICIALIZAR ───────────────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {{
  poblarFiltros();
  aplicarFiltros();
}});
</script>
</body>
</html>
"""
    return html


def main():
    print("=" * 50)
    print("  Dashboard Portafolio de Proyectos")
    print("=" * 50)

    if not os.path.exists(EXCEL_FILE):
        print(f"\n❌ ERROR: No se encontró el archivo:\n   {EXCEL_FILE}")
        input("\nPresiona Enter para salir...")
        return

    print(f"\n📂 Leyendo: {os.path.basename(EXCEL_FILE)}")
    try:
        proyectos = leer_excel()
        print(f"✅ {len(proyectos)} proyectos cargados")
    except Exception as e:
        print(f"❌ Error al leer el Excel: {e}")
        input("\nPresiona Enter para salir...")
        return

    kpis = calcular_kpis(proyectos)
    actualizado_en = datetime.now().strftime("%d/%m/%Y %H:%M")

    print(f"\n🎨 Generando dashboard...")
    html = generar_html(proyectos, kpis, actualizado_en)

    with open(HTML_FILE, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"✅ Dashboard guardado: {os.path.basename(HTML_FILE)}")
    print(f"\n📊 Resumen:")
    print(f"   Proyectos: {kpis['total']}")
    print(f"   Completados: {kpis['estados'].get('Completado', 0)}")
    print(f"   En Ejecución: {kpis['estados'].get('En Ejecución', 0)}")
    print(f"   Atrasados: {kpis['estados'].get('Atrasado', 0)}")
    print(f"   Presupuesto Total: ${kpis['total_presupuesto']:,.0f}")
    print(f"\n🌐 Abriendo dashboard en el navegador...")

    import webbrowser
    webbrowser.open(f"file:///{HTML_FILE.replace(os.sep, '/')}")
    print("\n✅ ¡Listo! El dashboard se abrió en tu navegador.")
    print("   Comparte el archivo 'dashboard.html' con tu equipo.")

    import time
    time.sleep(3)


if __name__ == "__main__":
    main()
