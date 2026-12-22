"""Genera un dashboard HTML interactivo a partir del Excel producido por el scraper de reseñas.

Uso:
    py dashboard_reputacion.py                       (toma el Excel Reputacion_Dealers_Colombia_*.xlsx más reciente de la carpeta)
    py dashboard_reputacion.py ruta\\al\\archivo.xlsx
"""
import json
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
PLOTLY_URL = 'https://cdn.jsdelivr.net/npm/plotly.js-dist-min@2.35.2/plotly.min.js'
MIN_RESENAS_RANKING = 10
MIN_RESENAS_CELDA = 5
TOP_CIUDADES_MATRIZ = 10
TITULO = 'Reputación Concesionarios | Colombia'

COORDENADAS = {
    'aguachica': (8.3084, -73.6166), 'apartado': (7.8829, -76.6258), 'armenia': (4.5339, -75.6811),
    'barrancabermeja': (7.0653, -73.8547), 'barranquilla': (10.9685, -74.7813), 'bello': (6.3373, -75.5579),
    'bogota': (4.7110, -74.0721), 'bucaramanga': (7.1193, -73.1227), 'buenaventura': (3.8801, -77.0312),
    'buga': (3.9009, -76.2978), 'cajica': (4.9186, -74.0250), 'cali': (3.4516, -76.5320),
    'cartagena': (10.3910, -75.4794), 'cartago': (4.7464, -75.9117), 'caucasia': (7.9865, -75.1932),
    'chia': (4.8616, -74.0325), 'cota': (4.8094, -74.1031), 'cucuta': (7.8939, -72.5078),
    'duitama': (5.8269, -73.0203), 'envigado': (6.1759, -75.5917), 'florencia': (1.6144, -75.6062),
    'floridablanca': (7.0622, -73.0864), 'fusagasuga': (4.3365, -74.3638), 'girardot': (4.3032, -74.8037),
    'giron': (7.0682, -73.1698), 'ibague': (4.4389, -75.2322), 'ipiales': (0.8303, -77.6444),
    'itagui': (6.1846, -75.5991), 'la ceja': (6.0306, -75.4300), 'la dorada': (5.4538, -74.6630),
    'madrid': (4.7325, -74.2642), 'manizales': (5.0703, -75.5138), 'medellin': (6.2442, -75.5812),
    'monteria': (8.7479, -75.8814), 'mosquera': (4.7059, -74.2302), 'funza': (4.7166, -74.2116),
    'neiva': (2.9273, -75.2819), 'ocana': (8.2378, -73.3561), 'palmira': (3.5394, -76.3036),
    'pasto': (1.2136, -77.2811), 'pereira': (4.8133, -75.6961), 'dosquebradas': (4.8392, -75.6672),
    'piedecuesta': (6.9869, -73.0497), 'pitalito': (1.8537, -76.0507), 'popayan': (2.4448, -76.6147),
    'riohacha': (11.5444, -72.9072), 'rionegro': (6.1551, -75.3737), 'sabaneta': (6.1515, -75.6166),
    'santa marta': (11.2408, -74.1990), 'sincelejo': (9.3047, -75.3978), 'soacha': (4.5794, -74.2168),
    'sogamoso': (5.7145, -72.9339), 'soledad': (10.9184, -74.7646), 'tulua': (4.0847, -76.1954),
    'tunja': (5.5353, -73.3678), 'valledupar': (10.4631, -73.2532), 'villa del rosario': (7.8336, -72.4740),
    'villavicencio': (4.1420, -73.6266), 'yopal': (5.3378, -72.3959), 'yumbo': (3.5823, -76.4915),
    'zipaquira': (5.0221, -74.0059), 'jamundi': (3.2610, -76.5400), 'arauca': (7.0903, -70.7617),
    'quibdo': (5.6947, -76.6611), 'san andres': (12.5847, -81.7006), 'leticia': (-4.2153, -69.9406),
    'mocoa': (1.1476, -76.6476), 'magangue': (9.2412, -74.7537), 'girardota': (6.3770, -75.4460),
    'facatativa': (4.8136, -74.3545), 'turbo': (8.0926, -76.7282), 'espinal': (4.1492, -74.8843),
    'tumaco': (1.8070, -78.7646), 'chiquinquira': (5.6175, -73.8184), 'calarca': (4.5296, -75.6435),
}


def normalizar(s):
    s = unicodedata.normalize('NFKD', str(s or '').lower())
    return re.sub(r'\s+', ' ', ''.join(c for c in s if not unicodedata.combining(c))).strip()


def coordenadas(ciudad):
    for parte in re.split(r'[/,]', str(ciudad)):
        c = COORDENADAS.get(normalizar(parte))
        if c:
            return c
    return None


def buscar_excel():
    if len(sys.argv) > 1:
        return Path(sys.argv[1]).resolve()
    archivos = sorted(BASE.glob('Reputacion_Dealers_Colombia_*.xlsx'), key=lambda p: p.stat().st_mtime, reverse=True)
    archivos = [a for a in archivos if not a.name.startswith('~$')]
    if not archivos:
        raise SystemExit('No encontré ningún Reputacion_Dealers_Colombia_*.xlsx en ' + str(BASE))
    return archivos[0]


def texto(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ''
    return str(v)


def numero(v):
    try:
        f = float(v)
        return None if pd.isna(f) else f
    except (TypeError, ValueError):
        return None


def preparar_datos(ruta):
    hojas = pd.read_excel(ruta, sheet_name=None)
    for requerida in ('Resenas Detalladas', 'Auditoria'):
        if requerida not in hojas:
            raise SystemExit(f'El Excel no tiene la hoja "{requerida}". ¿Es la salida del scraper?')
    det = hojas['Resenas Detalladas']
    aud = hojas['Auditoria']
    inciertas = int((det['Estado_Periodo'] == 'INCIERTO_LIMITE').sum())
    det = det[(det['Estado_Periodo'] == 'EN_PERIODO') & det['Estrellas'].isin([1, 2, 3, 4, 5])].copy()
    for col in ('Marca', 'Concesionario', 'Ciudad', 'Mes', 'Autor', 'Comentario', 'Fecha_Original', 'Fecha_Estimada'):
        det[col] = det[col].map(texto)
    det['Estrellas'] = det['Estrellas'].astype(int)

    def codificar(col):
        valores = sorted(det[col].unique())
        idx = {v: i for i, v in enumerate(valores)}
        return valores, [idx[v] for v in det[col]]

    marcas, c_marca = codificar('Marca')
    dealers, c_dealer = codificar('Concesionario')
    ciudades, c_ciudad = codificar('Ciudad')
    meses, c_mes = codificar('Mes')

    info_dealer = {}
    for _, r in aud.iterrows():
        info_dealer[texto(r['Concesionario'])] = {
            'marca': texto(r['Marca']), 'ciudad': texto(r['Ciudad']),
            'rating_google': numero(r.get('Rating_Google')), 'total_google': numero(r.get('Total_Resenas_Google')),
            'url': texto(r.get('URL_Encontrada')), 'estado': texto(r.get('Estado_Recuperacion')),
        }
    dealer_ciudad = det.groupby('Concesionario')['Ciudad'].first().to_dict()
    dealer_marca = det.groupby('Concesionario')['Marca'].first().to_dict()

    auditoria = []
    for _, r in aud.iterrows():
        auditoria.append({
            'marca': texto(r['Marca']), 'concesionario': texto(r['Concesionario']), 'ciudad': texto(r['Ciudad']),
            'estado': texto(r.get('Estado_Recuperacion')), 'motivo': texto(r.get('Motivo')),
            'validacion': texto(r.get('Validacion_Direccion')), 'periodo': int(numero(r.get('Resenas_Periodo')) or 0),
        })

    sin_coord = sorted({c for c in ciudades if coordenadas(c) is None})
    fechas_ejec = aud['Fecha_Ejecucion'].dropna().astype(str)
    return {
        'marcas': marcas, 'dealers': dealers, 'ciudades': ciudades, 'meses': meses,
        'filas': {
            'm': c_marca, 'd': c_dealer, 'c': c_ciudad, 'mes': c_mes, 'e': det['Estrellas'].tolist(),
            'fo': det['Fecha_Original'].tolist(), 'fe': det['Fecha_Estimada'].tolist(),
            'a': det['Autor'].tolist(), 't': det['Comentario'].tolist(),
        },
        'dealerInfo': {d: {'marca': dealer_marca.get(d, ''), 'ciudad': dealer_ciudad.get(d, ''),
                           'ratingGoogle': info_dealer.get(d, {}).get('rating_google'),
                           'url': info_dealer.get(d, {}).get('url', '')} for d in dealers},
        'coords': {c: coordenadas(c) for c in ciudades if coordenadas(c)},
        'sinCoordenadas': sin_coord,
        'auditoria': auditoria,
        'marcasAuditoria': sorted(aud['Marca'].dropna().astype(str).unique().tolist()),
        'inciertas': inciertas,
        'fechaEjecucion': fechas_ejec.max() if len(fechas_ejec) else '',
        'archivo': ruta.name,
        'generado': datetime.now().strftime('%Y-%m-%d %H:%M'),
        'config': {'minRanking': MIN_RESENAS_RANKING, 'minCelda': MIN_RESENAS_CELDA, 'topCiudades': TOP_CIUDADES_MATRIZ},
    }


PLANTILLA = r'''<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITULO__</title>
<script src="__PLOTLY__"></script>
<style>
:root{--navy:#1f2f3f;--navy2:#2b3f52;--teal:#2a8a99;--verde:#4c9a45;--verde2:#2e7d32;--rojo:#d9534f;--amarillo:#e8b923;
--gris:#8a96a3;--fondo:#eef1f4;--panel:#ffffff;--borde:#dde3e9;--texto:#1d2733;--suave:#5b6875}
*{box-sizing:border-box}
html,body{margin:0;background:var(--fondo);color:var(--texto);font-family:"Segoe UI",Roboto,Arial,sans-serif;font-size:14px}
.app{display:flex;min-height:100vh}
nav{width:120px;background:var(--navy);color:#fff;display:flex;flex-direction:column;align-items:stretch;padding:14px 8px;gap:6px;position:sticky;top:0;height:100vh}
nav .logo{font-size:11px;text-align:center;line-height:1.3;opacity:.9;padding:6px 2px 14px;border-bottom:1px solid #3b5166;margin-bottom:8px}
nav button{background:none;border:0;color:#cfd8e1;padding:10px 6px;border-radius:10px;cursor:pointer;font-size:12px;display:flex;flex-direction:column;align-items:center;gap:4px}
nav button svg{width:22px;height:22px;stroke:currentColor;fill:none;stroke-width:1.8}
nav button.activo{background:var(--teal);color:#fff}
main{flex:1;min-width:0;padding:18px 22px 40px}
header.banner{background:linear-gradient(110deg,var(--navy) 0%,var(--navy2) 70%,#2a8a99 140%);color:#fff;border-radius:12px;padding:18px 24px;display:flex;justify-content:space-between;align-items:center;gap:12px}
header.banner h1{margin:0;font-size:26px;letter-spacing:.2px}
header.banner p{margin:4px 0 0;opacity:.85}
header.banner .meta{font-size:12px;opacity:.75;text-align:right}
.filtros{display:flex;flex-wrap:wrap;gap:10px 14px;background:var(--panel);border:1px solid var(--borde);border-radius:12px;padding:12px 14px;margin:14px 0;align-items:flex-end}
.filtro{display:flex;flex-direction:column;gap:4px;min-width:150px}
.filtro label{font-size:11px;font-weight:600;color:var(--suave);text-transform:uppercase;letter-spacing:.4px}
.filtro select,.filtro input{padding:6px 8px;border:1px solid var(--borde);border-radius:8px;background:#f8fafb;font-size:13px;color:var(--texto)}
.estrellas{display:flex;gap:8px;align-items:center;padding:4px 0}
.estrellas label{font-size:13px;text-transform:none;color:var(--texto);font-weight:500;letter-spacing:0;display:flex;gap:3px;align-items:center}
button.limpiar{border:1px solid var(--borde);background:#fff;border-radius:8px;padding:7px 12px;cursor:pointer;color:var(--suave)}
.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin-bottom:14px}
.kpi{background:var(--panel);border:1px solid var(--borde);border-radius:12px;padding:14px 16px;display:flex;align-items:center;gap:14px}
.kpi svg{width:36px;height:36px;stroke:var(--navy2);fill:none;stroke-width:1.6;flex:none}
.kpi .v{font-size:28px;font-weight:700;line-height:1}
.kpi .l{color:var(--suave);font-size:12.5px;margin-top:4px}
.kpi.pos{background:#eef6ec}.kpi.pos .v{color:var(--verde2)}.kpi.pos svg{stroke:var(--verde2)}
.kpi.neg{background:#fbeeed}.kpi.neg .v{color:#b23a35}.kpi.neg svg{stroke:#b23a35}
.grid{display:grid;gap:14px}
.g2{grid-template-columns:repeat(2,minmax(0,1fr))}
.g3{grid-template-columns:1fr 1.15fr 1.1fr}
.panel{background:var(--panel);border:1px solid var(--borde);border-radius:12px;overflow:hidden;min-width:0}
.panel h3{margin:0;background:var(--navy);color:#fff;font-size:14.5px;padding:10px 14px;font-weight:600}
.panel .cuerpo{padding:10px 12px}
.plot{width:100%;height:380px}
.nota{color:var(--suave);font-size:12px;margin:6px 2px 0}
table{width:100%;border-collapse:collapse;font-size:13px}
th{background:#f1f4f7;text-align:left;padding:8px;font-size:12px;color:var(--suave);position:sticky;top:0;cursor:pointer;white-space:nowrap}
td{padding:7px 8px;border-top:1px solid #edf0f3;vertical-align:top}
#tRanking td:first-child,#tTop td:nth-child(3){min-width:170px}
.tabla{max-height:520px;overflow:auto}
.chip{display:inline-block;padding:2px 8px;border-radius:7px;font-weight:600;font-size:12px;white-space:nowrap}
.c-alto{background:#dcefd9;color:#255d22}.c-medio{background:#fbf0c9;color:#7a5b00}.c-bajo{background:#f8d9d7;color:#8e2622}.c-tq{background:#d8eef1;color:#1d6470}
.estrella{color:#e0a800;letter-spacing:1px;white-space:nowrap}
.pagina{display:none}.pagina.activa{display:block}
.paginacion{display:flex;gap:8px;align-items:center;justify-content:flex-end;padding:8px 2px}
.paginacion button{border:1px solid var(--borde);background:#fff;border-radius:6px;padding:4px 10px;cursor:pointer}
.vacio{padding:40px;text-align:center;color:var(--suave)}
.comentario{max-width:520px;white-space:pre-wrap}
@media (max-width:1100px){.g3{grid-template-columns:1fr}.g2{grid-template-columns:1fr}.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media (max-width:700px){.app{flex-direction:column}nav{width:100%;height:auto;position:static;flex-direction:row;overflow-x:auto;padding:6px}
nav .logo{display:none}nav button{min-width:84px}main{padding:12px 16px}header.banner{flex-direction:column;align-items:flex-start}
header.banner .meta{text-align:left}.kpis{grid-template-columns:1fr 1fr}.kpi .v{font-size:22px}.filtro{min-width:calc(50% - 10px)}}
</style>
</head>
<body>
<div class="app">
<nav>
  <div class="logo">Reputación<br>Concesionarios<br>Colombia</div>
  <button data-p="resumen" class="activo"><svg viewBox="0 0 24 24"><path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/></svg>Resumen</button>
  <button data-p="geo"><svg viewBox="0 0 24 24"><path d="M12 21s-7-6.2-7-11.5A7 7 0 0 1 19 9.5C19 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.5"/></svg>Geográfico</button>
  <button data-p="dealers"><svg viewBox="0 0 24 24"><path d="M3 10l9-6 9 6v10H3z"/><path d="M8 20v-5h8v5"/></svg>Concesionarios</button>
  <button data-p="sentimiento"><svg viewBox="0 0 24 24"><path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12z"/></svg>Sentimiento</button>
  <button data-p="resenas"><svg viewBox="0 0 24 24"><path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/></svg>Reseñas</button>
  <button data-p="calidad"><svg viewBox="0 0 24 24"><path d="M9 12l2 2 4-4"/><path d="M12 3l8 3v6c0 5-3.5 8-8 9-4.5-1-8-4-8-9V6z"/></svg>Cobertura</button>
</nav>
<main>
  <header class="banner">
    <div><h1>__TITULO__</h1><p id="subtitulo"></p></div>
    <div class="meta" id="meta"></div>
  </header>
  <section class="filtros">
    <div class="filtro"><label>Marca</label><select id="fMarca"></select></div>
    <div class="filtro"><label>Ciudad</label><select id="fCiudad"></select></div>
    <div class="filtro"><label>Concesionario</label><select id="fDealer"></select></div>
    <div class="filtro"><label>Mes desde</label><select id="fDesde"></select></div>
    <div class="filtro"><label>Mes hasta</label><select id="fHasta"></select></div>
    <div class="filtro"><label>Estrellas</label><div class="estrellas" id="fEstrellas"></div></div>
    <button class="limpiar" id="limpiar">Limpiar filtros</button>
  </section>
  <section class="kpis" id="kpis"></section>

  <div class="pagina activa" id="p-resumen">
    <div class="grid g2">
      <div class="panel"><h3>Calificación promedio por marca</h3><div class="cuerpo"><div class="plot" id="gMarcaRating"></div></div></div>
      <div class="panel"><h3>Distribución de sentimiento por marca</h3><div class="cuerpo"><div class="plot" id="gMarcaSent"></div></div></div>
      <div class="panel"><h3>Evolución de la reputación</h3><div class="cuerpo"><div class="plot" id="gEvolucion"></div><p class="nota">El mes es aproximado: Google muestra fechas relativas («Hace 3 meses») y el mes se estima a partir de ellas.</p></div></div>
      <div class="panel"><h3>Top concesionarios (mayor calificación)</h3><div class="cuerpo"><div class="tabla" id="tTop"></div><p class="nota" id="notaTop"></p></div></div>
    </div>
  </div>

  <div class="pagina" id="p-geo">
    <div class="grid g3">
      <div class="panel"><h3>Calificación promedio por ciudad</h3><div class="cuerpo"><div class="plot" id="gCiudadRating" style="height:520px"></div></div></div>
      <div class="panel"><h3>Volumen y calificación por ciudad</h3><div class="cuerpo"><div class="plot" id="gMapa" style="height:520px"></div><p class="nota" id="notaMapa"></p></div></div>
      <div class="panel"><h3>Matriz de reputación por marca y ciudad</h3><div class="cuerpo"><div class="plot" id="gMatriz" style="height:520px"></div><p class="nota" id="notaMatriz"></p></div></div>
    </div>
  </div>

  <div class="pagina" id="p-dealers">
    <div class="grid g2">
      <div class="panel"><h3 id="tituloRanking">Ranking de concesionarios</h3><div class="cuerpo"><div class="tabla" id="tRanking"></div><p class="nota">Haz clic en un encabezado para ordenar. «Rating Google» es la calificación histórica de la ficha; «Rating 2026» usa solo las reseñas del periodo.</p></div></div>
      <div class="panel"><h3>Volumen de reseñas vs. calificación</h3><div class="cuerpo"><div class="plot" id="gDispersion" style="height:520px"></div></div></div>
    </div>
  </div>

  <div class="pagina" id="p-sentimiento">
    <div class="grid g2">
      <div class="panel"><h3>Sentimiento general</h3><div class="cuerpo"><div class="plot" id="gDona"></div></div></div>
      <div class="panel"><h3>Distribución de estrellas</h3><div class="cuerpo"><div class="plot" id="gEstrellas"></div></div></div>
    </div>
    <div class="panel" style="margin-top:14px"><h3>Evolución mensual del sentimiento</h3><div class="cuerpo"><div class="plot" id="gSentMes"></div></div></div>
  </div>

  <div class="pagina" id="p-resenas">
    <div class="panel"><h3>Reseñas detalladas</h3><div class="cuerpo">
      <div class="filtros" style="margin:0 0 8px;border:0;padding:0">
        <div class="filtro" style="flex:1;min-width:220px"><label>Buscar en comentario o autor</label><input id="fTexto" placeholder="Ej.: entrega, taller, asesor…"></div>
        <div class="filtro"><label>Contenido</label><select id="fConTexto"><option value="">Todas</option><option value="1">Con texto</option><option value="0">Sin texto</option></select></div>
      </div>
      <div class="tabla" id="tResenas" style="max-height:640px"></div>
      <div class="paginacion" id="paginacion"></div>
    </div></div>
  </div>

  <div class="pagina" id="p-calidad">
    <div class="grid g2">
      <div class="panel"><h3>Cobertura del scraping por marca</h3><div class="cuerpo"><div class="plot" id="gCobertura"></div><p class="nota">COMPLETA: se leyeron todas las reseñas del periodo. PARCIAL: la lectura quedó incompleta. FALLIDA: no se encontró la ficha en Google Maps.</p></div></div>
      <div class="panel"><h3>Concesionarios sin datos completos</h3><div class="cuerpo"><div class="tabla" id="tFallidos"></div></div></div>
    </div>
  </div>
</main>
</div>
<script id="datos" type="application/json">__DATOS__</script>
<script>
const D = JSON.parse(document.getElementById('datos').textContent);
const F = D.filas, N = F.e.length;
const NOMBRE_MES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
const mesTxt = m => { const [a, n] = m.split('-'); return NOMBRE_MES[+n - 1] + ' ' + a; };
const fmt = (x, d = 0) => x == null || isNaN(x) ? '–' : x.toLocaleString('es-CO', {minimumFractionDigits: d, maximumFractionDigits: d});
const pct = x => x == null || isNaN(x) ? '–' : fmt(x * 100, 1) + '%';
const esc = s => String(s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
const C = {navy: '#1f2f3f', teal: '#2a8a99', verde: '#4c9a45', rojo: '#d9534f', amarillo: '#e8b923', gris: '#c4cbd3', tq: '#3a9fae'};
const colorRating = r => r >= 4.5 ? C.verde : r >= 4.3 ? C.tq : r >= 4.2 ? C.amarillo : C.rojo;
const chipRating = r => r >= 4.5 ? 'c-alto' : r >= 4.3 ? 'c-tq' : r >= 4.2 ? 'c-medio' : 'c-bajo';
const chipNeg = p => p <= 0.08 ? 'c-alto' : p <= 0.15 ? 'c-medio' : 'c-bajo';
const CONFIG = {responsive: true, displaylogo: false, modeBarButtonsToRemove: ['lasso2d', 'select2d', 'autoScale2d']};
const BASE_LAYOUT = {margin: {l: 10, r: 20, t: 10, b: 40}, paper_bgcolor: '#fff', plot_bgcolor: '#fff',
  font: {family: 'Segoe UI, Roboto, Arial, sans-serif', size: 12, color: '#1d2733'}, separators: ',.'};
const ICONOS = {
  resenas: '<svg viewBox="0 0 24 24"><path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12z"/><path d="M8.5 12h.01M12 12h.01M15.5 12h.01"/></svg>',
  estrella: '<svg viewBox="0 0 24 24"><path d="M12 3l2.8 5.8 6.2.9-4.5 4.4 1 6.2L12 17.4 6.5 20.3l1-6.2L3 9.7l6.2-.9z"/></svg>',
  pos: '<svg viewBox="0 0 24 24"><path d="M7 11v9H4v-9zM7 11l4-8a2 2 0 0 1 2 2v4h5.5a2 2 0 0 1 2 2.4l-1.3 6.4a2 2 0 0 1-2 1.6H7"/></svg>',
  neg: '<svg viewBox="0 0 24 24"><path d="M17 13V4h3v9zM17 13l-4 8a2 2 0 0 1-2-2v-4H5.5a2 2 0 0 1-2-2.4l1.3-6.4a2 2 0 0 1 2-1.6H17"/></svg>',
  dealer: '<svg viewBox="0 0 24 24"><path d="M3 10l9-6 9 6v10H3z"/><path d="M7 20v-4h10v4M8 16l1.2-3h5.6L16 16"/></svg>'
};

const sel = id => document.getElementById(id);
const estado = {marca: '', ciudad: '', dealer: '', desde: 0, hasta: D.meses.length - 1, estrellas: new Set([1, 2, 3, 4, 5]), pagina: 'resumen', pag: 0, orden: {col: 'n', dir: -1}};

function opciones(select, valores, etiqueta, todas = 'Todas') {
  const actual = select.value;
  select.innerHTML = (todas ? `<option value="">${todas}</option>` : '') + valores.map(v => `<option value="${esc(v)}">${esc(etiqueta ? etiqueta(v) : v)}</option>`).join('');
  if ([...select.options].some(o => o.value === actual)) select.value = actual;
}

function iniciarFiltros() {
  opciones(sel('fMarca'), D.marcas);
  opciones(sel('fCiudad'), D.ciudades);
  actualizarDealers();
  opciones(sel('fDesde'), D.meses.map((_, i) => i), i => mesTxt(D.meses[i]), null);
  opciones(sel('fHasta'), D.meses.map((_, i) => i), i => mesTxt(D.meses[i]), null);
  sel('fDesde').value = 0; sel('fHasta').value = D.meses.length - 1;
  sel('fEstrellas').innerHTML = [1, 2, 3, 4, 5].map(e => `<label><input type="checkbox" value="${e}" checked>${e}★</label>`).join('');
  sel('fMarca').onchange = () => { estado.marca = sel('fMarca').value; actualizarDealers(); render(); };
  sel('fCiudad').onchange = () => { estado.ciudad = sel('fCiudad').value; actualizarDealers(); render(); };
  sel('fDealer').onchange = () => { estado.dealer = sel('fDealer').value; render(); };
  sel('fDesde').onchange = () => { estado.desde = +sel('fDesde').value; render(); };
  sel('fHasta').onchange = () => { estado.hasta = +sel('fHasta').value; render(); };
  sel('fEstrellas').onchange = () => { estado.estrellas = new Set([...sel('fEstrellas').querySelectorAll('input:checked')].map(i => +i.value)); render(); };
  sel('fTexto').oninput = () => { estado.pag = 0; renderResenas(filtrar()); };
  sel('fConTexto').onchange = () => { estado.pag = 0; renderResenas(filtrar()); };
  sel('limpiar').onclick = () => {
    estado.marca = estado.ciudad = estado.dealer = ''; estado.desde = 0; estado.hasta = D.meses.length - 1;
    estado.estrellas = new Set([1, 2, 3, 4, 5]);
    sel('fMarca').value = sel('fCiudad').value = ''; actualizarDealers(); sel('fDealer').value = '';
    sel('fDesde').value = 0; sel('fHasta').value = D.meses.length - 1;
    sel('fEstrellas').querySelectorAll('input').forEach(i => i.checked = true); render();
  };
  document.querySelectorAll('nav button').forEach(b => b.onclick = () => {
    document.querySelectorAll('nav button').forEach(x => x.classList.toggle('activo', x === b));
    document.querySelectorAll('.pagina').forEach(p => p.classList.toggle('activa', p.id === 'p-' + b.dataset.p));
    estado.pagina = b.dataset.p; render();
  });
}

function actualizarDealers() {
  const m = estado.marca, c = estado.ciudad;
  const lista = D.dealers.filter(d => (!m || D.dealerInfo[d].marca === m) && (!c || D.dealerInfo[d].ciudad === c));
  opciones(sel('fDealer'), lista);
  if (!lista.includes(estado.dealer)) { estado.dealer = ''; sel('fDealer').value = ''; }
}

function filtrar() {
  const im = estado.marca ? D.marcas.indexOf(estado.marca) : -1;
  const ic = estado.ciudad ? D.ciudades.indexOf(estado.ciudad) : -1;
  const id = estado.dealer ? D.dealers.indexOf(estado.dealer) : -1;
  const desde = Math.min(estado.desde, estado.hasta), hasta = Math.max(estado.desde, estado.hasta);
  const idx = [];
  for (let i = 0; i < N; i++) {
    if (im >= 0 && F.m[i] !== im) continue;
    if (ic >= 0 && F.c[i] !== ic) continue;
    if (id >= 0 && F.d[i] !== id) continue;
    if (F.mes[i] < desde || F.mes[i] > hasta) continue;
    if (!estado.estrellas.has(F.e[i])) continue;
    idx.push(i);
  }
  return idx;
}

function agregado() { return {n: 0, suma: 0, pos: 0, neu: 0, neg: 0, est: [0, 0, 0, 0, 0]}; }
function sumar(a, i) { const e = F.e[i]; a.n++; a.suma += e; a.est[e - 1]++; if (e >= 4) a.pos++; else if (e === 3) a.neu++; else a.neg++; }
function agrupar(idx, clave) {
  const g = new Map();
  for (const i of idx) { const k = clave(i); if (!g.has(k)) g.set(k, agregado()); sumar(g.get(k), i); }
  for (const a of g.values()) { a.prom = a.n ? a.suma / a.n : null; a.pPos = a.n ? a.pos / a.n : null; a.pNeg = a.n ? a.neg / a.n : null; a.pNeu = a.n ? a.neu / a.n : null; }
  return g;
}
function total(idx) { return agrupar(idx, () => 0).get(0) || Object.assign(agregado(), {prom: null, pPos: null, pNeg: null, pNeu: null}); }

function kpi(clase, icono, valor, etiqueta) { return `<div class="kpi ${clase}">${ICONOS[icono]}<div><div class="v">${valor}</div><div class="l">${etiqueta}</div></div></div>`; }
function renderKpis(idx) {
  const t = total(idx);
  if (estado.pagina === 'dealers') {
    const dealers = agrupar(idx, i => F.d[i]);
    sel('kpis').innerHTML = kpi('', 'dealer', fmt(dealers.size), 'Concesionarios con reseñas') + kpi('', 'estrella', fmt(t.prom, 2), 'Estrellas promedio')
      + kpi('pos', 'pos', pct(t.pPos), 'Positivas (4–5★)') + kpi('neg', 'neg', pct(t.pNeg), 'Negativas (1–2★)');
  } else {
    sel('kpis').innerHTML = kpi('', 'resenas', fmt(t.n), 'Reseñas analizadas') + kpi('', 'estrella', fmt(t.prom, 2), 'Estrellas promedio')
      + kpi('pos', 'pos', pct(t.pPos), 'Positivas (4–5★)') + kpi('neg', 'neg', pct(t.pNeg), 'Negativas (1–2★)');
  }
}

function vacio(id) { Plotly.purge(id); sel(id).innerHTML = '<div class="vacio">Sin reseñas con los filtros actuales</div>'; }
function dibujar(id, trazas, layout) { if (sel(id).querySelector('.vacio')) sel(id).innerHTML = ''; return Plotly.react(id, trazas, Object.assign({}, BASE_LAYOUT, layout), CONFIG); }

function barrasRating(id, grupos, colorFijo) {
  const filas = [...grupos.entries()].filter(([, a]) => a.n).sort((a, b) => a[1].prom - b[1].prom);
  if (!filas.length) return vacio(id);
  dibujar(id, [{type: 'bar', orientation: 'h', y: filas.map(f => f[0]), x: filas.map(f => f[1].prom),
    marker: {color: colorFijo ? filas.map(() => colorFijo) : filas.map(f => colorRating(f[1].prom))},
    text: filas.map(f => fmt(f[1].prom, 2)), textposition: 'inside', insidetextanchor: 'end', textfont: {color: '#fff', size: 12},
    customdata: filas.map(f => f[1].n), hovertemplate: '<b>%{y}</b><br>%{x:.2f} ★ · %{customdata:,} reseñas<extra></extra>'}],
    {margin: {l: 120, r: 20, t: 10, b: 40}, xaxis: {range: [Math.min(3, ...filas.map(f => f[1].prom)) - 0.1, 5], title: {text: 'Estrellas promedio'}, gridcolor: '#eef1f4'},
     yaxis: {automargin: true}, bargap: 0.25});
}

function sentimientoApilado(id, grupos) {
  const filas = [...grupos.entries()].filter(([, a]) => a.n).sort((a, b) => a[1].pPos - b[1].pPos);
  if (!filas.length) return vacio(id);
  const traza = (nombre, campo, color) => ({type: 'bar', orientation: 'h', name: nombre, y: filas.map(f => f[0]), x: filas.map(f => f[1][campo] * 100),
    marker: {color}, text: filas.map(f => f[1][campo] >= 0.05 ? Math.round(f[1][campo] * 100) + '%' : ''), textposition: 'inside', insidetextanchor: 'middle',
    textfont: {color: '#fff'}, hovertemplate: '<b>%{y}</b><br>' + nombre + ': %{x:.1f}%<extra></extra>'});
  dibujar(id, [traza('Positivo (4–5★)', 'pPos', C.verde), traza('Neutral (3★)', 'pNeu', C.amarillo), traza('Negativo (1–2★)', 'pNeg', C.rojo)],
    {barmode: 'stack', margin: {l: 120, r: 20, t: 30, b: 40}, xaxis: {range: [0, 100], ticksuffix: '%', title: {text: 'Porcentaje de reseñas'}},
     yaxis: {automargin: true}, legend: {orientation: 'h', y: 1.08, x: 0, traceorder: 'normal'}, bargap: 0.25});
}

function porMes(idx) {
  const g = agrupar(idx, i => F.mes[i]);
  const meses = [...g.keys()].sort((a, b) => a - b);
  return {x: meses.map(m => mesTxt(D.meses[m])), a: meses.map(m => g.get(m))};
}

function renderResumen(idx) {
  barrasRating('gMarcaRating', agrupar(idx, i => D.marcas[F.m[i]]), C.teal);
  sentimientoApilado('gMarcaSent', agrupar(idx, i => D.marcas[F.m[i]]));
  const s = porMes(idx);
  if (!s.x.length) vacio('gEvolucion');
  else dibujar('gEvolucion', [
    {type: 'scatter', mode: 'lines+markers+text', name: 'Estrellas promedio', x: s.x, y: s.a.map(a => a.prom), line: {color: C.teal, width: 3},
     text: s.a.map(a => fmt(a.prom, 2)), textposition: 'top center', hovertemplate: '%{x}: %{y:.2f} ★<extra></extra>'},
    {type: 'scatter', mode: 'lines+markers+text', name: '% Positivas', x: s.x, y: s.a.map(a => a.pPos * 100), yaxis: 'y2', line: {color: C.navy, width: 3},
     text: s.a.map(a => Math.round(a.pPos * 100) + '%'), textposition: 'bottom center', hovertemplate: '%{x}: %{y:.1f}% positivas<extra></extra>'}],
    {margin: {l: 50, r: 50, t: 30, b: 40}, legend: {orientation: 'h', y: 1.1, x: 0},
     yaxis: {title: {text: 'Estrellas promedio'}, range: [Math.min(3, ...s.a.map(a => a.prom)) - 0.2, 5.1], gridcolor: '#eef1f4'},
     yaxis2: {title: {text: '% Positivas'}, overlaying: 'y', side: 'right', range: [Math.min(50, ...s.a.map(a => a.pPos * 100)) - 10, 105], ticksuffix: '%', showgrid: false}});
  const dealers = [...agrupar(idx, i => F.d[i]).entries()].filter(([, a]) => a.n >= D.config.minRanking)
    .sort((a, b) => b[1].prom - a[1].prom || b[1].n - a[1].n).slice(0, 10);
  sel('notaTop').textContent = `Solo concesionarios con al menos ${D.config.minRanking} reseñas en el periodo filtrado.`;
  sel('tTop').innerHTML = dealers.length ? `<table><thead><tr><th>#</th><th>Marca</th><th>Concesionario</th><th>Ciudad</th><th>Reseñas</th><th>Estrellas</th><th>% Positivas</th><th>% Negativas</th></tr></thead><tbody>`
    + dealers.map(([d, a], k) => `<tr><td>${k + 1}</td><td>${esc(D.dealerInfo[D.dealers[d]].marca)}</td><td>${esc(D.dealers[d])}</td><td>${esc(D.dealerInfo[D.dealers[d]].ciudad)}</td><td>${fmt(a.n)}</td>`
      + `<td><span class="chip ${chipRating(a.prom)}">${fmt(a.prom, 2)} ★</span></td><td>${pct(a.pPos)}</td><td><span class="chip ${chipNeg(a.pNeg)}">${pct(a.pNeg)}</span></td></tr>`).join('') + '</tbody></table>'
    : '<div class="vacio">Ningún concesionario alcanza el mínimo de reseñas con estos filtros</div>';
}

function renderGeo(idx) {
  const porCiudad = agrupar(idx, i => D.ciudades[F.c[i]]);
  const topVol = [...porCiudad.entries()].sort((a, b) => b[1].n - a[1].n).slice(0, 20);
  barrasRating('gCiudadRating', new Map(topVol));
  const enMapa = [...porCiudad.entries()].filter(([c]) => D.coords[c]);
  if (!enMapa.length) vacio('gMapa');
  else {
    const maxN = Math.max(...enMapa.map(([, a]) => a.n));
    const lat = enMapa.map(([c]) => D.coords[c][0]), lon = enMapa.map(([c]) => D.coords[c][1]);
    const texto = enMapa.map(([c, a]) => `<b>${c}</b><br>${fmt(a.n)} reseñas<br>${fmt(a.prom, 2)} ★ · ${pct(a.pNeg)} negativas`);
    const marker = {size: enMapa.map(([, a]) => 8 + 42 * Math.sqrt(a.n / maxN)), color: enMapa.map(([, a]) => colorRating(a.prom)), line: {color: '#fff', width: 1}, opacity: 0.85};
    const etiquetas = enMapa.map(([c, a]) => a.n >= maxN * 0.08 ? c : '');
    const sinFondo = () => dibujar('gMapa', [{type: 'scatter', mode: 'markers+text', x: lon, y: lat, text: etiquetas, textposition: 'middle right',
      hovertext: texto, hoverinfo: 'text', marker}], {margin: {l: 40, r: 10, t: 10, b: 30},
      xaxis: {range: [-80, -66.5], title: {text: 'Longitud'}, gridcolor: '#eef1f4', zeroline: false},
      yaxis: {range: [-4.5, 12.8], title: {text: 'Latitud'}, gridcolor: '#eef1f4', zeroline: false, scaleanchor: 'x'}});
    if (window.__mapaSinFondo) sinFondo();
    else Promise.resolve(dibujar('gMapa', [{type: 'scattergeo', lat, lon, text: etiquetas, textposition: 'middle right', hovertext: texto, hoverinfo: 'text',
      mode: 'markers+text', textfont: {size: 11, color: '#41505e'}, marker}],
      {margin: {l: 0, r: 0, t: 0, b: 0}, geo: {scope: 'south america', resolution: 50, projection: {type: 'mercator'},
        lonaxis: {range: [-80, -66.5]}, lataxis: {range: [-4.5, 12.8]}, showland: true, landcolor: '#eef1f4', showcountries: true,
        countrycolor: '#aab4bf', showocean: true, oceancolor: '#f7fafc', showlakes: false, coastlinecolor: '#aab4bf', bgcolor: '#fff'}}))
      .catch(() => { window.__mapaSinFondo = true; Plotly.purge('gMapa'); sinFondo();
        sel('notaMapa').textContent += ' (No se pudo descargar el contorno del mapa; se muestran las ciudades sobre coordenadas.)'; });
  }
  const fuera = [...porCiudad.keys()].filter(c => !D.coords[c]);
  sel('notaMapa').textContent = 'Tamaño = volumen de reseñas · Color = calificación (verde ≥ 4,5 · turquesa 4,3–4,49 · amarillo 4,2–4,29 · rojo < 4,2).'
    + (fuera.length ? ' Sin coordenadas: ' + fuera.join(', ') + '.' : '');
  const ciudades = topVol.slice(0, D.config.topCiudades).map(([c]) => c);
  const marcas = [...agrupar(idx, i => D.marcas[F.m[i]]).entries()].sort((a, b) => b[1].n - a[1].n).map(([m]) => m);
  const celda = agrupar(idx, i => D.ciudades[F.c[i]] + '|' + D.marcas[F.m[i]]);
  if (!ciudades.length || !marcas.length) vacio('gMatriz');
  else {
    const z = ciudades.map(c => marcas.map(m => { const a = celda.get(c + '|' + m); return a && a.n >= D.config.minCelda ? a.prom : null; }));
    const n = ciudades.map(c => marcas.map(m => { const a = celda.get(c + '|' + m); return a ? a.n : 0; }));
    dibujar('gMatriz', [{type: 'heatmap', z, x: marcas, y: ciudades, customdata: n, zmin: 3.8, zmax: 5,
      colorscale: [[0, '#e07b6b'], [0.33, '#f2d36b'], [0.6, '#a9cf7c'], [1, '#2e7d32']],
      text: z.map(f => f.map(v => v == null ? '' : v.toFixed(1))), texttemplate: '%{text}', textfont: {size: 12},
      hovertemplate: '<b>%{y} · %{x}</b><br>%{z:.2f} ★ · %{customdata} reseñas<extra></extra>', xgap: 2, ygap: 2,
      colorbar: {title: {text: '★'}, thickness: 12}}],
      {margin: {l: 110, r: 10, t: 80, b: 20}, yaxis: {autorange: 'reversed', automargin: true}, xaxis: {side: 'top', tickangle: -40, automargin: true}});
  }
  sel('notaMatriz').textContent = `Las ${D.config.topCiudades} ciudades con más reseñas. Celdas vacías: menos de ${D.config.minCelda} reseñas.`;
}

function renderDealers(idx) {
  const g = agrupar(idx, i => F.d[i]);
  let filas = [...g.entries()].map(([d, a]) => ({nombre: D.dealers[d], marca: D.dealerInfo[D.dealers[d]].marca, ciudad: D.dealerInfo[D.dealers[d]].ciudad,
    rg: D.dealerInfo[D.dealers[d]].ratingGoogle, url: D.dealerInfo[D.dealers[d]].url, n: a.n, prom: a.prom, pPos: a.pPos, pNeg: a.pNeg}));
  sel('tituloRanking').textContent = 'Ranking de concesionarios' + (estado.marca ? ' ' + estado.marca : '');
  const o = estado.orden;
  filas.sort((a, b) => { const x = a[o.col], y = b[o.col]; return (typeof x === 'string' ? x.localeCompare(y) : (x ?? -1) - (y ?? -1)) * o.dir; });
  const cols = [['nombre', 'Concesionario'], ['marca', 'Marca'], ['ciudad', 'Ciudad'], ['prom', 'Rating 2026'], ['n', 'Reseñas'], ['pPos', '% Pos.'], ['pNeg', '% Neg.'], ['rg', 'Rating Google']];
  sel('tRanking').innerHTML = filas.length ? '<table><thead><tr>' + cols.map(([k, t]) => `<th data-k="${k}">${t}${o.col === k ? (o.dir > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('') + '</tr></thead><tbody>'
    + filas.map(f => `<tr><td>${f.url ? `<a href="${esc(f.url)}" target="_blank" rel="noopener">${esc(f.nombre)}</a>` : esc(f.nombre)}</td><td>${esc(f.marca)}</td><td>${esc(f.ciudad)}</td>`
      + `<td><span class="chip ${chipRating(f.prom)}">${fmt(f.prom, 2)} ★</span></td><td>${fmt(f.n)}</td><td>${pct(f.pPos)}</td>`
      + `<td><span class="chip ${chipNeg(f.pNeg)}">${pct(f.pNeg)}</span></td><td>${f.rg == null ? '–' : fmt(f.rg, 1) + ' ★'}</td></tr>`).join('') + '</tbody></table>'
    : '<div class="vacio">Sin reseñas con los filtros actuales</div>';
  sel('tRanking').querySelectorAll('th').forEach(th => th.onclick = () => {
    const k = th.dataset.k; estado.orden = {col: k, dir: estado.orden.col === k ? -estado.orden.dir : (['nombre', 'marca', 'ciudad'].includes(k) ? 1 : -1)}; renderDealers(idx);
  });
  if (!filas.length) return vacio('gDispersion');
  const etiquetas = new Set([...filas].sort((a, b) => b.n - a.n).slice(0, 4).map(f => f.nombre)
    .concat([...filas].filter(f => f.n >= D.config.minRanking).sort((a, b) => a.prom - b.prom).slice(0, 2).map(f => f.nombre)));
  const ticks = [1, 2, 5, 10, 20, 50, 100, 200, 500, 1000, 2000, 5000].filter(t => t <= Math.max(...filas.map(f => f.n)) * 2);
  dibujar('gDispersion', [{type: 'scatter', mode: 'markers+text', x: filas.map(f => f.n), y: filas.map(f => f.prom),
    text: filas.map(f => etiquetas.has(f.nombre) ? f.nombre : ''), textposition: 'top center', textfont: {size: 10, color: '#41505e'},
    customdata: filas.map(f => [f.nombre, f.ciudad, pct(f.pNeg)]),
    hovertemplate: '<b>%{customdata[0]}</b><br>%{customdata[1]}<br>%{x:,} reseñas · %{y:.2f} ★ · %{customdata[2]} negativas<extra></extra>',
    marker: {size: 10, color: filas.map(f => colorRating(f.prom)), line: {color: '#fff', width: 1}, opacity: 0.85}, cliponaxis: false}],
    {margin: {l: 60, r: 60, t: 20, b: 50}, xaxis: {title: {text: 'Número de reseñas (escala logarítmica)'}, type: 'log', tickvals: ticks, ticktext: ticks.map(t => fmt(t)), gridcolor: '#eef1f4'},
     yaxis: {title: {text: 'Calificación (estrellas)'}, gridcolor: '#eef1f4'}, showlegend: false});
}

function renderSentimiento(idx) {
  const t = total(idx);
  if (!t.n) { vacio('gDona'); vacio('gEstrellas'); vacio('gSentMes'); return; }
  dibujar('gDona', [{type: 'pie', hole: 0.62, sort: false, direction: 'clockwise', labels: ['Positivo (4–5★)', 'Neutral (3★)', 'Negativo (1–2★)'],
    values: [t.pos, t.neu, t.neg], marker: {colors: [C.verde, C.amarillo, C.rojo]}, textinfo: 'percent', texttemplate: '%{percent:.1%}',
    hovertemplate: '%{label}: %{value:,} reseñas (%{percent:.1%})<extra></extra>'}],
    {margin: {l: 10, r: 10, t: 10, b: 10}, legend: {orientation: 'v', x: 1, y: 0.5},
     annotations: [{text: `<b>${fmt(t.n)}</b><br>reseñas`, showarrow: false, font: {size: 18}}]});
  dibujar('gEstrellas', [{type: 'bar', x: ['1★', '2★', '3★', '4★', '5★'], y: t.est, marker: {color: [C.rojo, C.rojo, C.amarillo, C.verde, C.verde]},
    text: t.est.map(v => fmt(v)), textposition: 'outside', hovertemplate: '%{x}: %{y:,} reseñas<extra></extra>', cliponaxis: false}],
    {margin: {l: 60, r: 20, t: 30, b: 40}, yaxis: {title: {text: 'Número de reseñas'}, gridcolor: '#eef1f4'}});
  const s = porMes(idx);
  dibujar('gSentMes', [
    {type: 'scatter', mode: 'lines+markers+text', name: '% Positivo', x: s.x, y: s.a.map(a => a.pPos * 100), line: {color: C.verde, width: 3},
     text: s.a.map(a => Math.round(a.pPos * 100) + '%'), textposition: 'top center', customdata: s.a.map(a => a.n), hovertemplate: '%{x}: %{y:.1f}% (%{customdata:,} reseñas)<extra></extra>'},
    {type: 'scatter', mode: 'lines+markers+text', name: '% Negativo', x: s.x, y: s.a.map(a => a.pNeg * 100), line: {color: C.rojo, width: 3},
     text: s.a.map(a => Math.round(a.pNeg * 100) + '%'), textposition: 'top center', hovertemplate: '%{x}: %{y:.1f}%<extra></extra>'}],
    {margin: {l: 60, r: 20, t: 30, b: 40}, yaxis: {range: [0, 105], ticksuffix: '%', title: {text: 'Porcentaje de reseñas'}, gridcolor: '#eef1f4'},
     legend: {orientation: 'h', y: 1.12, x: 0}});
}

const POR_PAGINA = 100;
function renderResenas(idx) {
  const q = sel('fTexto').value.trim().toLowerCase(), ct = sel('fConTexto').value;
  const filas = idx.filter(i => (!ct || (ct === '1') === (F.t[i] !== '')) && (!q || F.t[i].toLowerCase().includes(q) || F.a[i].toLowerCase().includes(q)));
  filas.sort((a, b) => (F.fe[b] || '').localeCompare(F.fe[a] || ''));
  const paginas = Math.max(1, Math.ceil(filas.length / POR_PAGINA));
  estado.pag = Math.min(estado.pag, paginas - 1);
  const trozo = filas.slice(estado.pag * POR_PAGINA, (estado.pag + 1) * POR_PAGINA);
  sel('tResenas').innerHTML = trozo.length ? '<table><thead><tr><th>Fecha (Google)</th><th>Mes est.</th><th>Marca</th><th>Concesionario</th><th>Ciudad</th><th>Estrellas</th><th>Autor</th><th>Comentario</th></tr></thead><tbody>'
    + trozo.map(i => `<tr><td>${esc(F.fo[i])}</td><td>${mesTxt(D.meses[F.mes[i]])}</td><td>${esc(D.marcas[F.m[i]])}</td><td>${esc(D.dealers[F.d[i]])}</td><td>${esc(D.ciudades[F.c[i]])}</td>`
      + `<td class="estrella">${'★'.repeat(F.e[i])}${'☆'.repeat(5 - F.e[i])}</td><td>${esc(F.a[i])}</td><td class="comentario">${F.t[i] ? esc(F.t[i]) : '<i style="color:#8a96a3">(sin texto)</i>'}</td></tr>`).join('') + '</tbody></table>'
    : '<div class="vacio">Sin reseñas con los filtros actuales</div>';
  sel('paginacion').innerHTML = `<span>${fmt(filas.length)} reseñas · página ${estado.pag + 1} de ${paginas}</span><button id="ant" ${estado.pag ? '' : 'disabled'}>‹ Anterior</button><button id="sig" ${estado.pag < paginas - 1 ? '' : 'disabled'}>Siguiente ›</button>`;
  sel('ant').onclick = () => { estado.pag--; renderResenas(idx); };
  sel('sig').onclick = () => { estado.pag++; renderResenas(idx); };
}

function renderCalidad() {
  const filtro = a => (!estado.marca || a.marca === estado.marca) && (!estado.ciudad || a.ciudad === estado.ciudad);
  const aud = D.auditoria.filter(filtro);
  const marcas = [...new Set(aud.map(a => a.marca))].sort();
  const cuenta = e => marcas.map(m => aud.filter(a => a.marca === m && a.estado === e).length);
  if (!aud.length) vacio('gCobertura');
  else dibujar('gCobertura', [['COMPLETA', C.verde], ['PARCIAL', C.amarillo], ['FALLIDA', C.rojo]].map(([e, col]) => ({type: 'bar', orientation: 'h', name: e, y: marcas, x: cuenta(e),
    marker: {color: col}, text: cuenta(e).map(v => v || ''), textposition: 'inside', textfont: {color: '#fff'}, hovertemplate: '%{y} · ' + e + ': %{x}<extra></extra>'})),
    {barmode: 'stack', margin: {l: 90, r: 20, t: 30, b: 40}, legend: {orientation: 'h', y: 1.1, x: 0}, xaxis: {title: {text: 'Concesionarios'}}, yaxis: {automargin: true, autorange: 'reversed'}});
  const malos = aud.filter(a => a.estado !== 'COMPLETA');
  sel('tFallidos').innerHTML = malos.length ? '<table><thead><tr><th>Marca</th><th>Concesionario</th><th>Ciudad</th><th>Estado</th><th>Motivo</th></tr></thead><tbody>'
    + malos.map(a => `<tr><td>${esc(a.marca)}</td><td>${esc(a.concesionario)}</td><td>${esc(a.ciudad)}</td><td><span class="chip ${a.estado === 'PARCIAL' ? 'c-medio' : 'c-bajo'}">${esc(a.estado)}</span></td><td>${esc(a.motivo)}</td></tr>`).join('') + '</tbody></table>'
    : '<div class="vacio">Todos los concesionarios tienen datos completos</div>';
}

function render() {
  const idx = filtrar();
  renderKpis(idx);
  if (estado.pagina === 'resumen') renderResumen(idx);
  else if (estado.pagina === 'geo') renderGeo(idx);
  else if (estado.pagina === 'dealers') renderDealers(idx);
  else if (estado.pagina === 'sentimiento') renderSentimiento(idx);
  else if (estado.pagina === 'resenas') { estado.pag = 0; renderResenas(idx); }
  else renderCalidad();
}

function cabecera() {
  const completos = D.auditoria.filter(a => a.estado === 'COMPLETA').length;
  const sinDatos = D.marcasAuditoria.filter(m => !D.marcas.includes(m));
  sel('subtitulo').textContent = `Reseñas de Google Maps · ${mesTxt(D.meses[0])} – ${mesTxt(D.meses[D.meses.length - 1])} · ${fmt(N)} reseñas de ${fmt(D.dealers.length)} concesionarios`;
  sel('meta').innerHTML = `Datos extraídos: ${esc(D.fechaEjecucion)}<br>Cobertura: ${completos} de ${D.auditoria.length} concesionarios completos`
    + `<br>${fmt(D.inciertas)} reseñas en el límite del 1 de enero excluidas` + (sinDatos.length ? `<br>Sin reseñas en el periodo: ${esc(sinDatos.join(', '))}` : '');
}

if (typeof Plotly === 'undefined') {
  document.querySelector('main').insertAdjacentHTML('afterbegin', '<div class="vacio" style="background:#fbeeed;border-radius:10px;margin-bottom:12px">No se pudo cargar la librería de gráficas (Plotly). Abre el archivo con conexión a internet.</div>');
} else { cabecera(); iniciarFiltros(); render(); }
window.addEventListener('resize', () => document.querySelectorAll('.pagina.activa .plot').forEach(p => { if (p.data) Plotly.Plots.resize(p); }));
</script>
</body>
</html>
'''


def generar_html(datos):
    datos_json = json.dumps(datos, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
    return (PLANTILLA.replace('__TITULO__', TITULO).replace('__PLOTLY__', PLOTLY_URL).replace('__DATOS__', datos_json))


def main():
    ruta = buscar_excel()
    print('Leyendo:', ruta)
    datos = preparar_datos(ruta)
    salida = ruta.with_name('Dashboard_' + ruta.stem + '.html')
    salida.write_text(generar_html(datos), encoding='utf-8')
    print(f"Reseñas en el periodo: {len(datos['filas']['e']):,} | Concesionarios con reseñas: {len(datos['dealers'])} | Ciudades: {len(datos['ciudades'])}")
    if datos['sinCoordenadas']:
        print('Ciudades sin coordenadas (no aparecen en el mapa):', ', '.join(datos['sinCoordenadas']))
    print(f'Dashboard generado: {salida} ({salida.stat().st_size / 1024 / 1024:.1f} MB)')


if __name__ == '__main__':
    if sys.version_info < (3, 9):
        raise SystemExit('Se requiere Python 3.9 o superior')
    main()
