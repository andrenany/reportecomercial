# -*- coding: utf-8 -*-
"""
Replica la página Power BI «Resumen Cantidad» (solo lectura).

No modifica el .pbix. Lee el modelo ya importado en Dashboard ADL Diagnostic.pbix.

Filtros de UI: empresa, sede, unidad, calendario (año/mes), programa, técnica acortada.
Cantidad = medida Power BI «Cantidad de análisis ACT». No usa fac_n_analisis.
"""
from __future__ import annotations

import json
import logging
import re
from collections import defaultdict
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pandas as pd

from chart_tools import CSS_CHART_TOOLS, JS_CHART_TOOLS, panel_chart

logging.getLogger("prophet").setLevel(logging.ERROR)
logging.getLogger("cmdstanpy").setLevel(logging.ERROR)

BASE_DIR = Path(__file__).resolve().parent
OUT_HTML = BASE_DIR / "resumen_cantidad.html"
PBIX_PATH = Path(r"c:\Users\jpaillaguala\Escritorio\ADL\PowerBI\Dashboard ADL Diagnostic.pbix")
CULTIVOS_SIN_ANTIBIOGRAMA = frozenset({
    "Cultivo agua dulce",
    "Cultivo especial para hongos",
    "Cultivo especial Renibacterium salmoninarum",
    "Cultivo especial Piscirickettsia salmonis",
    "Cultivo agua dulce (SHIEH)",
    "Cultivo agua mar",
    "Cultivo bacteriano",
})
CIM_SIN_ANTIBIOGRAMA = frozenset({
    "CIM Piscirickettsia salmonis",
    "CIM y CBM",
    "Identificación bacteriana mediante PCR",
})
RECUENTOS_SIN_ANTIBIOGRAMA = frozenset({
    "Recuento bácteriológico de superficie",
    "Recuento Microbiológico Agua de Mar",
    "Recuento Microbiológico Agua Dulce",
    "Recuento Tenacibaculum",
})
TECNICAS_CHECK_PLACAS = CULTIVOS_SIN_ANTIBIOGRAMA | CIM_SIN_ANTIBIOGRAMA | RECUENTOS_SIN_ANTIBIOGRAMA

MES_NOM = [
    "", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]

REGLAS_HTML = """
  <section class="rules-full" id="reglas-cantidad">
    <div class="panel rules-box" style="margin-top:16px">
      <h3>Reglas de Resumen cantidad</h3>
      <p class="desc" style="margin:0 0 8px">Criterios de esta página. Réplica de Power BI «Resumen Cantidad»; el archivo .pbix no se modifica.</p>
      <h4>De dónde salen los datos</h4>
      <ul>
        <li>Modelo del archivo <code>Dashboard ADL Diagnostic.pbix</code> (tablas Datos Biología Molecular, Datos Bacteriología y Datos Recepción). El archivo no se modifica.</li>
        <li>Esas tablas son las que usa la medida. No se usa <code>fac_n_analisis</code> ni el estado de la factura.</li>
        <li>Fecha de calendario = <code>F.Recepción</code>. Serie desde 2017. La técnica en blanco no entra.</li>
      </ul>
      <h4>Cómo se cuenta un análisis</h4>
      <ul>
        <li>Se usa la medida <strong>Cantidad de análisis ACT</strong>, sumando las mismas partes que el DAX.</li>
        <li><strong>Biología molecular:</strong> una unidad por cada fila con técnica. <strong>ATBPlex:</strong> la suma de pooles de recepción.</li>
        <li><strong>Bacteriología:</strong> la suma de placas. Cultivos, CIM, identificación bacteriana por PCR y recuentos suman además la cantidad de recepción cuando Check Placas = 1.</li>
        <li><strong>Microscopía, cultivo celular y derivaciones</strong> (histopatología ya va dentro de derivaciones): la cantidad de recepción de esa sección.</li>
        <li>No entran costo operativo, anatomía patológica, I+D, proteómica, ATL ni PVE.</li>
        <li>Periodo actual = filtros de calendario (año/mes) + empresa + sede + unidad + programa + técnica acortada.</li>
        <li>Periodo anterior = mismos meses, un año antes. Si no eliges mes y el año actual llega p. ej. hasta septiembre, el anterior es enero–septiembre del año previo (no el año completo).</li>
        <li>El gráfico <strong>Misma fecha y año cerrado</strong> usa el día de recepción. La fecha de corte es hoy si el año mirado es el año en curso; si el año ya terminó, el corte es el 31 de diciembre. Compara el periodo actual hasta esa fecha, el año anterior hasta la misma fecha, y el año anterior cerrado completo.</li>
        <li>Si hay meses elegidos, el corte por día aplica solo dentro de esos meses. El año cerrado, en ese caso, suma esos mismos meses del año anterior completos.</li>
        <li>Variación = actual − anterior. % variación = variación / anterior.</li>
        <li>El gráfico <strong>Por año</strong> no usa el filtro de calendario; sí empresa, sede, unidad, programa y técnica acortada.</li>
        <li>Si el calendario cubre más de un año, las tablas Excel de meses incluyen el año en cada fila (p. ej. Enero 2025, Enero 2026).</li>
      </ul>
      <h4>Filtros de esta página</h4>
      <ul>
        <li><strong>Empresa</strong> ← E.Facturar.</li>
        <li><strong>Sede</strong> ← Sede (Puerto Montt, Aysén, Villarrica…).</li>
        <li><strong>Unidad</strong> ← sección de la medida. Histopatología se muestra como Derivaciones.</li>
        <li><strong>Calendario</strong> ← año y mes de F.Recepción. Vacío = todos.</li>
        <li><strong>Programa</strong> ← nombre de programa (en molecular y bacteriología, a partir de la sigla).</li>
        <li><strong>Técnica (acortada)</strong> ← técnica sin el prefijo RT-PCR / PCR. Ej.: <em>RT-PCR ISAV</em> → <em>ISAV</em>.</li>
        <li>Multi-selección: vacío = todos los valores (salvo las exclusiones fijas de abajo).</li>
      </ul>
    </div>
    <div class="rules-grid">
      <div class="panel rules-box" style="margin:0">
        <h3>Empresas que se excluyen siempre</h3>
        <p class="desc">Filtro de página del BI sobre E.Facturar (no aparecen en filtros ni gráficos).</p>
        <ul>
          <li><code>ADL Diagnostic Chile Ltda.</code></li>
          <li><code>ADL Diagnostic Chile SpA</code></li>
        </ul>
        <p class="desc" style="margin-top:10px">Se excluye toda empresa cuyo nombre contiene «ADL Diagnostic».</p>
      </div>
      <div class="panel rules-box" style="margin:0">
        <h3>Qué entra en la cantidad</h3>
        <ul>
          <li><strong>Biología molecular:</strong> cada resultado con técnica, más los pooles de ATBPlex.</li>
          <li><strong>Bacteriología:</strong> placas, más cantidad de recepción en cultivos, CIM, identificación y recuentos cuando Check Placas = 1.</li>
          <li><strong>Microscopía</strong> y <strong>cultivo celular:</strong> cantidad de recepción de la sección.</li>
          <li><strong>Derivaciones:</strong> cantidad de recepción de la sección (incluye histopatología).</li>
          <li>Quedan fuera: costo operativo, anatomía patológica/GEM, investigación y desarrollo, laboratorio I+D, proteómica, ATL y PVE.</li>
        </ul>
      </div>
    </div>
    <div class="panel rules-box">
      <h3>Técnicas ELF que se excluyen siempre</h3>
      <p class="desc">Misma lista del filtro de página del BI sobre Técnica. Aquí se excluye cualquier técnica cuyo nombre contiene ELF, lo que cubre estos nombres:</p>
      <ul class="cols">
        <li>RT-PCR ELF</li>
        <li>RT-PCR ELF (BKD, IPNV)</li>
        <li>RT-PCR ELF (ISAV)</li>
        <li>RT-PCR ELF (Multiplex)</li>
        <li>RT-PCR ELF Alphavirus</li>
        <li>RT-PCR ELF Corazón-Músculo esquelético</li>
        <li>RT-PCR ELF PMCV</li>
        <li>RT-PCR ELF Riñón</li>
        <li>RT-PCR ELF Riñón anterior</li>
        <li>RT-PCR ELF Riñón IPNV</li>
        <li>RT-PCR ELF Riñón medio</li>
        <li>RT-PCR ELF Riñón posterior</li>
        <li>RT-PCR ELF Riñón-Branquia-Corazón</li>
        <li>RT-PCR ELF Riñón-Corazón</li>
        <li>RT-PCR ELF Sangre</li>
        <li>RT-PCR Multiplex (BKD-IPNV+Elf)</li>
        <li>RT-PCR Multiplex (ISAV-BKD-IPNV+Elf)</li>
        <li>RT-PCR-ELF</li>
        <li>RT-PCR-ELF (BKD, IPNV)</li>
        <li>RT-PCR-ELF (ISAV)</li>
        <li>RT-PCR-ELF Corazón-Músculo esquelético</li>
        <li>RT-PCR-ELF Riñón</li>
        <li>RT-PCR-ELF Riñón IPNV</li>
        <li>RT-PCR-ELF Riñón-Corazón</li>
        <li>RT-PCR-ELF Sangre</li>
        <li>RT-PCR-ELF Riñón-Branquia-Corazón</li>
      </ul>
    </div>
    <div class="panel rules-box">
      <h3>Gráficos, Excel y actualización</h3>
      <ul>
        <li>Gráficos de análisis: misma fecha vs año cerrado; por año; técnica vs periodo anterior (top 20); empresa vs periodo anterior (top 15); por mes; por sede; por sede y mes; por programa.</li>
        <li>Doble clic en un gráfico lo abre ampliado, con números más grandes. El gráfico de la página se queda en su lugar. En el ampliado también están Tabla, Copiar y Excel. La X, Escape o un clic fuera lo cierra.</li>
        <li>Bajo estas reglas: ELF por sede y ELF por sede×mes. Entran técnicas cuyo nombre contiene ELF, <strong>excepto</strong> las Multiplex.</li>
        <li>Hoja <strong>Proyección</strong>: algoritmo Prophet (Meta) sobre la serie mensual sin ELF ni empresas ADL. Filtros por sede y programa. Vacío = modelo del total; con selección = modelo de esa corte (si hay varios, se suman).</li>
        <li>Cada gráfico: vista tabla, copiar y descargar Excel. El botón verde baja todas las tablas visibles de análisis (incluye ELF).</li>
        <li>Para refrescar datos y reproyectar: <code>python generar_resumen_cantidad.py</code> (lee el .pbix, no lo modifica).</li>
      </ul>
    </div>
  </section>
"""


def serializar(valor):
    if valor is None:
        return None
    if isinstance(valor, Decimal):
        return float(valor)
    if isinstance(valor, datetime):
        return valor.strftime("%Y-%m-%d")
    if isinstance(valor, str):
        return valor.strip()
    return valor


def nz(valor, vacio):
    if valor is None:
        return vacio
    texto = str(valor).strip()
    return texto or vacio


def internar(listas: dict[str, list[str]], clave: str, valor: str) -> int:
    idx = listas["_map"][clave]
    if valor not in idx:
        idx[valor] = len(listas[clave])
        listas[clave].append(valor)
    return idx[valor]


_RE_PCR_PREF = re.compile(r"^(?:RT[\s\-]?PCR|PCR)[\s\-]+", re.IGNORECASE)


def tecnica_acortada(nombre: str) -> str:
    """Quita RT-PCR / PCR al inicio, como el campo Power BI Técnica Acortada."""
    t = nz(nombre, "(sin tecnica)")
    s = _RE_PCR_PREF.sub("", t).strip()
    s = re.sub(r"\s+", " ", s)
    return s or t


def es_elf(tecnica: str) -> bool:
    return "ELF" in tecnica.upper()


def es_elf_multiplex(tecnica: str) -> bool:
    return es_elf(tecnica) and "MULTIPLEX" in tecnica.upper()


def serie_mensual(filas) -> dict[tuple[int, int], float]:
    tot: dict[tuple[int, int], float] = defaultdict(float)
    for r in filas:
        tot[(int(r[0]), int(r[1]))] += float(r[7] or 0)
    return tot


def _puntos_solo_real(tot: dict[tuple[int, int], float], anio_objetivo: int) -> list[dict]:
    puntos = []
    for y in range(anio_objetivo, anio_objetivo + 2):
        for mth in range(1, 13):
            val = tot.get((y, mth))
            puntos.append({
                "anio": y,
                "mes": mth,
                "real": int(round(val)) if val is not None else None,
                "yhat": None,
                "lo": None,
                "hi": None,
            })
    return puntos


def proyectar_prophet(tot: dict[tuple[int, int], float], anio_objetivo: int, recortar: bool = False) -> dict:
    """Serie mensual + pronóstico Prophet hasta dic. del año siguiente."""
    last_real = max(tot) if tot else None
    hasta_real = f"{last_real[0]:04d}-{last_real[1]:02d}" if last_real else None
    if len(tot) < 24:
        return {
            "ok": True,
            "solo_real": True,
            "anio_default": anio_objetivo,
            "anios": [anio_objetivo, anio_objetivo + 1],
            "hasta_real": hasta_real,
            "puntos": _puntos_solo_real(tot, anio_objetivo),
        }

    hist = sorted(tot)
    df = pd.DataFrame({
        "ds": [pd.Timestamp(y, m, 1) for y, m in hist],
        "y": [tot[k] for k in hist],
    })
    last = df["ds"].max()
    fin = pd.Timestamp(anio_objetivo + 1, 12, 1)
    periodos = max(0, (fin.year - last.year) * 12 + (fin.month - last.month))

    from prophet import Prophet

    modelo = Prophet(
        yearly_seasonality=True,
        weekly_seasonality=False,
        daily_seasonality=False,
        seasonality_mode="additive",
    )
    modelo.fit(df)
    futuro = modelo.make_future_dataframe(periods=periodos, freq="MS")
    pred = modelo.predict(futuro)
    real_map = {(y, m): int(round(tot[(y, m)])) for y, m in hist}
    puntos = []
    for _, row in pred.iterrows():
        ds = pd.Timestamp(row["ds"])
        y, mth = int(ds.year), int(ds.month)
        if recortar and y < anio_objetivo:
            continue
        puntos.append({
            "anio": y,
            "mes": mth,
            "real": real_map.get((y, mth)),
            "yhat": max(0, int(round(float(row["yhat"])))),
            "lo": max(0, int(round(float(row["yhat_lower"])))),
            "hi": max(0, int(round(float(row["yhat_upper"])))),
        })
    anios = sorted({p["anio"] for p in puntos if p["anio"] >= anio_objetivo})
    if anio_objetivo not in anios:
        anios = [anio_objetivo] + anios
    return {
        "ok": True,
        "solo_real": False,
        "anio_default": anio_objetivo,
        "anios": anios,
        "hasta_real": last.strftime("%Y-%m"),
        "puntos": puntos,
    }


def _ajustar_grupo(filas, anio_objetivo: int) -> dict:
    tot = serie_mensual(filas)
    try:
        return proyectar_prophet(tot, anio_objetivo, recortar=True)
    except Exception:
        return {
            "ok": True,
            "solo_real": True,
            "puntos": _puntos_solo_real(tot, anio_objetivo),
        }


def _ajustar_mapa(grupos: dict[str, list], anio_objetivo: int) -> tuple[dict, list, list]:
    por: dict[str, list] = {}
    con_modelo: list[str] = []
    for nombre, filas in grupos.items():
        if not filas:
            continue
        res = _ajustar_grupo(filas, anio_objetivo)
        por[nombre] = res.get("puntos") or []
        if res.get("ok") and not res.get("solo_real"):
            con_modelo.append(nombre)
    nombres = sorted(por.keys(), key=lambda s: s.casefold())
    return por, nombres, sorted(con_modelo, key=lambda s: s.casefold())


def proyectar_cantidad(filas_main: list, dims: dict, anio_objetivo: int) -> dict:
    print("  · proyección Prophet (total)...")
    try:
        base = proyectar_prophet(serie_mensual(filas_main), anio_objetivo)
    except Exception as exc:
        return {"ok": False, "error": str(exc), "por_programa": {}, "programas": []}

    by_p: dict[str, list] = defaultdict(list)
    by_s: dict[str, list] = defaultdict(list)
    by_sp: dict[str, list] = defaultdict(list)
    nom_p = dims.get("p") or []
    nom_s = dims.get("s") or []
    for r in filas_main:
        sede = nom_s[int(r[3])] if int(r[3]) < len(nom_s) else "(sin sede)"
        prog = nom_p[int(r[5])] if int(r[5]) < len(nom_p) else "(sin programa)"
        by_p[prog].append(r)
        by_s[sede].append(r)
        by_sp[f"{sede}||{prog}"].append(r)

    print(f"  · proyección Prophet por programa ({len(by_p)})...")
    por_p, programas, prog_ok = _ajustar_mapa(by_p, anio_objetivo)
    print(f"    {len(prog_ok)} programas con modelo")
    print(f"  · proyección Prophet por sede ({len(by_s)})...")
    por_s, sedes, sede_ok = _ajustar_mapa(by_s, anio_objetivo)
    print(f"    {len(sede_ok)} sedes con modelo")
    print(f"  · proyección Prophet sede×programa ({len(by_sp)})...")
    por_sp, _, sp_ok = _ajustar_mapa(by_sp, anio_objetivo)
    print(f"    {len(sp_ok)} combinaciones con modelo")

    base["por_programa"] = por_p
    base["programas"] = programas
    base["programas_prophet"] = prog_ok
    base["por_sede"] = por_s
    base["sedes"] = sedes
    base["sedes_prophet"] = sede_ok
    base["por_sede_programa"] = por_sp
    base["sede_programa_prophet"] = sp_ok
    return base


def _texto(serie: pd.Series) -> pd.Series:
    return serie.astype("string").str.strip()


def _tecnica_informada(serie: pd.Series) -> pd.Series:
    t = _texto(serie)
    vacia = t.isna() | t.eq("") | t.str.lower().isin(["nan", "none", "<na>", "(en blanco)"])
    return t.mask(vacia)


def _etiqueta(serie: pd.Series, vacio: str) -> pd.Series:
    t = _texto(serie)
    vacia = t.isna() | t.eq("") | t.str.lower().isin(["nan", "none", "<na>"])
    return t.mask(vacia, vacio)


def _mapa_programa(modelo) -> dict[str, str]:
    prog = modelo.get_table("Programa", columns=["nombre_programa", "Sigla programa"])
    mapa: dict[str, str] = {}
    for sigla, nombre in zip(_texto(prog["Sigla programa"]), _texto(prog["nombre_programa"])):
        if not sigla or not nombre:
            continue
        if str(sigla).lower() in {"nan", "none", "<na>"} or str(nombre).lower() in {"nan", "none", "<na>"}:
            continue
        mapa.setdefault(str(sigla), str(nombre))
    return mapa


def _programa_por_sigla(siglas: pd.Series, mapa: dict[str, str]) -> pd.Series:
    s = _texto(siglas)
    nombre = s.map(mapa)
    return _etiqueta(nombre.fillna(s), "(sin programa)")


def _bloque(df: pd.DataFrame, unidad, columna_n: str, programa: pd.Series) -> pd.DataFrame | None:
    if df.empty:
        return None
    tecnica = _tecnica_informada(df["Técnica"])
    empresa = _texto(df["E.Facturar"])
    sede = _texto(df["Sede"])
    fecha = pd.to_datetime(df["F.Recepción"], errors="coerce")
    n = pd.to_numeric(df[columna_n], errors="coerce")
    if isinstance(unidad, str):
        unidad_s = pd.Series(unidad, index=df.index)
    else:
        unidad_s = unidad
    ok = tecnica.notna() & fecha.notna() & (fecha >= "2017-01-01") & n.notna() & (n != 0)
    ok &= ~empresa.fillna("").str.contains("ADL Diagnostic", case=False, na=False)
    if not bool(ok.any()):
        return None
    return pd.DataFrame({
        "anio": fecha[ok].dt.year.astype(int).to_numpy(),
        "mes": fecha[ok].dt.month.astype(int).to_numpy(),
        "dia": fecha[ok].dt.day.astype(int).to_numpy(),
        "empresa": _etiqueta(empresa, "(sin empresa)")[ok].to_numpy(),
        "sede": _etiqueta(sede, "(sin sede)")[ok].to_numpy(),
        "unidad": unidad_s[ok].astype("string").to_numpy(),
        "programa": programa[ok].astype("string").to_numpy(),
        "tecnica": tecnica[ok].to_numpy(),
        "n": n[ok].astype(float).to_numpy(),
    })


def consultar_cantidad() -> dict:
    if not PBIX_PATH.is_file():
        raise FileNotFoundError(f"No está el modelo Power BI: {PBIX_PATH}")

    from pbixray import PBIXRay

    print(f"  · leyendo {PBIX_PATH.name} (el archivo no se modifica)...")
    modelo = PBIXRay(str(PBIX_PATH))
    mapa_prog = _mapa_programa(modelo)
    partes: list[pd.DataFrame] = []

    print("  · biología molecular (una unidad por resultado)...")
    bm = modelo.get_table(
        "Datos Biología Molecular",
        columns=["Técnica", "F.Recepción", "E.Facturar", "Sede", "Sigla programa"],
    )
    bm["_n"] = 1
    bloque = _bloque(bm, "BIOLOGIA MOLECULAR", "_n", _programa_por_sigla(bm["Sigla programa"], mapa_prog))
    if bloque is not None:
        partes.append(bloque)
    del bm

    print("  · bacteriología (placas)...")
    bac = modelo.get_table(
        "Datos Bacteriología",
        columns=["Técnica", "F.Recepción", "E.Facturar", "Sede", "Sigla programa", "Placas"],
    )
    bloque = _bloque(bac, "BACTERIOLOGIA Y MICOLOGIA", "Placas", _programa_por_sigla(bac["Sigla programa"], mapa_prog))
    if bloque is not None:
        partes.append(bloque)
    del bac

    print("  · recepción (pooles, check placas, microscopía, cultivo celular, derivaciones)...")
    rec = modelo.get_table(
        "Datos Recepción",
        columns=[
            "Técnica", "Sección", "F.Recepción", "E.Facturar", "Sede", "Programa",
            "Cantidad análisis", "Check Placas", "PoolNPooles",
        ],
    )
    tecnica = _tecnica_informada(rec["Técnica"])
    seccion = _texto(rec["Sección"]).str.upper()
    programa = _etiqueta(rec["Programa"], "(sin programa)")
    check = pd.to_numeric(rec["Check Placas"], errors="coerce")

    atb = tecnica.eq("ATBPlex")
    bloque = _bloque(rec.loc[atb], "BIOLOGIA MOLECULAR", "PoolNPooles", programa.loc[atb])
    if bloque is not None:
        partes.append(bloque)

    extra = check.eq(1) & tecnica.isin(TECNICAS_CHECK_PLACAS)
    bloque = _bloque(rec.loc[extra], "BACTERIOLOGIA Y MICOLOGIA", "Cantidad análisis", programa.loc[extra])
    if bloque is not None:
        partes.append(bloque)

    for nombre_sec, unidad in (
        ("DERIVACIONES", "DERIVACIONES"),
        ("HISTOPATOLOGIA", "DERIVACIONES"),
        ("CULTIVO CELULAR", "CULTIVO CELULAR"),
        ("MICROSCOPIA", "MICROSCOPIA"),
    ):
        mask = seccion.eq(nombre_sec)
        bloque = _bloque(rec.loc[mask], unidad, "Cantidad análisis", programa.loc[mask])
        if bloque is not None:
            partes.append(bloque)
    del rec

    if not partes:
        raise RuntimeError("El modelo Power BI no devolvió filas para la medida.")

    print("  · cubo cantidad (año×mes×empresa×sede×unidad×programa×técnica)...")
    todo = pd.concat(partes, ignore_index=True)
    del partes
    diario_src = (
        todo.groupby(["anio", "mes", "dia", "empresa", "sede", "unidad", "programa", "tecnica"], as_index=False)["n"]
        .sum()
    )
    diario_src = diario_src[diario_src["n"] != 0]
    todo = (
        todo.groupby(["anio", "mes", "empresa", "sede", "unidad", "programa", "tecnica"], as_index=False)["n"]
        .sum()
    )
    todo = todo[todo["n"] != 0]

    dims = {
        "e": [], "s": [], "u": [], "p": [], "t": [],
        "_map": {"e": {}, "s": {}, "u": {}, "p": {}, "t": {}},
    }
    rows = []
    elf_rows = []
    anios = set()
    for rec in todo.itertuples(index=False):
        anio = int(rec.anio)
        mes = int(rec.mes)
        n = float(rec.n)
        tecnica = nz(rec.tecnica, "(sin tecnica)")
        if tecnica in {"(sin tecnica)", "(en blanco)"}:
            continue
        fila = [
            anio,
            mes,
            internar(dims, "e", nz(rec.empresa, "(sin empresa)")),
            internar(dims, "s", nz(rec.sede, "(sin sede)")),
            internar(dims, "u", nz(rec.unidad, "(sin unidad)")),
            internar(dims, "p", nz(rec.programa, "(sin programa)")),
            internar(dims, "t", tecnica),
            int(round(n)),
        ]
        if es_elf(tecnica):
            if not es_elf_multiplex(tecnica):
                elf_rows.append(fila)
            continue
        rows.append(fila)
        anios.add(anio)

    diario = []
    for rec in diario_src.itertuples(index=False):
        tecnica = nz(rec.tecnica, "(sin tecnica)")
        if tecnica in {"(sin tecnica)", "(en blanco)"} or es_elf(tecnica):
            continue
        diario.append([
            int(rec.anio),
            int(rec.mes),
            int(rec.dia),
            internar(dims, "e", nz(rec.empresa, "(sin empresa)")),
            internar(dims, "s", nz(rec.sede, "(sin sede)")),
            internar(dims, "u", nz(rec.unidad, "(sin unidad)")),
            internar(dims, "p", nz(rec.programa, "(sin programa)")),
            internar(dims, "t", tecnica),
            int(round(float(rec.n))),
        ])

    dims["ta"] = [tecnica_acortada(x) for x in dims["t"]]
    del dims["_map"]
    anio_obj = datetime.now().year
    print("  · proyección Prophet...")
    proyeccion = proyectar_cantidad(rows, dims, anio_obj)
    return {
        "dims": dims,
        "rows": rows,
        "diario": diario,
        "elf": elf_rows,
        "anios": sorted(anios),
        "anio_default": max(anios) if anios else anio_obj,
        "n_grupos": len(rows),
        "total": sum(r[-1] for r in rows),
        "n_elf": len(elf_rows),
        "total_elf": sum(r[-1] for r in elf_rows),
        "proyeccion": proyeccion,
    }


def render_html(payload: dict) -> str:
    data = json.dumps(payload, ensure_ascii=False).replace("<", "\\u003c")
    p_corte = panel_chart(
        "Misma fecha y año cerrado",
        "Compara el año mirado hasta la fecha de corte, el año anterior hasta esa misma fecha, y el año anterior cerrado. Usa empresa, sede, unidad, programa, técnica y meses. Doble clic para ampliar.",
        "cCorte",
        excel=True,
    )
    p_anio = panel_chart(
        "Por año",
        "Evolución de la cantidad de análisis. No aplica el filtro de calendario (año/mes), sí empresa, sede, unidad, programa y técnica acortada.",
        "cAnio",
        excel=True,
    )
    p_tec = panel_chart(
        "Por técnica vs periodo anterior",
        "Top 20 técnicas del periodo actual comparado con los mismos meses del año anterior.",
        "cTec",
        "xtall",
        excel=True,
    )
    p_emp = panel_chart(
        "Por empresa vs periodo anterior",
        "Top 15 empresas del periodo actual comparado con los mismos meses del año anterior.",
        "cEmp",
        "xtall",
        excel=True,
    )
    p_mes = panel_chart(
        "Por periodo",
        "Cantidad mensual del calendario seleccionado vs el mismo mes del año anterior.",
        "cMes",
        excel=True,
    )
    p_sede = panel_chart(
        "Por sede",
        "Periodo actual, anterior y % de variación.",
        "cSede",
        excel=True,
    )
    p_sede_mes = panel_chart(
        "Por sede y mes",
        "Cantidad mensual del periodo actual, una línea por sede. Si hay más de un año, el eje y el Excel muestran mes + año.",
        "cSedeMes",
        excel=True,
    )
    p_prog = panel_chart(
        "Por programa",
        "Periodo actual, anterior y % de variación.",
        "cProg",
        excel=True,
    )
    p_elf_sede = panel_chart(
        "ELF por sede",
        "Técnicas ELF del periodo (sin Multiplex). Actual vs mismo periodo del año anterior.",
        "cElfSede",
        excel=True,
    )
    p_elf_sede_mes = panel_chart(
        "ELF por sede y mes",
        "ELF sin Multiplex, una línea por sede. Si hay más de un año, mes + año en eje y Excel.",
        "cElfSedeMes",
        excel=True,
    )
    p_proy = panel_chart(
        "Real vs proyección Prophet",
        "Línea de fondo = cantidad real (sin ELF). Línea punteada = pronóstico Prophet del año, sede y programa elegidos. Vacío = total.",
        "cProy",
        excel=True,
    )
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>ADL · Resumen cantidad</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Manrope:wght@600;700;800&family=IBM+Plex+Sans:wght@400;500;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.6/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<script src="auth.js"></script>
<style>
:root {{
  --adl-navy:#003E6D; --adl-orange:#F37021; --adl-teal:#0A8F9C;
  --adl-navy-soft:#1A5F8A; --adl-sky:#E8F1F7;
  --navy:#003E6D; --orange:#F37021; --teal:#0A8F9C;
  --ink:#0F2A40; --muted:#5B738B; --line:#D7E3EE; --bg:#EEF3F8; --panel:#fff;
  --ok:#2F9E71; --danger:#D64545;
  --shadow:0 12px 36px rgba(0,42,74,.08);
}}
* {{ box-sizing:border-box; }}
body {{
  margin:0; font-family:"IBM Plex Sans",system-ui,sans-serif; color:var(--ink);
  min-height:100vh;
  background:
    radial-gradient(900px 420px at -5% -10%, rgba(243,112,33,.16), transparent 55%),
    radial-gradient(800px 380px at 105% 0%, rgba(10,143,156,.14), transparent 50%),
    linear-gradient(180deg,#F7FAFC 0%, var(--bg) 40%, #E8EEF4 100%);
}}
.topnav {{
  display:flex; justify-content:space-between; align-items:center; gap:12px; flex-wrap:wrap;
  padding:12px 16px; margin-bottom:14px;
  background:linear-gradient(135deg,#fff 0%, var(--adl-sky) 100%);
  border:1px solid rgba(215,227,238,.9); border-radius:20px;
  box-shadow:var(--shadow);
}}
.brand-row {{ display:flex; align-items:center; gap:12px; }}
.brand-row img {{ height:54px; width:auto; display:block; }}
.brand-text {{ font-family:Manrope,sans-serif; font-weight:800; font-size:1.08rem; color:var(--navy); line-height:1.15; }}
.brand-text span {{ color:var(--orange); }}
.nav-links {{ display:flex; gap:8px; flex-wrap:wrap; }}
.nav-links a, .nav-links button {{
  text-decoration:none; color:var(--navy); border:1px solid var(--line); background:rgba(255,255,255,.75);
  padding:9px 14px; border-radius:999px; font:inherit; font-size:.85rem; font-weight:700; cursor:pointer;
}}
.nav-links a:hover {{ border-color:var(--orange); color:var(--orange); }}
.nav-links a.active {{
  background:linear-gradient(135deg, var(--navy), var(--adl-navy-soft));
  color:#fff; border-color:transparent;
}}
.chip {{ background:#fff; border:1px solid var(--line); }}
.wrap {{ max-width:none; width:100%; margin:0 auto; padding:18px 28px 56px; box-sizing:border-box; }}
.subhead {{ display:flex; justify-content:space-between; gap:12px; flex-wrap:wrap; align-items:flex-start; margin-bottom:12px; }}
.subhead h2 {{ margin:0; font-size:1.1rem; color:var(--navy); }}
.subhead p {{ margin:4px 0 0; color:var(--teal); font-size:.85rem; font-weight:600; }}
.meta {{ color:var(--muted); font-size:.78rem; text-align:right; line-height:1.45; }}
.filters {{
  display:flex; flex-wrap:wrap; gap:6px 8px; align-items:flex-end;
  background:var(--panel); border:1px solid var(--line); border-radius:12px; padding:8px 10px 10px;
  margin-bottom:14px; position:relative; z-index:30;
  box-shadow:0 4px 16px rgba(0,62,109,.05);
}}
.filters .f {{
  display:flex; flex-direction:column; gap:3px;
}}
.filters label.f {{
  font-size:.62rem; font-weight:700; letter-spacing:.03em; text-transform:uppercase; color:var(--muted);
  min-width:108px; flex:1 1 108px; max-width:168px;
}}
.filters .hint-multi {{ flex:1 1 100%; width:100%; font-size:.64rem; color:var(--muted); margin:0 0 2px; text-transform:none; letter-spacing:0; font-weight:400; line-height:1.3; }}
.filters .msel-btn {{
  padding:5px 22px 5px 8px; border-radius:8px; font-size:.75rem;
  background-position: right 7px center; background-size: 8px;
}}
.filters .msel-panel {{ min-width: 210px; border-radius:10px; padding:6px; }}
.filters .msel-q {{ padding:5px 8px; font-size:.75rem; margin-bottom:4px; }}
.filters .msel-opt {{ padding:4px 6px; font-size:.78rem; gap:6px; }}
.filters .msel-foot button {{ padding:4px 6px; font-size:.66rem; }}
.filters .chip {{ padding:5px 11px !important; font-size:.75rem; }}
.filters select {{
  border:1px solid var(--line); border-radius:8px; padding:5px 8px;
  font:inherit; font-size:.75rem; color:var(--ink); background:#fff;
}}
.filters .f-excel {{ min-width:auto; max-width:none; flex:0 0 auto; }}
.filters .f-excel span {{
  font-size:.62rem; font-weight:700; letter-spacing:.03em; text-transform:uppercase; color:var(--muted);
}}
.kpis {{ display:grid; grid-template-columns:repeat(4, minmax(0, 1fr)); gap:12px; margin-bottom:14px; }}
@media (max-width:1100px) {{ .kpis {{ grid-template-columns:repeat(2, minmax(0, 1fr)); }} }}
.kpi {{
  background:var(--panel); border:1px solid var(--line); border-radius:18px; padding:16px 16px 14px;
  border-left:4px solid var(--navy);
  box-shadow:0 4px 16px rgba(0,62,109,.05);
}}
.kpi.accent {{ border-left-color:var(--orange); }}
.kpi.ok {{ border-left-color:var(--ok); }}
.kpi.warn {{ border-left-color:var(--danger); }}
.kpi .l {{ font-size:.7rem; font-weight:700; text-transform:uppercase; letter-spacing:.04em; color:var(--muted); }}
.kpi .v {{ font-family:Manrope,sans-serif; font-size:1.38rem; font-weight:800; color:var(--navy); margin-top:6px; letter-spacing:-.02em; }}
.kpi .h {{ font-size:.76rem; color:var(--muted); margin-top:4px; }}
.grid3 {{ display:grid; grid-template-columns:1.2fr 1fr 1fr; gap:14px; }}
.grid2 {{ display:grid; grid-template-columns:1fr 1fr; gap:14px; margin-top:14px; }}
@media (max-width:1200px) {{ .grid3, .grid2 {{ grid-template-columns:1fr; }} }}
.panel {{
  background:var(--panel); border:1px solid var(--line); border-radius:18px; padding:16px;
  box-shadow:0 4px 16px rgba(0,62,109,.05);
}}
.panel h2 {{ margin:0 0 4px; font-family:Manrope,sans-serif; font-size:1.02rem; color:var(--navy); }}
.panel .desc {{ margin:0; color:var(--muted); font-size:.82rem; }}
.rules-box {{
  background:#fff; border:1px solid var(--line); border-radius:16px; padding:16px 18px; margin-top:14px;
}}
.rules-box h3 {{ margin:0 0 10px; color:var(--navy); font-size:1.05rem; font-family:Manrope,sans-serif; }}
.rules-box h4 {{ margin:14px 0 6px; color:var(--adl-teal); font-size:.88rem; }}
.rules-box ul {{ margin:0; padding-left:1.2rem; color:var(--muted); line-height:1.55; }}
.rules-box li {{ margin:4px 0; }}
.rules-box strong {{ color:var(--ink); }}
.rules-box code {{ font-size:.82em; background:#F0F6FA; padding:1px 5px; border-radius:6px; }}
.rules-grid {{
  display:grid; grid-template-columns:1fr 1fr; gap:14px; margin-top:14px;
}}
@media (max-width:980px) {{ .rules-grid {{ grid-template-columns:1fr; }} }}
.rules-box .cols {{
  columns: 2; column-gap: 18px; margin: 0; padding-left: 1.2rem; color: var(--muted);
}}
@media (max-width:700px) {{ .rules-box .cols {{ columns: 1; }} }}
.rules-box .cols li {{ break-inside: avoid; font-size: .82rem; }}
.page-tabs {{ display:flex; gap:8px; flex-wrap:wrap; margin-bottom:14px; }}
.page-tabs button {{
  border:1px solid var(--line); background:#fff; color:var(--navy);
  padding:9px 16px; border-radius:999px; font:inherit; font-size:.85rem; font-weight:700; cursor:pointer;
}}
.page-tabs button.on {{
  background:linear-gradient(135deg, var(--navy), var(--adl-navy-soft));
  color:#fff; border-color:transparent;
}}
.tab-pane {{ display:none; }}
.tab-pane.on {{ display:block; }}
.proy-note {{ color:var(--muted); font-size:.82rem; margin:0 0 12px; line-height:1.45; }}
footer {{ text-align:center; color:var(--muted); font-size:.78rem; padding:16px; }}
{CSS_CHART_TOOLS}
.filters .hint-multi {{
  flex:1 1 100%; width:100%; font-size:.64rem; color:var(--muted);
  margin:0 0 2px; text-transform:none; letter-spacing:0; font-weight:400; line-height:1.3;
}}
.filters .f {{ display:flex; flex-direction:column; gap:3px; }}
.filters label.f {{
  min-width:108px; flex:1 1 108px; max-width:168px; font-size:.62rem;
}}
.filters .msel-btn {{
  padding:5px 22px 5px 8px; border-radius:8px; font-size:.75rem;
  background-position: right 7px center; background-size: 8px;
}}
.filters .msel-panel {{ min-width:210px; border-radius:10px; padding:6px; }}
.filters .msel-q {{ padding:5px 8px; font-size:.75rem; margin-bottom:4px; }}
.filters .msel-opt {{ padding:4px 6px; font-size:.78rem; gap:6px; }}
.filters .msel-foot button {{ padding:4px 6px; font-size:.66rem; }}
.filters .chip {{ padding:5px 11px !important; font-size:.75rem; }}
.filters select {{
  border:1px solid var(--line); border-radius:8px; padding:5px 8px;
  font:inherit; font-size:.75rem; color:var(--ink); background:#fff;
}}
.filters .f-excel {{ min-width:auto; max-width:none; flex:0 0 auto; }}
.filters .f-excel span {{
  font-size:.62rem; font-weight:700; letter-spacing:.03em; text-transform:uppercase; color:var(--muted);
}}
.chart-box {{ cursor: zoom-in; max-width:100%; }}
.chart-hint {{ margin:6px 2px 0; color:var(--muted); font-size:.72rem; }}
.grid3 > *, .grid2 > *, .panel {{ min-width:0; }}
.chart-modal {{
  display:none; position:fixed; inset:0; z-index:240;
  background:rgba(8,28,46,.62); padding:24px; box-sizing:border-box;
}}
.chart-modal.on {{ display:grid; place-items:center; }}
.chart-modal-card {{
  width:min(1120px, 100%); height:min(780px, 100%);
  max-width:100%; max-height:100%; box-sizing:border-box;
  background:#fff; border-radius:18px; padding:14px 16px 16px;
  display:flex; flex-direction:column; gap:8px;
  overflow:hidden; min-width:0;
}}
.chart-modal-head {{ display:flex; justify-content:space-between; align-items:center; gap:12px; }}
.chart-modal-head h2 {{ margin:0; font-size:1.05rem; color:var(--navy); }}
.chart-modal-head button {{
  width:36px; height:36px; padding:0; border:1px solid var(--line); background:#fff; color:var(--navy);
  border-radius:50%; font:inherit; font-size:1.45rem; line-height:1; font-weight:500; cursor:pointer;
  display:inline-flex; align-items:center; justify-content:center;
}}
.chart-modal-slot {{ flex:1; min-height:0; min-width:0; display:flex; overflow:hidden; }}
.chart-modal-slot .panel {{
  flex:1; min-height:0; min-width:0; display:flex; flex-direction:column;
  margin:0; border:none; box-shadow:none; padding:0; overflow:hidden;
}}
.chart-modal-slot .panel-head .titles {{ display:none; }}
.chart-modal-slot .panel-head {{ justify-content:flex-end; margin-bottom:8px; }}
.chart-modal-slot .chart-box {{
  flex:1 1 auto; width:100%; height:auto !important; min-height:0; min-width:0;
  cursor:default; overflow:hidden;
}}
.chart-modal-slot .chart-table-wrap {{ flex:1; max-height:none; min-height:0; min-width:0; font-size:.95rem; }}
.chart-modal-slot .chart-hint {{ display:none; }}
</style>
</head>
<body>
<div class="wrap">
<div class="topnav">
  <div class="brand-row">
    <img src="logo_adl.png" alt="ADL" onerror="this.style.display='none'" />
    <div class="brand-text">Dashboard <span>Diagnóstico</span></div>
  </div>
  <div class="nav-links">
    <a href="dashboard_facturacion.html">Unificado</a>
    <a href="dashboard_facturacion_excel.html">Solo facturación</a>
    <a href="consulta_facturacion.html">Consulta facturación</a>
    <a class="active" href="resumen_cantidad.html">Resumen cantidad</a>
    <a href="reglas.html">Reglas</a>
    <button type="button" class="chip" style="border-radius:999px;padding:9px 14px" onclick="adlLogout()">Salir</button>
  </div>
</div>
  <div class="subhead">
    <div>
      <h2>Resumen cantidad</h2>
      <p>Power BI · cantidad = medida «Cantidad de análisis ACT» · fecha de recepción</p>
    </div>
    <div class="meta" id="meta"></div>
  </div>
  <div class="page-tabs" role="tablist">
    <button type="button" class="on" data-tab="analisis">Análisis</button>
    <button type="button" data-tab="proyeccion">Proyección</button>
  </div>

  <div class="tab-pane on" id="tab-analisis">
  <div class="filters" id="filters">
    <p class="hint-multi">Filtros multi-selección. Vacío = todos. Calendario = año y mes de recepción. Los gráficos de meses comparan meses cerrados. El comparativo de arriba corta a la misma fecha y también muestra el año anterior cerrado. Doble clic en un gráfico para ampliarlo.</p>
    <label class="f">Empresa<div class="msel" id="f-empresa" data-empty="Todas"></div></label>
    <label class="f">Sede<div class="msel" id="f-sede" data-empty="Todas"></div></label>
    <label class="f">Unidad<div class="msel" id="f-unidad" data-empty="Todas"></div></label>
    <label class="f">Año<div class="msel" id="f-anio" data-empty="Todos"></div></label>
    <label class="f">Mes<div class="msel" id="f-mes" data-empty="Todos"></div></label>
    <label class="f">Programa<div class="msel" id="f-programa" data-empty="Todos"></div></label>
    <label class="f">Técnica acortada<div class="msel" id="f-tecnica" data-empty="Todas"></div></label>
    <div class="f f-excel" style="text-transform:none">
      <span>Excel</span>
      <button type="button" class="chip" data-excel-all="resumen_cantidad.xlsx" style="border-radius:999px;background:var(--ok);color:#fff;border-color:var(--ok);text-transform:none">Descargar tablas</button>
    </div>
  </div>

  <div class="kpis" id="kpis"></div>
  <div class="kpis" id="kpis-corte"></div>
  <div style="margin-bottom:14px">
    {p_corte}
  </div>
  <div class="grid3">
    {p_anio}
    {p_tec}
    {p_emp}
  </div>
  <div class="grid2">
    {p_mes}
    {p_sede}
  </div>
  <div style="margin-top:14px">
    {p_sede_mes}
  </div>
  <div style="margin-top:14px">
    {p_prog}
  </div>
{REGLAS_HTML}
  <div class="grid2">
    {p_elf_sede}
    {p_elf_sede_mes}
  </div>
  </div>

  <div class="tab-pane" id="tab-proyeccion">
    <div class="filters">
      <p class="proy-note">Algoritmo: Prophet (Meta). Se entrena al generar esta página, sin ELF ni empresas ADL. Vacío en sede y programa = modelo del total. Si filtras, cada corte tiene su propio modelo (con varios, se suman). Fondo = real; punteada = pronóstico.</p>
      <label class="f">Año a proyectar
        <select id="f-proy-anio"></select>
      </label>
      <label class="f">Sede<div class="msel" id="f-proy-sede" data-empty="Todas"></div></label>
      <label class="f">Programa<div class="msel" id="f-proy-programa" data-empty="Todos"></div></label>
      <div class="f f-excel" style="text-transform:none">
        <span>Excel</span>
        <button type="button" class="chip" data-excel="cProy" style="border-radius:999px;background:var(--ok);color:#fff;border-color:var(--ok);text-transform:none">Descargar proyección</button>
      </div>
    </div>
    <div class="kpis" id="kpis-proy"></div>
    {p_proy}
    <div class="panel rules-box" style="margin-top:14px">
      <h3>Cómo leer la proyección</h3>
      <h4>Algoritmo</h4>
      <ul>
        <li>Se usa <strong>Prophet 1.1.7</strong> (Meta / Facebook, Taylor y Letham): un modelo aditivo de series de tiempo, no una red neuronal ni un ARIMA clásico.</li>
        <li>Fórmula: <code>y(t) = tendencia g(t) + estacionalidad s(t) + error</code>. La tendencia es lineal a tramos (growth lineal por defecto). La estacionalidad es <strong>anual</strong> (componentes de Fourier), porque los datos son mensuales: se apagan la semanal y la diaria. No se cargan feriados.</li>
        <li>El ajuste es bayesiano aproximado (MAP) con Stan/CmdStan. El intervalo inferior/superior es incertidumbre del modelo, no un compromiso comercial ni un intervalo de predicción “garantizado”.</li>
        <li>Los valores proyectados se recortan a ≥ 0 (no se informan cantidades negativas).</li>
      </ul>
      <h4>Cómo se construye la serie y se proyecta</h4>
      <ul>
        <li>Fuente: suma mensual de la medida Cantidad de análisis ACT por F.Recepción, desde 2017. Se excluyen técnica en blanco, técnicas ELF y empresas cuyo nombre contiene «ADL Diagnostic».</li>
        <li>Se agrupa al primer día de cada mes. Hace falta un mínimo de <strong>24 meses</strong> con dato para entrenar; si no llega, esa corte muestra solo lo real, sin línea punteada.</li>
        <li>Se entrena con toda la historia hasta el último mes cerrado y se pronostica mes a mes hasta diciembre del año siguiente al actual (hoy: resto de 2026 y todo 2027).</li>
        <li>En el gráfico, la línea de fondo (navy, relleno) es lo <strong>real</strong>; la punteada naranja es el <strong>yhat</strong> de Prophet. En meses ya cerrados puedes comparar ambas; en los que aún no hay recepción, solo hay pronóstico.</li>
        <li>Al regenerar con <code>python generar_resumen_cantidad.py</code> se reentrena con la historia nueva (sirve igual para 2027, 2028, etc.).</li>
      </ul>
      <h4>Filtros de esta hoja</h4>
      <ul>
        <li><strong>Año</strong>: qué calendario miras (2026, 2027, …).</li>
        <li><strong>Sede</strong> y <strong>Programa</strong> vacíos: un solo modelo Prophet sobre el total.</li>
        <li>Solo sede, o solo programa: cada valor elegido tiene su propio modelo; si marcas varios, se suman real y pronóstico.</li>
        <li>Sede y programa a la vez: se usa el modelo de cada combinación sede×programa (no es el producto de los dos filtros por separado).</li>
        <li>Empresa, unidad, técnica y calendario de la hoja Análisis no aplican aquí.</li>
      </ul>
    </div>
  </div>
</div>
<div class="chart-modal" id="chart-modal" hidden>
  <div class="chart-modal-card" role="dialog" aria-modal="true" aria-labelledby="chart-modal-title">
    <div class="chart-modal-head">
      <h2 id="chart-modal-title">Gráfico ampliado</h2>
      <button type="button" id="chart-modal-close" aria-label="Cerrar">×</button>
    </div>
    <div class="chart-modal-slot" id="chart-modal-slot"></div>
  </div>
</div>
<footer>ADL Diagnostic Chile · solo lectura SQL · el archivo Power BI no se modifica</footer>
<script>
const RAW = {data};
const MESES = {json.dumps(MES_NOM[1:], ensure_ascii=False)};
const PAL = {{ act:'#003E6D', ant:'#70BBFF', var:'#F37021', line:'#0A8F9C' }};
const SEDE_COLS = ['#003E6D','#F37021','#0A8F9C','#2F9E71','#7B68A6','#E8A317','#D64545','#5B738B'];
const charts = {{}};
let modalGrafico = null;
function fmtN(v) {{
  return (Number(v)||0).toLocaleString('es-CL', {{ maximumFractionDigits: 0 }});
}}
function fmt(v) {{ return fmtN(v); }}
{JS_CHART_TOOLS}
function fmtPct(v) {{
  if (v == null || Number.isNaN(Number(v))) return '—';
  const n = Number(v);
  return (n >= 0 ? '+' : '') + n.toFixed(1) + '%';
}}
function shortLabel(s, n=36) {{
  const t = String(s||'');
  return t.length > n ? t.slice(0, n-1) + '…' : t;
}}
function uniqueSorted(arr) {{
  return [...new Set(arr.map(v => String(v)))].sort((a,b) => a.localeCompare(b,'es',{{numeric:true}}));
}}
function ymKey(a, m) {{ return Number(a) * 100 + Number(m); }}
function ymParts(k) {{ return {{ y: Math.floor(Number(k) / 100), m: Number(k) % 100 }}; }}
function ymMulti(keys) {{
  return new Set([...keys].map(k => Math.floor(Number(k) / 100))).size > 1;
}}
function ymLab(k, multi) {{
  const {{ y, m }} = ymParts(k);
  return multi ? (MESES[m - 1] + ' ' + y) : MESES[m - 1];
}}
function monthHeaders(multi) {{ return multi ? ['Año', 'Mes'] : ['Mes']; }}
function monthCells(k, multi) {{
  const {{ y, m }} = ymParts(k);
  return multi ? [y, MESES[m - 1]] : [MESES[m - 1]];
}}
function addNested(root, a, b, n) {{
  if (!root.has(a)) root.set(a, new Map());
  const inner = root.get(a);
  inner.set(b, (inner.get(b) || 0) + n);
}}
function currentFilters() {{
  return {{
    emp: new Set(selectedMulti('f-empresa')),
    sede: new Set(selectedMulti('f-sede')),
    unid: new Set(selectedMulti('f-unidad')),
    anio: new Set(selectedMulti('f-anio').map(Number)),
    mes: new Set(selectedMulti('f-mes').map(Number)),
    prog: new Set(selectedMulti('f-programa')),
    tec: new Set(selectedMulti('f-tecnica')),
  }};
}}
function passDims(r, f) {{
  const D = RAW.dims;
  if (f.emp.size && !f.emp.has(D.e[r[2]])) return false;
  if (f.sede.size && !f.sede.has(D.s[r[3]])) return false;
  if (f.unid.size && !f.unid.has(D.u[r[4]])) return false;
  if (f.prog.size && !f.prog.has(D.p[r[5]])) return false;
  if (f.tec.size && !f.tec.has((D.ta || D.t)[r[6]])) return false;
  return true;
}}
function passCal(r, f) {{
  if (f.anio.size && !f.anio.has(r[0])) return false;
  if (f.mes.size && !f.mes.has(r[1])) return false;
  return true;
}}
function addMap(map, key, n) {{
  map.set(key, (map.get(key)||0) + n);
}}
function varPct(act, ant) {{
  if (!ant) return ant === 0 && act ? 100 : 0;
  return (act - ant) / ant * 100;
}}
function topEntries(map, n) {{
  return [...map.entries()].sort((a,b) => b[1]-a[1]).slice(0, n);
}}
function destroyChart(id) {{
  if (charts[id]) {{ charts[id].destroy(); delete charts[id]; }}
}}
function makeChart(id, cfg) {{
  destroyChart(id);
  const el = document.getElementById(id);
  if (!el) return;
  charts[id] = new Chart(el, cfg);
}}
function dlInt(opts={{}}) {{
  const horiz = !!opts.horiz;
  return {{
    display: (ctx) => {{
      const v = Math.abs(Number(ctx.dataset.data[ctx.dataIndex])||0);
      if (!v) return false;
      const all = (ctx.chart.data.datasets||[]).flatMap(d => (d.data||[]).map(x => Math.abs(Number(x)||0)));
      const max = Math.max(0, ...all);
      return max ? v >= max * (opts.minRatio ?? 0.04) : true;
    }},
    formatter: (v) => fmtN(v),
    color: opts.color || '#102A43',
    font: {{ size: opts.size || 9, weight: '700', family: 'IBM Plex Sans, sans-serif' }},
    anchor: opts.anchor || (horiz ? 'end' : 'end'),
    align: opts.align || (horiz ? 'right' : 'top'),
    clamp: true,
    clip: false,
  }};
}}
const tipNum = {{
  mode: 'index',
  intersect: false,
  callbacks: {{
    label(c) {{
      const name = c.dataset.label || 'Cantidad';
      if (String(name).includes('%')) return name + ': ' + fmtPct(c.raw);
      return name + ': ' + fmtN(c.raw);
    }}
  }}
}};

function fillFilters() {{
  const D = RAW.dims;
  const prev = {{
    emp: selectedMulti('f-empresa'),
    sede: selectedMulti('f-sede'),
    unid: selectedMulti('f-unidad'),
    anio: selectedMulti('f-anio'),
    mes: selectedMulti('f-mes'),
    prog: selectedMulti('f-programa'),
    tec: selectedMulti('f-tecnica'),
  }};
  const anios = (RAW.anios || []).map(String);
  const defAnio = String(RAW.anio_default || anios[anios.length-1] || '');
  const preAnio = prev.anio.length ? prev.anio.filter(v => anios.includes(v)) : (defAnio ? [defAnio] : []);
  fillMulti('f-empresa', uniqueSorted(D.e), prev.emp);
  fillMulti('f-sede', uniqueSorted(D.s), prev.sede);
  fillMulti('f-unidad', uniqueSorted(D.u), prev.unid);
  fillMulti('f-anio', anios, preAnio);
  fillMulti('f-mes', MESES.map((_,i) => String(i+1)), prev.mes, Object.fromEntries(MESES.map((n,i)=>[String(i+1), n])));
  fillMulti('f-programa', uniqueSorted(D.p), prev.prog);
  fillMulti('f-tecnica', uniqueSorted(D.ta || D.t), prev.tec);
}}

function render() {{
  cerrarModalGrafico();
  const f = currentFilters();
  const D = RAW.dims;
  const byYear = new Map();
  const byMonthAct = new Map();
  const byMonthAnt = new Map();
  const byEmpAct = new Map();
  const byEmpAnt = new Map();
  const byTecAct = new Map();
  const byTecAnt = new Map();
  const bySedeAct = new Map();
  const bySedeAnt = new Map();
  const byProgAct = new Map();
  const byProgAnt = new Map();
  const bySedeYm = new Map();
  const byElfSedeAct = new Map();
  const byElfSedeAnt = new Map();
  const byElfSedeYm = new Map();
  const aniosSel = f.anio.size ? [...f.anio] : (RAW.anios || []);
  const anioAntSet = f.anio.size ? new Set(aniosSel.map(a => a - 1)) : new Set();
  const mesesEnAct = new Set();
  if (!f.mes.size) {{
    for (const r of RAW.rows) {{
      if (!passDims(r, f)) continue;
      if (passCal(r, f)) mesesEnAct.add(r[1]);
    }}
    for (const r of (RAW.elf || [])) {{
      if (!passDims(r, f)) continue;
      if (passCal(r, f)) mesesEnAct.add(r[1]);
    }}
  }}
  let totAct = 0, totAnt = 0;

  function acumular(r, maps) {{
    const n = r[7] || 0;
    const inAct = passCal(r, f);
    const inAnt = anioAntSet.has(r[0]) && (f.mes.size ? f.mes.has(r[1]) : mesesEnAct.has(r[1]));
    if (inAct) {{
      maps.totAct += n;
      addMap(maps.byMonthAct, ymKey(r[0], r[1]), n);
      addMap(maps.bySedeAct, D.s[r[3]], n);
      addNested(maps.bySedeYm, D.s[r[3]], ymKey(r[0], r[1]), n);
    }}
    if (inAnt) {{
      maps.totAnt += n;
      addMap(maps.byMonthAnt, ymKey(r[0] + 1, r[1]), n);
      addMap(maps.bySedeAnt, D.s[r[3]], n);
    }}
    return {{ inAct, inAnt, n }};
  }}

  const mainMaps = {{ totAct:0, totAnt:0, byMonthAct, byMonthAnt, bySedeAct, bySedeAnt, bySedeYm }};
  for (const r of RAW.rows) {{
    if (!passDims(r, f)) continue;
    const n = r[7] || 0;
    addMap(byYear, r[0], n);
    const {{ inAct, inAnt }} = acumular(r, mainMaps);
    if (inAct) {{
      totAct += n;
      addMap(byEmpAct, D.e[r[2]], n);
      addMap(byTecAct, D.t[r[6]], n);
      addMap(byProgAct, D.p[r[5]], n);
    }}
    if (inAnt) {{
      totAnt += n;
      addMap(byEmpAnt, D.e[r[2]], n);
      addMap(byTecAnt, D.t[r[6]], n);
      addMap(byProgAnt, D.p[r[5]], n);
    }}
  }}
  totAct = mainMaps.totAct;
  totAnt = mainMaps.totAnt;

  const elfMaps = {{ totAct:0, totAnt:0, byMonthAct: new Map(), byMonthAnt: new Map(), bySedeAct: byElfSedeAct, bySedeAnt: byElfSedeAnt, bySedeYm: byElfSedeYm }};
  for (const r of (RAW.elf || [])) {{
    if (!passDims(r, f)) continue;
    acumular(r, elfMaps);
  }}

  const delta = totAct - totAnt;
  const pct = varPct(totAct, totAnt);
  const kpiCls = pct > 0.5 ? 'ok' : (pct < -0.5 ? 'warn' : 'accent');
  document.getElementById('kpis').innerHTML = `
    <div class="kpi"><div class="l">Periodo actual</div><div class="v">${{fmtN(totAct)}}</div><div class="h">Análisis según recepción</div></div>
    <div class="kpi"><div class="l">Periodo anterior</div><div class="v">${{fmtN(totAnt)}}</div><div class="h">Mismos meses, año anterior</div></div>
    <div class="kpi ${{kpiCls}}"><div class="l">Variación</div><div class="v">${{delta>=0?'+':''}}${{fmtN(delta)}}</div><div class="h">Actual − anterior</div></div>
    <div class="kpi ${{kpiCls}}"><div class="l">% variación</div><div class="v">${{fmtPct(pct)}}</div><div class="h">${{aniosSel.sort().join(', ') || 'todos los años'}}</div></div>`;

  document.getElementById('meta').innerHTML =
    RAW.generado + '<br>' + (RAW.n_grupos||0).toLocaleString('es-CL') + ' grupos · ' +
    fmtN(RAW.total) + ' análisis en el cubo';

  const years = [...byYear.keys()].sort((a,b)=>a-b);
  makeChart('cAnio', {{
    type: 'line',
    data: {{
      labels: years,
      datasets: [{{
        label: 'Cantidad de análisis',
        data: years.map(y => byYear.get(y)||0),
        borderColor: PAL.act, backgroundColor: 'rgba(0,62,109,.12)',
        fill: true, tension: .25, pointRadius: 4, borderWidth: 3,
      }}]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ display: false }}, datalabels: dlInt(), tooltip: tipNum }},
      scales: {{ y: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, x: {{ grid: {{ display: false }} }} }}
    }}
  }});
  registerChartTable('cAnio', ['Año', 'Cantidad'], years.map(y => [y, byYear.get(y)||0]));

  const tecTop = topEntries(byTecAct, 20);
  const tecLabels = tecTop.map(([k]) => shortLabel(k, 42));
  makeChart('cTec', {{
    type: 'bar',
    data: {{
      labels: tecLabels,
      datasets: [
        {{ label: 'Periodo actual', data: tecTop.map(([k]) => byTecAct.get(k)||0), backgroundColor: PAL.act, borderRadius: 6 }},
        {{ label: 'Periodo anterior', data: tecTop.map(([k]) => byTecAnt.get(k)||0), backgroundColor: PAL.ant, borderRadius: 6 }},
      ]
    }},
    options: {{
      indexAxis: 'y', responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ position: 'bottom' }}, datalabels: dlInt({{ horiz:true, minRatio: 0.06 }}), tooltip: tipNum }},
      scales: {{ x: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, y: {{ ticks: {{ font: {{ size: 10 }} }} }} }}
    }}
  }});
  registerChartTable('cTec', ['Técnica', 'Actual', 'Anterior', 'Variación', '%'], tecTop.map(([k, actv]) => {{
    const antv = byTecAnt.get(k)||0;
    return [k, actv, antv, actv-antv, Number(varPct(actv, antv).toFixed(1))];
  }}));

  const empTop = topEntries(byEmpAct, 15);
  makeChart('cEmp', {{
    type: 'bar',
    data: {{
      labels: empTop.map(([k]) => shortLabel(k, 34)),
      datasets: [
        {{ label: 'Periodo actual', data: empTop.map(([k]) => byEmpAct.get(k)||0), backgroundColor: PAL.act, borderRadius: 6 }},
        {{ label: 'Periodo anterior', data: empTop.map(([k]) => byEmpAnt.get(k)||0), backgroundColor: PAL.ant, borderRadius: 6 }},
      ]
    }},
    options: {{
      indexAxis: 'y', responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ position: 'bottom' }}, datalabels: dlInt({{ horiz:true, minRatio: 0.06 }}), tooltip: tipNum }},
      scales: {{ x: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, y: {{ ticks: {{ font: {{ size: 10 }} }} }} }}
    }}
  }});
  registerChartTable('cEmp', ['Empresa', 'Actual', 'Anterior', 'Variación', '%'], empTop.map(([k, actv]) => {{
    const antv = byEmpAnt.get(k)||0;
    return [k, actv, antv, actv-antv, Number(varPct(actv, antv).toFixed(1))];
  }}));

  const ymKeys = [...new Set([...byMonthAct.keys(), ...byMonthAnt.keys()])].sort((a,b)=>a-b);
  const meses = ymKeys.length ? ymKeys : [1,2,3,4,5,6,7,8,9,10,11,12].map(m => ymKey(aniosSel[0] || RAW.anio_default || 2026, m));
  const multiMes = ymMulti(meses);
  makeChart('cMes', {{
    type: 'line',
    data: {{
      labels: meses.map(k => ymLab(k, multiMes)),
      datasets: [
        {{ label: 'Periodo actual', data: meses.map(k => byMonthAct.get(k)||0), borderColor: PAL.act, backgroundColor: PAL.act, tension: .25, pointRadius: 4, borderWidth: 3 }},
        {{ label: 'Periodo anterior', data: meses.map(k => byMonthAnt.get(k)||0), borderColor: PAL.ant, backgroundColor: PAL.ant, tension: .25, pointRadius: 4, borderWidth: 3 }},
      ]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ position: 'bottom' }}, datalabels: dlInt({{ minRatio: 0.08 }}), tooltip: tipNum }},
      scales: {{ y: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, x: {{ grid: {{ display: false }} }} }}
    }}
  }});
  registerChartTable('cMes', [...monthHeaders(multiMes), 'Actual', 'Anterior', 'Variación', '%'], meses.map(k => {{
    const a = byMonthAct.get(k)||0, b = byMonthAnt.get(k)||0;
    return [...monthCells(k, multiMes), a, b, a-b, Number(varPct(a,b).toFixed(1))];
  }}));

  function combo(id, entries, headers, actMap, antMap) {{
    const labels = entries.map(([k]) => shortLabel(k, 28));
    const srcAct = actMap || (id === 'cSede' ? bySedeAct : byProgAct);
    const srcAnt = antMap || (id === 'cSede' ? bySedeAnt : byProgAnt);
    const actD = entries.map(([k]) => srcAct.get(k)||0);
    const antD = entries.map(([k]) => srcAnt.get(k)||0);
    const pctD = actD.map((a,i) => Number(varPct(a, antD[i]).toFixed(1)));
    makeChart(id, {{
      type: 'bar',
      data: {{
        labels,
        datasets: [
          {{ type:'bar', label:'Periodo actual', data: actD, backgroundColor: PAL.act, borderRadius: 6, yAxisID:'y' }},
          {{ type:'bar', label:'Periodo anterior', data: antD, backgroundColor: PAL.ant, borderRadius: 6, yAxisID:'y' }},
          {{ type:'line', label:'% variación', data: pctD, borderColor: PAL.var, backgroundColor: PAL.var, yAxisID:'y2', tension:.2, pointRadius:4, borderWidth:2 }},
        ]
      }},
      options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{
          legend: {{ position: 'bottom' }},
          datalabels: {{
            display: (ctx) => ctx.dataset.yAxisID !== 'y2' && (Number(ctx.dataset.data[ctx.dataIndex])||0) > 0,
            formatter: (v, ctx) => ctx.dataset.yAxisID === 'y2' ? fmtPct(v) : fmtN(v),
            color: '#102A43', font: {{ size: 9, weight: '700' }}, anchor: 'end', align: 'top',
          }},
          tooltip: tipNum
        }},
        scales: {{
          y: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }},
          y2: {{ position: 'right', grid: {{ drawOnChartArea: false }}, ticks: {{ callback: v => v + '%' }} }},
          x: {{ grid: {{ display: false }}, ticks: {{ font: {{ size: 10 }} }} }}
        }}
      }}
    }});
    registerChartTable(id, headers, entries.map(([k], i) => [k, actD[i], antD[i], actD[i]-antD[i], pctD[i]]));
  }}
  combo('cSede', [...bySedeAct.entries()].sort((a,b)=>b[1]-a[1]), ['Sede','Actual','Anterior','Variación','%']);
  combo('cProg', topEntries(byProgAct, 12), ['Programa','Actual','Anterior','Variación','%']);
  combo('cElfSede', [...byElfSedeAct.entries()].sort((a,b)=>b[1]-a[1]), ['Sede','Actual','Anterior','Variación','%'], byElfSedeAct, byElfSedeAnt);

  function sedeMesChart(id, nested, fallbackKeys) {{
    const sedes = uniqueSorted([...nested.keys()]);
    let keys = [];
    nested.forEach(inner => inner.forEach((_, k) => keys.push(k)));
    keys = [...new Set(keys)].sort((a,b)=>a-b);
    if (!keys.length) keys = fallbackKeys.slice();
    const multi = ymMulti(keys);
    makeChart(id, {{
      type: 'line',
      data: {{
        labels: keys.map(k => ymLab(k, multi)),
        datasets: sedes.map((s, i) => {{
          const inner = nested.get(s) || new Map();
          return {{
            label: s,
            data: keys.map(k => inner.get(k) || 0),
            borderColor: SEDE_COLS[i % SEDE_COLS.length],
            backgroundColor: SEDE_COLS[i % SEDE_COLS.length],
            tension: .25, pointRadius: 3, borderWidth: 2.5, fill: false,
          }};
        }})
      }},
      options: {{
        responsive: true, maintainAspectRatio: false,
        plugins: {{ legend: {{ position: 'bottom' }}, datalabels: {{ display: false }}, tooltip: tipNum }},
        scales: {{ y: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, x: {{ grid: {{ display: false }} }} }}
      }}
    }});
    registerChartTable(id, [...monthHeaders(multi), ...sedes], keys.map(k => {{
      const vals = sedes.map(s => (nested.get(s) || new Map()).get(k) || 0);
      return [...monthCells(k, multi), ...vals];
    }}));
  }}
  sedeMesChart('cSedeMes', bySedeYm, meses);
  sedeMesChart('cElfSedeMes', byElfSedeYm, meses);
  renderCorte(f);
}}

function diasDelMes(anio, mes) {{
  return new Date(anio, mes, 0).getDate();
}}
function fechaVista() {{
  const d = new Date();
  return {{ y: d.getFullYear(), m: d.getMonth() + 1, d: d.getDate() }};
}}
function corteDelAnio(anio) {{
  const hoy = fechaVista();
  if (anio !== hoy.y) return {{ m: 12, d: 31, abierto: false }};
  return {{ m: hoy.m, d: Math.min(hoy.d, diasDelMes(anio, hoy.m)), abierto: true }};
}}
function dentroDeCorte(mes, dia, corte) {{
  if (mes < corte.m) return true;
  if (mes > corte.m) return false;
  return dia <= corte.d;
}}
function fmtFecha(anio, mes, dia) {{
  return String(dia).padStart(2, '0') + '/' + String(mes).padStart(2, '0') + '/' + anio;
}}
function passDimsDia(r, f) {{
  return passDims([r[0], r[1], r[3], r[4], r[5], r[6], r[7]], f);
}}
function renderCorte(f) {{
  const aniosSel = f.anio.size ? [...f.anio] : [RAW.anio_default || fechaVista().y];
  const anioAct = Math.max(...aniosSel.map(Number));
  const anioAnt = anioAct - 1;
  const corte = corteDelAnio(anioAct);
  const corteAnt = {{ m: corte.m, d: Math.min(corte.d, diasDelMes(anioAnt, corte.m)) }};
  let act = 0, misma = 0, cerrado = 0;
  for (const r of (RAW.diario || [])) {{
    if (!passDimsDia(r, f)) continue;
    if (f.mes.size && !f.mes.has(r[1])) continue;
    const n = r[8] || 0;
    if (r[0] === anioAct && dentroDeCorte(r[1], r[2], corte)) act += n;
    if (r[0] === anioAnt && dentroDeCorte(r[1], r[2], corteAnt)) misma += n;
    if (r[0] === anioAnt) cerrado += n;
  }}
  const pctMisma = varPct(act, misma);
  const pctCerrado = varPct(act, cerrado);
  const corteTxt = fmtFecha(anioAct, corte.m, corte.d);
  const corteAntTxt = fmtFecha(anioAnt, corteAnt.m, corteAnt.d);
  const cerradoTxt = f.mes.size ? 'meses elegidos de ' + anioAnt + ', completos' : '01/01/' + anioAnt + ' a 31/12/' + anioAnt;
  const kpis = document.getElementById('kpis-corte');
  if (kpis) {{
    kpis.innerHTML = `
      <div class="kpi"><div class="l">Actual hasta ${{corteTxt}}</div><div class="v">${{fmtN(act)}}</div><div class="h">Año ${{anioAct}}, misma medida</div></div>
      <div class="kpi"><div class="l">Misma fecha ${{anioAnt}}</div><div class="v">${{fmtN(misma)}}</div><div class="h">Hasta ${{corteAntTxt}} · ${{fmtPct(pctMisma)}}</div></div>
      <div class="kpi"><div class="l">Año ${{anioAnt}} cerrado</div><div class="v">${{fmtN(cerrado)}}</div><div class="h">${{cerradoTxt}} · ${{fmtPct(pctCerrado)}}</div></div>
      <div class="kpi accent"><div class="l">Diferencia de corte</div><div class="v">${{fmtN(cerrado - misma)}}</div><div class="h">Lo que el año cerrado suma después del ${{corteAntTxt}}</div></div>`;
  }}
  const desc = document.querySelector('[data-panel="cCorte"] .desc');
  if (desc) {{
    desc.textContent = 'Actual hasta ' + corteTxt + ' vs ' + anioAnt + ' hasta ' + corteAntTxt + ', y vs ' + anioAnt + ' cerrado. Respeta empresa, sede, unidad, programa, técnica y meses. Doble clic para ampliar.';
  }}
  makeChart('cCorte', {{
    type: 'bar',
    data: {{
      labels: ['Actual hasta ' + corteTxt, 'Misma fecha ' + anioAnt, anioAnt + ' cerrado'],
      datasets: [{{
        label: 'Cantidad de análisis',
        data: [act, misma, cerrado],
        backgroundColor: [PAL.act, PAL.ant, PAL.var],
        borderRadius: 8,
      }}]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ display: false }}, datalabels: dlInt(), tooltip: tipNum }},
      scales: {{ y: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, x: {{ grid: {{ display: false }} }} }}
    }}
  }});
  registerChartTable('cCorte', ['Comparación', 'Cantidad', 'Variación vs actual', '% vs actual'], [
    ['Actual hasta ' + corteTxt, act, 0, 0],
    ['Misma fecha ' + anioAnt + ' (hasta ' + corteAntTxt + ')', misma, act - misma, Number(pctMisma.toFixed(1))],
    [anioAnt + ' cerrado', cerrado, act - cerrado, Number(pctCerrado.toFixed(1))],
  ]);
}}

fillFilters();
['f-empresa','f-sede','f-unidad','f-anio','f-mes','f-programa','f-tecnica'].forEach(id => {{
  document.getElementById(id).addEventListener('change', render);
}});
render();
activarModalGraficos();

function mergePuntos(listas) {{
  const map = new Map();
  for (const pts of listas) {{
    if (!Array.isArray(pts)) continue;
    for (const p of pts) {{
      const k = Number(p.anio) * 100 + Number(p.mes);
      if (!map.has(k)) map.set(k, {{ anio: p.anio, mes: p.mes, real: 0, hasR: false, yhat: 0, lo: 0, hi: 0, hasY: false }});
      const t = map.get(k);
      if (p.real != null) {{ t.real += Number(p.real) || 0; t.hasR = true; }}
      if (p.yhat != null) {{ t.yhat += Number(p.yhat) || 0; t.lo += Number(p.lo) || 0; t.hi += Number(p.hi) || 0; t.hasY = true; }}
    }}
  }}
  return [...map.values()].sort((a,b) => (a.anio*100+a.mes) - (b.anio*100+b.mes)).map(t => ({{
    anio: t.anio, mes: t.mes,
    real: t.hasR ? t.real : null,
    yhat: t.hasY ? t.yhat : null,
    lo: t.hasY ? t.lo : null,
    hi: t.hasY ? t.hi : null,
  }}));
}}
function puntosProyeccion(P) {{
  const sedes = selectedMulti('f-proy-sede');
  const progs = selectedMulti('f-proy-programa');
  if (!sedes.length && !progs.length) return P.puntos || [];
  let listas = [];
  if (sedes.length && progs.length) {{
    const cruz = P.por_sede_programa || {{}};
    for (const s of sedes) for (const p of progs) {{
      const pts = cruz[s + '||' + p];
      if (pts) listas.push(pts);
    }}
  }} else if (sedes.length) {{
    const por = P.por_sede || {{}};
    listas = sedes.map(n => por[n]).filter(a => Array.isArray(a) && a.length);
  }} else {{
    const por = P.por_programa || {{}};
    listas = progs.map(n => por[n]).filter(a => Array.isArray(a) && a.length);
  }}
  return mergePuntos(listas);
}}
function etiquetaSeleccion() {{
  const sedes = selectedMulti('f-proy-sede');
  const progs = selectedMulti('f-proy-programa');
  const labS = !sedes.length ? 'Todas las sedes' : (sedes.length === 1 ? sedes[0] : sedes.length + ' sedes');
  const labP = !progs.length ? 'Todos los programas' : (progs.length === 1 ? progs[0] : progs.length + ' programas');
  return labS + ' · ' + labP;
}}
function cortesSinModelo(P) {{
  const sedes = selectedMulti('f-proy-sede');
  const progs = selectedMulti('f-proy-programa');
  if (sedes.length && progs.length) {{
    const ok = new Set(P.sede_programa_prophet || []);
    const miss = [];
    for (const s of sedes) for (const p of progs) {{
      if (!ok.has(s + '||' + p)) miss.push(s + ' / ' + p);
    }}
    return miss;
  }}
  if (sedes.length) {{
    const ok = new Set(P.sedes_prophet || []);
    return sedes.filter(n => !ok.has(n));
  }}
  if (progs.length) {{
    const ok = new Set(P.programas_prophet || []);
    return progs.filter(n => !ok.has(n));
  }}
  return [];
}}
function fillProyAnio() {{
  const sel = document.getElementById('f-proy-anio');
  if (!sel) return;
  const P = RAW.proyeccion || {{}};
  if (!P.ok) {{
    sel.innerHTML = '<option value="">Sin proyección</option>';
    return;
  }}
  const anios = P.anios || [];
  const def = String(P.anio_default || anios[0] || '');
  sel.innerHTML = anios.map(a => '<option value="' + a + '">' + a + '</option>').join('');
  sel.value = anios.map(String).includes(def) ? def : String(anios[0] || '');
}}
function fillProyFiltros() {{
  const P = RAW.proyeccion || {{}};
  fillMulti('f-proy-sede', P.sedes || uniqueSorted(RAW.dims.s || []), selectedMulti('f-proy-sede'));
  fillMulti('f-proy-programa', P.programas || uniqueSorted(RAW.dims.p || []), selectedMulti('f-proy-programa'));
}}
function renderProyeccion() {{
  const box = document.getElementById('kpis-proy');
  const P = RAW.proyeccion || {{}};
  if (!P.ok) {{
    if (box) box.innerHTML = '<div class="kpi warn"><div class="l">Proyección</div><div class="v">No disponible</div><div class="h">' + (P.error || 'Prophet no pudo entrenarse') + '</div></div>';
    destroyChart('cProy');
    return;
  }}
  const anio = Number(document.getElementById('f-proy-anio')?.value || P.anio_default);
  const sinModelo = cortesSinModelo(P);
  const pts = puntosProyeccion(P).filter(p => p.anio === anio);
  const reals = pts.map(p => p.real == null ? null : p.real);
  const yhats = pts.map(p => p.yhat == null ? null : p.yhat);
  const ambos = pts.filter(p => p.real != null && p.yhat != null);
  const totReal = pts.filter(p => p.real != null).reduce((s, p) => s + p.real, 0);
  const totYhatAnio = pts.filter(p => p.yhat != null).reduce((s, p) => s + p.yhat, 0);
  const totYhatAmbos = ambos.reduce((s, p) => s + p.yhat, 0);
  const diff = totReal - totYhatAmbos;
  const hayPron = pts.some(p => p.yhat != null);
  const hint = sinModelo.length
    ? (sinModelo.length + ' corte(s) sin Prophet: solo real')
    : etiquetaSeleccion();
  box.innerHTML = `
    <div class="kpi"><div class="l">Real ${{anio}}</div><div class="v">${{fmtN(totReal)}}</div><div class="h">${{hint}} · hasta ${{P.hasta_real || '—'}}</div></div>
    <div class="kpi accent"><div class="l">Proyección ${{anio}}</div><div class="v">${{hayPron ? fmtN(totYhatAnio) : '—'}}</div><div class="h">${{hayPron ? 'Suma Prophet de los 12 meses' : 'Sin modelo para la selección'}}</div></div>
    <div class="kpi"><div class="l">Prophet (meses con real)</div><div class="v">${{hayPron ? fmtN(totYhatAmbos) : '—'}}</div><div class="h">${{ambos.length}} mes(es) comparables</div></div>
    <div class="kpi ${{!hayPron?'':(diff>=0?'ok':'warn')}}"><div class="l">Real − Prophet</div><div class="v">${{hayPron ? ((diff>=0?'+':'') + fmtN(diff)) : '—'}}</div><div class="h">Solo meses ya cerrados</div></div>`;
  makeChart('cProy', {{
    type: 'line',
    data: {{
      labels: pts.map(p => MESES[p.mes - 1]),
      datasets: [
        {{
          label: 'Real',
          data: reals,
          borderColor: PAL.act,
          backgroundColor: 'rgba(0,62,109,.18)',
          fill: true,
          tension: .25,
          pointRadius: 4,
          borderWidth: 3,
          spanGaps: false,
          order: 2,
        }},
        {{
          label: 'Proyección Prophet',
          data: yhats,
          borderColor: PAL.var,
          backgroundColor: PAL.var,
          borderDash: [7, 4],
          fill: false,
          tension: .25,
          pointRadius: 4,
          borderWidth: 2.5,
          spanGaps: false,
          order: 1,
        }}
      ]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false,
      plugins: {{ legend: {{ position: 'bottom' }}, datalabels: dlInt({{ minRatio: 0.08 }}), tooltip: tipNum }},
      scales: {{ y: {{ beginAtZero: true, ticks: {{ callback: v => fmtN(v) }} }}, x: {{ grid: {{ display: false }} }} }}
    }}
  }});
  registerChartTable('cProy', ['Año', 'Mes', 'Selección', 'Real', 'Proyección', 'Intervalo inf.', 'Intervalo sup.', 'Real − Prophet'], pts.map(p => [
    p.anio, MESES[p.mes - 1], etiquetaSeleccion(), p.real == null ? '' : p.real,
    p.yhat == null ? '' : p.yhat, p.lo == null ? '' : p.lo, p.hi == null ? '' : p.hi,
    (p.real == null || p.yhat == null) ? '' : (p.real - p.yhat)
  ]));
}}
function showTab(name) {{
  document.querySelectorAll('.tab-pane').forEach(p => p.classList.toggle('on', p.id === 'tab-' + name));
  document.querySelectorAll('.page-tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === name));
  requestAnimationFrame(() => Object.values(charts).forEach(c => {{ try {{ c.resize(); }} catch (e) {{}} }}));
  if (name === 'proyeccion') renderProyeccion();
}}
document.querySelectorAll('.page-tabs button').forEach(btn => {{
  btn.addEventListener('click', () => showTab(btn.dataset.tab));
}});
fillProyAnio();
fillProyFiltros();
document.getElementById('f-proy-anio')?.addEventListener('change', renderProyeccion);
document.getElementById('f-proy-sede')?.addEventListener('change', renderProyeccion);
document.getElementById('f-proy-programa')?.addEventListener('change', renderProyeccion);

function copiarConFunciones(valor) {{
  if (Array.isArray(valor)) return valor.map(copiarConFunciones);
  if (valor && typeof valor === 'object' && !(valor instanceof Date)) {{
    const out = {{}};
    Object.keys(valor).forEach(k => {{ out[k] = copiarConFunciones(valor[k]); }});
    return out;
  }}
  return valor;
}}
function agrandarNumerosModal(options, data) {{
  if (options) {{
    options.plugins = options.plugins || {{}};
    const dl = options.plugins.datalabels;
    if (dl && dl.display !== false) {{
      dl.font = Object.assign({{}}, dl.font || {{}}, {{ size: 18, weight: '700' }});
    }}
    const scales = options.scales || {{}};
    Object.keys(scales).forEach(key => {{
      const scale = scales[key];
      if (!scale) return;
      scale.ticks = scale.ticks || {{}};
      scale.ticks.font = Object.assign({{}}, scale.ticks.font || {{}}, {{ size: 15 }});
    }});
    if (options.plugins.legend) {{
      options.plugins.legend.labels = options.plugins.legend.labels || {{}};
      options.plugins.legend.labels.font = Object.assign({{}}, options.plugins.legend.labels.font || {{}}, {{ size: 14 }});
    }}
  }}
  ((data && data.datasets) || []).forEach(ds => {{
    if (!ds || !ds.datalabels) return;
    ds.datalabels.font = Object.assign({{}}, ds.datalabels.font || {{}}, {{ size: 18, weight: '700' }});
  }});
}}
function cerrarModalGrafico() {{
  const modal = document.getElementById('chart-modal');
  const slot = document.getElementById('chart-modal-slot');
  if (modalGrafico && modalGrafico.modalId) destroyChart(modalGrafico.modalId);
  if (slot) slot.innerHTML = '';
  if (modal) {{
    modal.classList.remove('on');
    modal.hidden = true;
  }}
  modalGrafico = null;
}}
function abrirModalGrafico(desde) {{
  const panel = desde && desde.closest('.panel');
  const canvas = panel && panel.querySelector('canvas');
  const src = canvas && charts[canvas.id];
  const modal = document.getElementById('chart-modal');
  const slot = document.getElementById('chart-modal-slot');
  if (!panel || !canvas || !src || !modal || !slot) return;
  if (panel.closest('#chart-modal')) return;
  cerrarModalGrafico();
  const title = panel.querySelector('h2');
  document.getElementById('chart-modal-title').textContent = title ? title.textContent : 'Gráfico ampliado';
  const modalId = canvas.id + '-amp';
  const clone = panel.cloneNode(true);
  clone.querySelectorAll('.chart-hint').forEach(el => el.remove());
  const cloneCanvas = clone.querySelector('canvas');
  cloneCanvas.id = modalId;
  cloneCanvas.removeAttribute('width');
  cloneCanvas.removeAttribute('height');
  cloneCanvas.style.width = '';
  cloneCanvas.style.height = '';
  const wrap = clone.querySelector('.chart-table-wrap');
  const srcWrap = document.getElementById('tbl-' + canvas.id);
  if (wrap) {{
    wrap.id = 'tbl-' + modalId;
    if (srcWrap) {{
      wrap.innerHTML = srcWrap.innerHTML;
      wrap.classList.toggle('show', srcWrap.classList.contains('show'));
    }}
  }}
  const srcBox = panel.querySelector('.chart-box');
  const cloneBox = clone.querySelector('.chart-box');
  if (srcBox && cloneBox) cloneBox.style.display = srcBox.style.display;
  clone.querySelectorAll('[data-target]').forEach(btn => {{ btn.dataset.target = modalId; }});
  clone.dataset.panel = modalId;
  slot.appendChild(clone);
  const data = copiarConFunciones(src.config.data);
  const options = copiarConFunciones(src.config.options || {{}});
  agrandarNumerosModal(options, data);
  options.responsive = true;
  options.maintainAspectRatio = false;
  modal.hidden = false;
  modal.classList.add('on');
  charts[modalId] = new Chart(cloneCanvas, {{ type: src.config.type, data, options }});
  modalGrafico = {{ modalId, id: canvas.id }};
  requestAnimationFrame(() => {{
    try {{ charts[modalId] && charts[modalId].resize(); }} catch (e) {{}}
  }});
}}
function activarModalGraficos() {{
  document.querySelectorAll('.chart-box').forEach(box => {{
    if (!box.parentNode.querySelector('.chart-hint')) {{
      const hint = document.createElement('p');
      hint.className = 'chart-hint';
      hint.textContent = 'Doble clic para ampliar. En grande también puedes ver la tabla, copiar y bajar Excel.';
      box.insertAdjacentElement('afterend', hint);
    }}
    box.addEventListener('dblclick', (e) => {{
      e.preventDefault();
      abrirModalGrafico(box);
    }});
    const tabla = box.parentNode.querySelector('.chart-table-wrap');
    tabla?.addEventListener('dblclick', (e) => {{
      e.preventDefault();
      abrirModalGrafico(tabla);
    }});
  }});
  const modal = document.getElementById('chart-modal');
  document.getElementById('chart-modal-close')?.addEventListener('click', cerrarModalGrafico);
  modal?.addEventListener('click', (e) => {{
    if (e.target === modal) cerrarModalGrafico();
  }});
  document.addEventListener('keydown', (e) => {{
    if (e.key === 'Escape') cerrarModalGrafico();
  }});
}}
</script>
</body>
</html>
"""


def main() -> None:
    print("El archivo Power BI no se modifica. La cantidad es la medida del informe, no fac_n_analisis.")
    datos = consultar_cantidad()
    payload = {
        "generado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "servidor": "Power BI",
        "base": PBIX_PATH.name,
        "vista": "Cantidad de análisis ACT",
        **datos,
    }
    OUT_HTML.write_text(render_html(payload), encoding="utf-8")
    print(f"OK -> {OUT_HTML}")
    print(f"  Grupos: {datos['n_grupos']:,} · Análisis: {datos['total']:,} · Año default: {datos['anio_default']}")
    print(f"  Diario: {len(datos.get('diario') or []):,} grupos")
    print(f"  ELF (sin multiplex): {datos.get('n_elf', 0):,} grupos · {datos.get('total_elf', 0):,} análisis")
    proy = datos.get("proyeccion") or {}
    if proy.get("ok"):
        print(f"  Prophet OK · real hasta {proy.get('hasta_real')} · años {proy.get('anios')} · sedes {len(proy.get('sedes') or [])} ({len(proy.get('sedes_prophet') or [])} con modelo) · programas {len(proy.get('programas') or [])} ({len(proy.get('programas_prophet') or [])} con modelo)")
    else:
        print(f"  Prophet no disponible: {proy.get('error')}")


if __name__ == "__main__":
    main()
