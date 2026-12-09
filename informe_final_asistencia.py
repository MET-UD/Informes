#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
INFORME FINAL DE ASISTENCIA (Microsoft Teams)
=============================================

Lee los informes de asistencia que descarga Teams (un .csv por sesión) y genera
un único Excel con dos hojas:

  * Consolidado : una fila por persona y sesión (todos los datos, ya limpios).
  * Análisis    : matriz de minutos por persona y sesión, nivel de asistencia,
                  indicadores generales y un gráfico (todo con fórmulas).

USO
---
    pip install openpyxl

    python informe_final_asistencia.py archivo1.csv archivo2.csv ...
    python informe_final_asistencia.py carpeta_con_los_csv/
    python informe_final_asistencia.py *.csv -o Mi_informe.xlsx
    python informe_final_asistencia.py *.csv --min-asistencia 5

Si no se indica ningún archivo, usa todos los .csv de la carpeta actual.
Máximo 16 sesiones (se puede cambiar en MAX_SESIONES).
"""

import argparse
import glob
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col_letra


# =============================================================================
# 1. CONFIGURACIÓN  (lo que normalmente querrás ajustar está aquí)
# =============================================================================
MAX_SESIONES = 100            # máximo de sesiones (reuniones distintas) permitidas
UMBRAL_ALTA = 0.85           # % de sesiones para nivel de asistencia "Alta"
UMBRAL_MEDIA = 0.60          # % de sesiones para nivel "Media" (por debajo: "Baja")
MIN_ASISTENCIA = 0           # minutos mínimos para contar una asistencia (> este valor)

# Si el nombre de una conexión SIN correo contiene alguna de estas palabras,
# se considera un bot / asistente de IA y se excluye del análisis.
PALABRAS_BOT = ("read.ai", "read ai", "fireflies", "meeting intelligence",
                "assistant", "notetaker", "otter.ai", "copilot")

# Cuentas institucionales (soporte, cuenta del programa...) que se excluyen del
# análisis. Se pueden poner correos completos o palabras presentes en el correo.
CUENTAS_INSTITUCIONALES = ("edutecno@", "soportemet@", "soporte")

# Asignaciones manuales para conexiones sin correo que el programa no logre
# identificar solo.  Formato:  "nombre tal como aparece": "correo@dominio"
#   ALIAS_MANUAL = {"Raquel Sabogal": "lfrojass@udistrital.edu.co"}
ALIAS_MANUAL = {}

# Colores pastel (iguales a los informes anteriores)
AZUL, MENTA, DURAZNO, LAVANDA, GRIS, AMARILLO = (
    "DCEBFA", "DFF2E6", "FDEBD9", "E8E4F5", "F5F5F5", "FFF8DC")
FUENTE = "Arial"


# =============================================================================
# 2. UTILIDADES DE LECTURA (texto, duraciones, fechas, nombres)
# =============================================================================
def leer_texto(ruta):
    """Teams exporta los CSV en UTF-16 con tabuladores; se prueban varias
    codificaciones por si algún archivo viene distinto."""
    for codificacion in ("utf-16", "utf-8-sig", "latin-1"):
        try:
            with open(ruta, encoding=codificacion) as f:
                texto = f.read()
            if "Participantes" in texto or "participantes" in texto:
                return texto.replace("\r", "")
        except (UnicodeError, UnicodeDecodeError):
            continue
    raise ValueError("no se pudo leer (¿es un informe de asistencia de Teams?)")


def parsear_duracion(texto):
    """'3 h 44 min 43 s' / '11s' / '3 h 38s'  ->  segundos (int)."""
    t = re.sub(r"\s+", " ", str(texto))          # normaliza espacios (incluye \xa0)
    def num(patron):
        m = re.search(patron, t)
        return int(m.group(1)) if m else 0
    return num(r"(\d+)\s*h") * 3600 + num(r"(\d+)\s*min") * 60 + num(r"(\d+)\s*s(?![a-z])")


def parsear_fecha(texto):
    """'11/23/26, 5:56:42 PM'  ->  datetime."""
    for formato in ("%m/%d/%y, %I:%M:%S %p", "%m/%d/%Y, %I:%M:%S %p",
                    "%d/%m/%y, %H:%M:%S", "%d/%m/%Y, %H:%M:%S"):
        try:
            return datetime.strptime(str(texto).strip(), formato)
        except ValueError:
            continue
    raise ValueError(f"formato de fecha no reconocido: {texto!r}")


def tokens_nombre(nombre):
    """Convierte un nombre en un conjunto de palabras comparables:
    sin tildes, mayúsculas, sin '(No comprobado)'/'(Externo)', sin iniciales sueltas.
    Así 'camilo sua (No comprobado)' queda como {CAMILO, SUA}."""
    n = re.sub(r"\(.*?\)", " ", nombre)
    n = unicodedata.normalize("NFD", n)
    n = "".join(c for c in n if unicodedata.category(c) != "Mn")
    palabras = re.sub(r"[^A-Za-z ]", " ", n).upper().split()
    return frozenset(p for p in palabras if len(p) > 1)


# =============================================================================
# 3. LECTURA DE UN INFORME DE TEAMS (.csv)
# =============================================================================
def leer_informe(ruta):
    """Devuelve un diccionario con el resumen de la reunión y sus participantes.
    El informe tiene 3 secciones: 1. Resumen, 2. Participantes, 3. Actividades.
    Solo se usan las dos primeras."""
    seccion, resumen, filas, cabecera = 0, {}, [], None
    for linea in leer_texto(ruta).split("\n"):
        if re.match(r"^[123]\.", linea):                 # cambio de sección
            seccion, cabecera = int(linea[0]), None
            continue
        if not linea.strip():
            continue
        c = linea.split("\t")
        if seccion == 1:                                  # "clave <tab> valor"
            if len(c) > 1:
                resumen[c[0].strip()] = c[1].strip().strip('"')
        elif seccion == 2:
            if cabecera is None:                          # primera línea = encabezados
                cabecera = {nombre.strip(): i for i, nombre in enumerate(c)}
                continue
            def campo(*claves):
                for k in claves:
                    i = cabecera.get(k)
                    if i is not None and i < len(c) and c[i].strip():
                        return c[i].strip()
                return ""
            salida = parsear_fecha(campo("Última salida"))
            segundos = parsear_duracion(campo("Duración de la reunión", "Duración"))
            entrada_txt = campo("Primera entrada")        # a veces Teams la deja vacía
            entrada = parsear_fecha(entrada_txt) if entrada_txt else salida - timedelta(seconds=segundos)
            filas.append(dict(nombre=campo("Nombre"), correo=campo("Correo electrónico").lower(),
                              rol=campo("Rol"), entrada=entrada, salida=salida, seg=segundos))
    if "Hora de inicio" not in resumen or not filas:
        raise ValueError("no tiene las secciones esperadas (Resumen / Participantes)")
    return dict(archivo=os.path.basename(ruta),
                titulo=resumen.get("Título de la reunión", ""),
                inicio=parsear_fecha(resumen["Hora de inicio"]),
                duracion_seg=parsear_duracion(resumen.get("Duración de la reunión", "0")),
                filas=filas)


def reunir_sesiones(rutas):
    """Lee todos los archivos y descarta duplicados.
      * Mismo inicio de reunión  -> es el mismo informe descargado dos veces (se ignora).
      * Misma fecha, distinto inicio -> se conserva la reunión con más participantes
        (el análisis trabaja con una columna por fecha) y se avisa."""
    por_inicio, avisos = {}, []
    for ruta in rutas:
        try:
            s = leer_informe(ruta)
        except Exception as e:
            avisos.append(f"  - {os.path.basename(ruta)}: omitido ({e})")
            continue
        if s["inicio"] in por_inicio:
            avisos.append(f"  - {s['archivo']}: duplicado de {por_inicio[s['inicio']]['archivo']} (se usa una sola vez)")
        else:
            por_inicio[s["inicio"]] = s
    por_fecha = {}
    for s in sorted(por_inicio.values(), key=lambda x: x["inicio"]):
        d = s["inicio"].date()
        if d in por_fecha:
            mejor = max(por_fecha[d], s, key=lambda x: len(x["filas"]))
            peor = s if mejor is por_fecha[d] else por_fecha[d]
            avisos.append(f"  - {peor['archivo']}: otra reunión el mismo día; se conserva {mejor['archivo']}")
            por_fecha[d] = mejor
        else:
            por_fecha[d] = s
    return [por_fecha[d] for d in sorted(por_fecha)], avisos


# =============================================================================
# 4. LIMPIEZA: clasificar conexiones, asignar sin-correo, unificar correos, solapes
# =============================================================================
def preparar_registros(sesiones):
    """Aplana las sesiones en una lista de registros y los limpia."""
    regs = []
    for s in sesiones:
        for f in s["filas"]:
            regs.append(dict(f, fecha=datetime(s["inicio"].year, s["inicio"].month, s["inicio"].day),
                             tipo="Participante", obs="", contado=f["seg"] / 60))

    # 4.1 Cuentas institucionales y bots
    for r in regs:
        nombre_min = r["nombre"].lower()
        if any(p in r["correo"] for p in CUENTAS_INSTITUCIONALES if r["correo"]) or \
           (not r["correo"] and "soporte" in nombre_min):
            r["tipo"], r["obs"] = "Cuenta institucional", "Cuenta institucional/soporte; excluida del análisis"
        elif not r["correo"] and any(p in nombre_min for p in PALABRAS_BOT):
            r["tipo"], r["obs"] = "Bot / asistente IA", "Bot / asistente IA sin correo; excluido del análisis"

    # 4.2 Unificar correos alternos de una misma persona (p. ej. cuenta externa y
    #     cuenta institucional): mismo nombre (ignorando orden/tildes) y distinto correo.
    por_nombre = defaultdict(Counter)
    for r in regs:
        if r["tipo"] == "Participante" and r["correo"]:
            por_nombre[tokens_nombre(r["nombre"])][r["correo"]] += 1
    for toks, cuentas in por_nombre.items():
        if len(toks) >= 2 and len(cuentas) > 1:
            # la cuenta principal es la más frecuente (a igual frecuencia, la institucional)
            principal = max(cuentas, key=lambda m: (cuentas[m], m.endswith("udistrital.edu.co")))
            for r in regs:
                if r["tipo"] == "Participante" and r["correo"] in cuentas and r["correo"] != principal \
                        and tokens_nombre(r["nombre"]) == toks:
                    r["obs"] = f"Correo alterno ({r['correo']}); unificado con {principal}"
                    r["correo"] = principal

    # 4.3 Conexiones SIN correo: se asignan a la cuenta verificada cuyo nombre
    #     contiene todas las palabras del nombre sin verificar ('camilo sua' ->
    #     'IVAN CAMILO SUA BARRERA'). Si hay 0 o varias coincidencias, queda "Sin identificar".
    verificados = {}
    for r in regs:
        if r["tipo"] == "Participante" and r["correo"]:
            verificados.setdefault(r["correo"], tokens_nombre(r["nombre"]))
    manual = {tokens_nombre(k): v.lower() for k, v in ALIAS_MANUAL.items()}
    for r in regs:
        if r["tipo"] != "Participante" or r["correo"]:
            continue
        toks = tokens_nombre(r["nombre"])
        if toks in manual:
            destino = [manual[toks]]
        else:
            destino = [m for m, t in verificados.items() if len(toks) >= 2 and toks <= t]
        if len(destino) == 1:
            r["correo"] = destino[0]
            r["obs"] = "Conexión sin verificar (sin correo); asignada a la cuenta verificada de la misma persona (por coincidencia de nombre)"
        else:
            r["tipo"] = "Sin identificar"
            r["obs"] = "Conexión sin correo que no se pudo asociar a ningún participante; excluida del análisis"

    # 4.4 Conexiones solapadas de una misma persona el mismo día (dos dispositivos,
    #     reconexiones...): si se cruzan en el tiempo solo se cuenta la más larga;
    #     si son consecutivas, se suman.
    grupos = defaultdict(list)
    for i, r in enumerate(regs):
        if r["tipo"] == "Participante":
            grupos[(r["fecha"], r["correo"])].append(i)
    for idx in grupos.values():
        if len(idx) < 2:
            continue
        idx.sort(key=lambda i: regs[i]["entrada"])
        bloques, actual, fin = [], [idx[0]], regs[idx[0]]["salida"]
        for i in idx[1:]:
            if regs[i]["entrada"] < fin:
                actual.append(i); fin = max(fin, regs[i]["salida"])
            else:
                bloques.append(actual); actual = [i]; fin = regs[i]["salida"]
        bloques.append(actual)
        for b in bloques:
            if len(b) > 1:
                mayor = max(b, key=lambda i: regs[i]["seg"])
                for i in b:
                    if i != mayor:
                        regs[i]["contado"] = 0
                        regs[i]["obs"] = "Conexión solapada con otra del mismo participante; no se suma"

    orden = {"Participante": 0, "Cuenta institucional": 1, "Bot / asistente IA": 2, "Sin identificar": 3}
    regs.sort(key=lambda r: (r["fecha"], orden[r["tipo"]], r["entrada"]))
    return regs


def nombre_canonico(regs):
    """Para cada correo elige el nombre más repetido (a igualdad, el que tiene tildes)."""
    nombres = defaultdict(Counter)
    for r in regs:
        if r["tipo"] == "Participante" and not r["obs"].startswith(("Conexión sin verificar", "Correo alterno")):
            nombres[r["correo"]][r["nombre"]] += 1
    for r in regs:                                   # correos que solo tienen conexiones asignadas
        if r["tipo"] == "Participante":
            nombres.setdefault(r["correo"], Counter())[r["nombre"]] += 0
    res = {}
    for correo, c in nombres.items():
        res[correo] = sorted(c.items(), key=lambda kv: (-kv[1], -sum(ord(ch) > 127 for ch in kv[0]), kv[0]))[0][0]
    return res


# =============================================================================
# 5. CONSTRUCCIÓN DEL EXCEL
# =============================================================================
def relleno(hexcolor):
    return PatternFill("solid", start_color=hexcolor, end_color=hexcolor)


def construir_excel(sesiones, regs, salida, min_asistencia):
    borde_fino = Side(style="thin", color="D9D9D9")
    borde = Border(left=borde_fino, right=borde_fino, top=borde_fino, bottom=borde_fino)
    azul_texto = "2F4B6B"
    wb = Workbook()

    # ---------------- Hoja 1: CONSOLIDADO ----------------
    ws = wb.active
    ws.title = "Consolidado"
    ws.append(["Fecha", "Nombre", "Correo electrónico", "Rol", "Tipo", "Primera entrada",
               "Última salida", "Duración conexión (min)", "Tiempo contado (min)", "Observación"])
    for r in regs:
        ws.append([r["fecha"], r["nombre"], r["correo"], r["rol"], r["tipo"], r["entrada"],
                   r["salida"], round(r["seg"] / 60, 2), round(r["contado"], 2), r["obs"]])
    n = len(regs) + 1                                   # última fila con datos
    for c in ws[1]:                                     # encabezado
        c.font = Font(name=FUENTE, bold=True, color=azul_texto); c.fill = relleno(AZUL); c.border = borde
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for fila in ws.iter_rows(min_row=2, max_row=n):     # cuerpo
        for c in fila:
            c.font = Font(name=FUENTE, size=10); c.border = borde
        fila[0].number_format = "dd/mm/yyyy"
        fila[5].number_format = fila[6].number_format = "dd/mm/yyyy hh:mm:ss"
        fila[7].number_format = fila[8].number_format = "0.0"
        if fila[4].value != "Participante":             # excluidos del análisis: en gris
            for c in fila:
                c.fill = relleno(GRIS); c.font = Font(name=FUENTE, size=10, italic=True, color="7F7F7F")
    for letra, ancho in zip("ABCDEFGHIJ", [12, 44, 32, 13, 20, 20, 20, 14, 14, 62]):
        ws.column_dimensions[letra].width = ancho
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{n}"
    ws.row_dimensions[1].height = 32

    # ---------------- Hoja 2: ANÁLISIS ----------------
    wa = wb.create_sheet("Análisis")
    wa.sheet_view.showGridLines = False
    fechas = [datetime(s["inicio"].year, s["inicio"].month, s["inicio"].day) for s in sesiones]
    nd = len(fechas)
    canon = nombre_canonico(regs)
    personas = sorted((canon[m], m) for m in canon)     # (nombre, correo) ordenado por nombre
    titulo = sesiones[0]["titulo"] or "Informe de asistencia"

    # 5.1 Título y parámetros editables (celdas amarillas)
    wa["A1"] = f"Informe final de asistencia – {titulo}"
    wa["A1"].font = Font(name=FUENTE, size=15, bold=True, color=azul_texto)
    wa["A2"] = (f"Fuente: hoja Consolidado ({nd} informe(s) de Teams). Excluye bots y cuentas institucionales. "
                "Los minutos se recalculan con fórmulas y se limitan a la duración de cada reunión.")
    wa["A2"].font = Font(name=FUENTE, size=9, italic=True, color="7F7F7F")
    parametros = [("Umbral asistencia ALTA (≥)", UMBRAL_ALTA, "0%"),
                  ("Umbral asistencia MEDIA (≥)", UMBRAL_MEDIA, "0%"),
                  ("Minutos mínimos para contar una asistencia (>)", min_asistencia, "0")]
    for i, (texto, valor, formato) in enumerate(parametros):
        fila = 4 + i
        wa[f"A{fila}"] = texto; wa[f"A{fila}"].font = Font(name=FUENTE, size=10)
        c = wa[f"C{fila}"]; c.value = valor; c.number_format = formato
        c.font = Font(name=FUENTE, size=10, bold=True, color="0000FF")
        c.fill = relleno(AMARILLO); c.border = borde
    wa["D4"] = "← editable"; wa["D4"].font = Font(name=FUENTE, size=9, italic=True, color="7F7F7F")

    # 5.2 Encabezado de la matriz: Participante | Correo | una columna por fecha | resumen
    h0 = 8                                              # fila del encabezado
    wa.cell(h0 - 1, 1, "Minutos conectados por sesión").font = Font(name=FUENTE, size=12, bold=True, color=azul_texto)
    encabezados = ["Participante", "Correo"] + [None] * nd + [
        "Sesiones asistidas", "Total (min)", "Promedio min/sesión asistida", "% asistencia", "Nivel"]
    for i, h in enumerate(encabezados, 1):
        c = wa.cell(h0, i, h)
        if h is None:                                   # columnas de fechas
            c.value = fechas[i - 3]; c.number_format = "dd/mm"
        c.font = Font(name=FUENTE, bold=True, color=azul_texto)
        c.fill = relleno(MENTA if 3 <= i <= 2 + nd else AZUL if i < 3 else LAVANDA)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = borde
    wa.row_dimensions[h0].height = 42

    pri, ult = h0 + 1, h0 + len(personas)               # primera/última fila de personas
    fila_resumen = ult + 1                              # filas de totales bajo la matriz
    fila_duracion = fila_resumen + 3                    # fila 'Duración reunión (min)'
    c1, cN = col_letra(3), col_letra(2 + nd)            # primera/última columna de fechas
    cS, cT, cP, cPct, cNv = [col_letra(3 + nd + i) for i in range(5)]
    condicion = '">"&$C$6'                              # una asistencia cuenta si minutos > C6

    # 5.3 Una fila por persona: minutos por sesión (SUMIFS sobre Consolidado) + resumen
    for k, (nombre, correo) in enumerate(personas):
        r = pri + k
        wa.cell(r, 1, nombre); wa.cell(r, 2, correo)
        for j in range(nd):
            col = col_letra(3 + j)
            # minutos de esa persona en esa fecha, sin pasar de la duración de la reunión
            wa.cell(r, 3 + j, (f'=MIN({col}${fila_duracion},SUMIFS(Consolidado!$I$2:$I${n},'
                               f'Consolidado!$C$2:$C${n},$B{r},Consolidado!$A$2:$A${n},{col}${h0},'
                               f'Consolidado!$E$2:$E${n},"Participante"))')).number_format = '0;-0;"–"'
        wa[f"{cS}{r}"] = f"=COUNTIF({c1}{r}:{cN}{r},{condicion})"
        wa[f"{cT}{r}"] = f"=SUM({c1}{r}:{cN}{r})"; wa[f"{cT}{r}"].number_format = "#,##0"
        wa[f"{cP}{r}"] = f"=IF({cS}{r}=0,0,{cT}{r}/{cS}{r})"; wa[f"{cP}{r}"].number_format = "0"
        wa[f"{cPct}{r}"] = f"={cS}{r}/{nd}"; wa[f"{cPct}{r}"].number_format = "0%"
        wa[f"{cNv}{r}"] = f'=IF({cPct}{r}>=$C$4,"Alta",IF({cPct}{r}>=$C$5,"Media","Baja"))'
        for i in range(1, len(encabezados) + 1):
            c = wa.cell(r, i); c.font = Font(name=FUENTE, size=10); c.border = borde
            if i > 2:
                c.alignment = Alignment(horizontal="center")

    # 5.4 Filas de totales por sesión (asistentes, promedio, %, duración de la reunión)
    duraciones = [s["duracion_seg"] / 60 for s in sesiones]
    filas_resumen = [
        ("Asistentes", lambda col: f"=COUNTIF({col}{pri}:{col}{ult},{condicion})", "0"),
        ("Promedio min (asistentes)", lambda col: f"=IF({col}{fila_resumen}=0,0,SUM({col}{pri}:{col}{ult})/{col}{fila_resumen})", "0"),
        ("% del grupo que asistió", lambda col: f"={col}{fila_resumen}/COUNTA($A${pri}:$A${ult})", "0%"),
        ("Duración reunión (min)", None, "0")]
    for i, (etiqueta, formula, formato) in enumerate(filas_resumen):
        r = fila_resumen + i
        for j in range(1, len(encabezados) + 1):
            c = wa.cell(r, j); c.fill = relleno(DURAZNO); c.border = borde; c.font = Font(name=FUENTE, size=10)
        wa.cell(r, 1, etiqueta).font = Font(name=FUENTE, bold=True, size=10, color=azul_texto)
        for j in range(nd):
            col = col_letra(3 + j); c = wa.cell(r, 3 + j)
            if formula:
                c.value = formula(col)
            else:                                       # dato de entrada (azul, editable)
                c.value = round(duraciones[j], 1); c.font = Font(name=FUENTE, size=10, color="0000FF")
            c.number_format = formato; c.alignment = Alignment(horizontal="center")
    wa.cell(fila_resumen + 4, 1, "Duración reunión: dato del resumen de cada informe (azul = dato de entrada, "
            "editable). Limita los minutos de cada persona.").font = Font(name=FUENTE, size=9, italic=True, color="7F7F7F")

    # 5.5 Formatos condicionales (colores claros)
    wa.conditional_formatting.add(f"{c1}{pri}:{cN}{ult}", ColorScaleRule(
        start_type="num", start_value=0, start_color="FFFFFF", mid_type="num", mid_value=90,
        mid_color="E3F4EA", end_type="num", end_value=240, end_color="A8DBBD"))
    for nivel, color in (("Alta", "D4EFDF"), ("Media", "FFF2CC"), ("Baja", "F8D7DA")):
        wa.conditional_formatting.add(f"{cNv}{pri}:{cNv}{ult}", CellIsRule(
            operator="equal", formula=[f'"{nivel}"'], fill=relleno(color)))
    wa.conditional_formatting.add(f"{cPct}{pri}:{cPct}{ult}", ColorScaleRule(
        start_type="num", start_value=0, start_color="FDECEC", end_type="num", end_value=1, end_color="D4EFDF"))
    wa.column_dimensions["A"].width = 40; wa.column_dimensions["B"].width = 30
    for j in range(nd):
        wa.column_dimensions[col_letra(3 + j)].width = 9
    for c in (cS, cT, cP, cPct, cNv):
        wa.column_dimensions[c].width = 15

    # 5.6 Indicadores generales
    k0 = fila_resumen + 6
    wa.cell(k0, 1, "Indicadores generales").font = Font(name=FUENTE, size=12, bold=True, color=azul_texto)
    indicadores = [
        ("Sesiones analizadas", f"={nd}", "0"),
        ("Participantes únicos", f"=COUNTA(A{pri}:A{ult})", "0"),
        ("Promedio de asistentes por sesión", f"=AVERAGE({c1}{fila_resumen}:{cN}{fila_resumen})", "0.0"),
        ("Asistencia promedio por persona", f"=AVERAGE({cPct}{pri}:{cPct}{ult})", "0%"),
        ("Personas con asistencia Alta", f'=COUNTIF({cNv}{pri}:{cNv}{ult},"Alta")', "0"),
        ("Personas con asistencia Media", f'=COUNTIF({cNv}{pri}:{cNv}{ult},"Media")', "0"),
        ("Personas con asistencia Baja", f'=COUNTIF({cNv}{pri}:{cNv}{ult},"Baja")', "0"),
        ("Tiempo total acumulado (horas)", f"=SUM({cT}{pri}:{cT}{ult})/60", "#,##0.0"),
        ("Sesión con más asistentes", (f'=TEXT(INDEX({c1}{h0}:{cN}{h0},MATCH(MAX({c1}{fila_resumen}:{cN}{fila_resumen}),'
                                       f'{c1}{fila_resumen}:{cN}{fila_resumen},0)),"dd/mm/yyyy")'), "@"),
        ("Sesión con menos asistentes", (f'=TEXT(INDEX({c1}{h0}:{cN}{h0},MATCH(MIN({c1}{fila_resumen}:{cN}{fila_resumen}),'
                                         f'{c1}{fila_resumen}:{cN}{fila_resumen},0)),"dd/mm/yyyy")'), "@")]
    for i, (etiqueta, formula, formato) in enumerate(indicadores, 1):
        r = k0 + i
        for j in (1, 2, 3):
            wa.cell(r, j).fill = relleno(LAVANDA); wa.cell(r, j).border = borde
        wa.cell(r, 1, etiqueta).font = Font(name=FUENTE, size=10)
        v = wa.cell(r, 3, formula); v.number_format = formato
        v.font = Font(name=FUENTE, size=10, bold=True); v.alignment = Alignment(horizontal="center")

    # 5.7 Gráfico de asistentes por sesión
    g = BarChart(); g.type = "col"; g.title = "Asistentes por sesión"; g.style = 10
    g.add_data(Reference(wa, min_col=3, max_col=2 + nd, min_row=fila_resumen), from_rows=True, titles_from_data=False)
    g.set_categories(Reference(wa, min_col=3, max_col=2 + nd, min_row=h0))
    g.legend = None; g.y_axis.title = "Personas"; g.height = 7.5; g.width = max(18, 0.7 * nd + 6)
    g.series[0].graphicalProperties.solidFill = "A8D5BA"
    g.x_axis.number_format = "dd/mm"; g.x_axis.delete = False; g.y_axis.delete = False
    wa.add_chart(g, f"E{k0}")
    wa.freeze_panes = f"C{h0 + 1}"
    wb.save(salida)


# =============================================================================
# 6. FUNCIÓN PRINCIPAL REUTILIZABLE  (la usan la línea de comandos y la página web)
# =============================================================================
def generar_informe(rutas, salida=None, min_asistencia=MIN_ASISTENCIA):
    """Lee los .csv, limpia los datos y escribe el Excel. Devuelve un resumen (dict)
    con la ruta de salida, conteos y avisos. Lanza ValueError si no se puede generar."""
    sesiones, avisos = reunir_sesiones(rutas)
    if not sesiones:
        raise ValueError("Ningún archivo se pudo leer:\n" + "\n".join(avisos))
    if len(sesiones) > MAX_SESIONES:
        raise ValueError(f"Hay {len(sesiones)} sesiones distintas y el máximo permitido es {MAX_SESIONES}. "
                         "Reduce los archivos o cambia MAX_SESIONES al inicio del script.")
    regs = preparar_registros(sesiones)
    if salida is None:      # nombre automático a partir del título de la reunión
        slug = re.sub(r"[^A-Za-z0-9]+", "_", unicodedata.normalize(
            "NFD", sesiones[0]["titulo"]).encode("ascii", "ignore").decode()).strip("_")
        salida = f"Informe_final_{slug or 'asistencia'}.xlsx"
    construir_excel(sesiones, regs, salida, min_asistencia)
    return dict(
        salida=salida,
        sesiones=len(sesiones),
        desde=f"{sesiones[0]['inicio']:%d/%m/%Y}", hasta=f"{sesiones[-1]['inicio']:%d/%m/%Y}",
        titulo=sesiones[0]["titulo"],
        participantes=len({r["correo"] for r in regs if r["tipo"] == "Participante"}),
        excluidos=dict(Counter(r["tipo"] for r in regs if r["tipo"] != "Participante")),
        sin_identificar=sorted({r["nombre"] for r in regs if r["tipo"] == "Sin identificar"}),
        avisos=[a.strip(" -") for a in avisos])


# =============================================================================
# 7. LÍNEA DE COMANDOS
# =============================================================================
def recolectar_rutas(entradas):
    """Acepta archivos, comodines (*.csv) y carpetas; sin argumentos usa la carpeta actual."""
    rutas = []
    for e in (entradas or ["."]):
        if os.path.isdir(e):
            rutas += glob.glob(os.path.join(e, "*.csv"))
        else:
            rutas += glob.glob(e) or [e]
    return sorted(set(rutas))


def main():
    ap = argparse.ArgumentParser(description="Genera el informe final de asistencia a partir de informes CSV de Teams.")
    ap.add_argument("archivos", nargs="*", help="archivos .csv, comodines o carpeta (por defecto: carpeta actual)")
    ap.add_argument("-o", "--salida", help="nombre del Excel de salida (por defecto se arma con el título de la reunión)")
    ap.add_argument("--min-asistencia", type=float, default=MIN_ASISTENCIA,
                    help="minutos mínimos para contar una asistencia (por defecto 0)")
    args = ap.parse_args()
    rutas = recolectar_rutas(args.archivos)
    if not rutas:
        sys.exit("No se encontraron archivos .csv.")
    try:
        r = generar_informe(rutas, args.salida, args.min_asistencia)
    except ValueError as e:
        sys.exit(str(e))
    print(f"Listo: {r['salida']}")
    print(f"  Sesiones: {r['sesiones']}  ({r['desde']} a {r['hasta']})")
    print(f"  Participantes únicos: {r['participantes']}")
    if r["excluidos"]:
        print("  Excluidos del análisis: " + ", ".join(f"{v} {k}" for k, v in r["excluidos"].items()))
    if r["sin_identificar"]:
        print("  Sin identificar (agrégalos a ALIAS_MANUAL si son alguien): " + "; ".join(r["sin_identificar"]))
    if r["avisos"]:
        print("Avisos:"); print("\n".join("  - " + a for a in r["avisos"]))
    print("Nota: abre el archivo en Excel para que se calculen las fórmulas.")


if __name__ == "__main__":
    main()
