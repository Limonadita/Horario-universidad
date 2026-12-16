# -*- coding: utf-8 -*-
"""
Armador de horario universitario (UdeA) - Streamlit
Ejecutar con:  streamlit run app.py
"""
import hashlib
import html as htmlmod
import io
import json
import math
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

# ----------------------------------------------------------------------------
# Configuración general
# ----------------------------------------------------------------------------
BASE_DIR = Path(__file__).parent
CACHE_FILE = BASE_DIR / "datos_guardados.csv"
FONT_DIR = BASE_DIR / "fonts"


# Facultades de la página de cupos (número que usa la página -> nombre)
FACULTADES = {
    "17": "Corporación Ambiental", "85": "Corporación de Ciencias Básicas Biomédicas",
    "13": "Escuela de Idiomas", "45": "Escuela de Microbiología",
    "80": "Escuela de Nutrición y Dietética", "55": "Escuela Interamericana de Bibliotecología",
    "2": "Facultad de Artes", "50": "Facultad de Ciencias Agrarias",
    "15": "Facultad de Ciencias Económicas", "3": "Facultad de Ciencias Exactas y Naturales",
    "40": "Facultad de Ciencias Farmacéuticas y Alimentarias",
    "9": "Facultad de Ciencias Sociales y Humanas", "12": "Facultad de Comunicaciones y Filología",
    "10": "Facultad de Derecho y Ciencias Políticas", "20": "Facultad de Educación",
    "60": "Facultad de Enfermería", "25": "Facultad de Ingeniería", "30": "Facultad de Medicina",
    "35": "Facultad de Odontología", "70": "Facultad Nacional de Salud Pública",
    "11": "Instituto de Estudios Políticos", "16": "Instituto de Estudios Regionales",
    "14": "Instituto de Filosofía", "75": "Instituto Universitario de Educación Física y Deportes",
    "90": "Vicerrectoría de Docencia",
}

DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
PALETA = [
    "#E57373", "#64B5F6", "#81C784", "#FFB74D", "#BA68C8", "#4DB6AC",
    "#F06292", "#A1887F", "#7986CB", "#DCE775", "#4DD0E1", "#FF8A65",
]
COLUMNAS = ["facultad", "programa", "codigo", "materia", "grupo",
            "profesor", "horario", "aula", "cupos"]


# ----------------------------------------------------------------------------
# Utilidades de texto
# ----------------------------------------------------------------------------
def norm(s):
    """Minúsculas, sin tildes y sin espacios repetidos."""
    if s is None or (isinstance(s, float) and math.isnan(s)):
        return ""
    s = unicodedata.normalize("NFD", str(s))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().lower()


def prof_corto(profesor):
    """'A, B, C' -> 'A (+2)' para que quepa en los bloques del horario."""
    nombres = [x.strip() for x in str(profesor or "").split(",") if x.strip()]
    if len(nombres) <= 1:
        return nombres[0] if nombres else ""
    return f"{nombres[0]} (+{len(nombres) - 1})"


def esc(s):
    return htmlmod.escape(str(s or ""))


def fmt(minutos):
    return f"{minutos // 60:02d}:{minutos % 60:02d}"


# ----------------------------------------------------------------------------
# Lectura de horarios (texto -> día, hora inicio, hora fin)
# ----------------------------------------------------------------------------
_DIA = (r"(?:lunes|martes|miercoles|jueves|viernes|sabado|domingo|lun|mar|mie|"
        r"jue|vie|sab|dom|lu|ma|mi|ju|vi|sa|do|l|m|w|x|j|v|s|d)")
_HORA = r"(\d{1,2})(?:[:.]?(\d{2}))?"
_SEP = r"\s*(?:-|–|—|a|hasta|/)\s*"
_PATRON = re.compile(
    r"((?:\b" + _DIA + r"\b[\s,/y&.\-]*)+)(?:de\s+)?" + _HORA + _SEP + _HORA)
_TOKEN_DIA = re.compile(r"\b" + _DIA + r"\b")
_MAPA_DIA = {}
for _i, _nombres in enumerate([
    ["lunes", "lun", "lu", "l"], ["martes", "mar", "ma", "m"],
    ["miercoles", "mie", "mi", "w", "x"], ["jueves", "jue", "ju", "j"],
    ["viernes", "vie", "vi", "v"], ["sabado", "sab", "sa", "s"],
    ["domingo", "dom", "do", "d"],
]):
    for _n in _nombres:
        _MAPA_DIA[_n] = _i


_UDEA = re.compile(r"(?<![A-Za-z0-9])([LMWJVSD]{1,6})(\d{1,2})\s*-\s*(\d{1,2})(?!\d)")
_UDEA_SEG = re.compile(r"[LMWJVSD]{1,6}\d{1,2}\s*-\s*\d{1,2}")


def _parse_udea(texto):
    """Formato de la página de cupos: '20309 L16-19 M16-18; 01428 W8-10', 'LW6-8', 'MWJV8-10'.
    L=lunes, M=martes, W=miércoles, J=jueves, V=viernes, S=sábado, D=domingo (horas en 24 h)."""
    ses = set()
    for m in _UDEA.finditer(str(texto)):
        letras = m.group(1)
        h1, h2 = int(m.group(2)), int(m.group(3))
        if len(set(letras)) != len(letras) or not (0 <= h1 < h2 <= 24):
            continue
        for ch in letras:
            ses.add(("LMWJVSD".index(ch), h1 * 60, h2 * 60))
    return sorted(ses)


def aulas_udea(texto):
    """Saca los códigos de aula del horario ('20309 L16-19' -> '20309')."""
    aulas = []
    for tok in re.findall(r"(\S+)\s+[LMWJVSD]{1,6}\d{1,2}\s*-\s*\d{1,2}", str(texto)):
        tok = tok.strip(";,")
        if tok and not _UDEA_SEG.fullmatch(tok) and tok not in aulas:
            aulas.append(tok)
    return ", ".join(aulas)


def parse_horario(texto):
    """Devuelve lista de (dia, inicio_min, fin_min). Entiende el formato de la página de cupos
    ('20309 L16-19 M16-18') y cosas como 'LUNES 08:00-10:00', 'Lu-Mi 8-10'."""
    udea = _parse_udea(texto)
    if udea:
        return udea
    t = norm(texto)
    if not t:
        return []
    sesiones = set()
    for m in _PATRON.finditer(t):
        dias = [_MAPA_DIA[x] for x in _TOKEN_DIA.findall(m.group(1)) if x in _MAPA_DIA]
        h1, m1, h2, m2 = int(m.group(2)), int(m.group(3) or 0), int(m.group(4)), int(m.group(5) or 0)
        if h1 > 23 or h2 > 24 or m1 > 59 or m2 > 59:
            continue
        ini, fin = h1 * 60 + m1, h2 * 60 + m2
        if fin <= ini and fin < 12 * 60:  # ej. "2-4" => 14:00-16:00 si venía como 02-04
            fin += 12 * 60
            if ini < 7 * 60:
                ini += 12 * 60
        if fin <= ini:
            continue
        for d in dias:
            sesiones.add((d, ini, fin))
    return sorted(sesiones)


def hay_cruce(a, b):
    for d1, i1, f1 in a:
        for d2, i2, f2 in b:
            if d1 == d2 and i1 < f2 and i2 < f1:
                return True
    return False


# ----------------------------------------------------------------------------
# Normalización de tablas (columnas de la página -> columnas internas)
# ----------------------------------------------------------------------------
_REGLAS = [
    ("profesor", r"profesor|docente"),
    ("cupomax", r"^cm$|maxim"),
    ("cupos", r"^cd$|disponib|cupo"),
    ("horario", r"horario"),
    ("aula", r"aula|salon|lugar"),
    ("facultad", r"facultad"),
    ("programa", r"programa|carrera"),
    ("hini", r"inicio|desde|hora ini"),
    ("hfin", r"\bfin\b|hasta|final"),
    ("dia", r"\bdias?\b"),
    ("grupo", r"grupo|^gr$|\bgr\b|grp"),
    ("codigo", r"cod"),
    ("horario", r"hora"),
    ("materia", r"materia|asignatura|apcope|nombre|curso"),
]
_CLAVES_ENC = [r"materia|asignatura|apcope", r"^gr$|grupo|^grp", r"horario", r"profesor|docente",
               r"^cd$|^cm$|cupo", r"codigo"]


def _es_fila_encabezado(fila):
    """True si la fila parece los títulos de columnas (y no un título largo de la página)."""
    celdas = {norm(x) for x in fila if str(x).strip()}
    celdas = {c for c in celdas if len(c) <= 40}
    if len(celdas) < 3:
        return False
    return sum(1 for pat in _CLAVES_ENC if any(re.search(pat, c) for c in celdas)) >= 3


def estandarizar(tabla):
    """Convierte una tabla cualquiera en el formato interno. None si no sirve."""
    t = tabla.copy()
    if isinstance(t.columns, pd.MultiIndex):
        t.columns = [" ".join(str(x) for x in c if "Unnamed" not in str(x)).strip()
                     for c in t.columns]
    if not _es_fila_encabezado(t.columns):
        for k in range(min(5, len(t))):  # a veces el encabezado está en las primeras filas
            if _es_fila_encabezado(t.iloc[k]):
                t.columns = list(t.iloc[k])
                t = t.iloc[k + 1:].reset_index(drop=True)
                break
    cols = [norm(c) for c in t.columns]
    mapa = {}
    for idx, c in enumerate(cols):
        for nombre, patron in _REGLAS:
            if nombre not in mapa and re.search(patron, c):
                mapa[nombre] = t.columns[idx]
                break
    tiene_horario = "horario" in mapa or ("dia" in mapa and "hini" in mapa)
    if "materia" not in mapa or not ("grupo" in mapa or tiene_horario):
        return None

    def col(nombre):
        if nombre in mapa:
            s = t[mapa[nombre]]
            if isinstance(s, pd.DataFrame):
                s = s.iloc[:, 0]
            return s.astype(str).str.strip().replace({"nan": "", "None": "", "NaN": ""})
        return pd.Series([""] * len(t), index=t.index)

    out = pd.DataFrame(index=t.index)
    for c in ["facultad", "programa", "codigo", "materia", "grupo", "profesor", "aula"]:
        out[c] = col(c)
    if "horario" in mapa:
        out["horario"] = col("horario")
        if "dia" in mapa:
            out["horario"] = col("dia") + " " + out["horario"]
    else:
        fin = col("hfin")
        out["horario"] = col("dia") + " " + col("hini") + (("-" + fin) if "hfin" in mapa else "")
    out["cupos"] = pd.to_numeric(col("cupos").str.extract(r"(-?\d+)")[0], errors="coerce")
    ext = out["materia"].str.extract(r"^(.*?)\s*\(([A-Za-z0-9\-]+)\)\s*$")
    mask = (out["codigo"] == "") & ext[1].notna()  # "Nombre (4008614)" -> nombre + código
    out.loc[mask, "codigo"] = ext.loc[mask, 1]
    out.loc[mask, "materia"] = ext.loc[mask, 0]
    sin_aula = out["aula"] == ""
    out.loc[sin_aula, "aula"] = out.loc[sin_aula, "horario"].map(aulas_udea)
    for c in ["facultad", "programa", "codigo", "materia"]:  # celdas combinadas
        out[c] = out[c].replace("", pd.NA).ffill().fillna("")
    out["grupo"] = out["grupo"].replace("", "1")
    out = out[out["materia"] != ""]
    return out.drop_duplicates().reset_index(drop=True)


def _encabezado(df):
    """Busca en las primeras filas la fila que tiene los títulos de columnas."""
    for k in range(min(5, len(df))):
        if _es_fila_encabezado(df.iloc[k]):
            return list(df.iloc[k])
    return None


def _leer_texto_plano(paginas, log):
    """Plan B cuando el PDF no trae tablas: busca líneas con 'código nombre' y líneas con horario."""
    filas, codigo, materia = [], "", ""
    for linea in "\n".join(paginas).splitlines():
        t = linea.strip()
        if not t:
            continue
        ses = parse_horario(t)
        m = re.match(r"^(\d{4,8})\s+(\D.+)$", t)
        if m and not ses:
            codigo, materia = m.group(1), m.group(2).strip()
            continue
        if ses and materia:
            g = re.match(r"^(?:grupo\s*)?(\d{1,3})\b", norm(t))
            filas.append({"codigo": codigo, "materia": materia, "grupo": g.group(1) if g else "1",
                          "profesor": "", "horario": t, "aula": "", "cupos": None})
    log.append(f"Modo texto: {len(filas)} grupos encontrados (los profesores pueden faltar).")
    return pd.DataFrame(filas) if filas else None


def leer_tablas(texto_html):
    """Lee las tablas HTML como texto (respeta ceros a la izquierda y celdas combinadas)."""
    soup = BeautifulSoup(texto_html, "lxml")
    tablas = []
    for tb in soup.find_all("table"):
        if tb.find("table"):  # tablas usadas solo para maquetar la página
            continue
        filas, pend = [], {}
        for tr in tb.find_all("tr"):
            fila, col = [], 0
            celdas = iter(tr.find_all(["td", "th"]))
            while True:
                while col in pend and pend[col][0] > 0:
                    fila.append(pend[col][1])
                    pend[col][0] -= 1
                    col += 1
                c = next(celdas, None)
                if c is None:
                    break
                txt = c.get_text(" ", strip=True)
                try:
                    rs, cs = int(c.get("rowspan", 1)), int(c.get("colspan", 1))
                except ValueError:
                    rs, cs = 1, 1
                for k in range(max(cs, 1)):
                    t_celda = txt if k == 0 else ""  # celdas combinadas: el texto va solo en la primera
                    fila.append(t_celda)
                    if rs > 1:
                        pend[col] = [rs - 1, t_celda]
                    col += 1
            if fila:
                filas.append(fila)
        if len(filas) >= 2:
            ancho = max(len(f) for f in filas)
            filas = [f + [""] * (ancho - len(f)) for f in filas]
            tablas.append(pd.DataFrame(filas))
    return soup, tablas


def leer_html(archivo, log):
    crudo = archivo.getvalue()
    for cod in ("utf-8", "cp1252", "latin-1"):
        try:
            texto = crudo.decode(cod)
            break
        except UnicodeDecodeError:
            continue
    return leer_html_texto(texto, archivo.name, log)


def leer_html_texto(texto, nombre, log):
    soup, tablas = leer_tablas(texto)
    log.append(f"Archivo '{nombre}': {len(tablas)} tablas encontradas.")
    fac = prog = ""
    info = re.search(r"Facultad\s*:\s*(.+?)\s+Programa\s*:\s*(?:\[\d+\]\s*)?(.+?)\s+Semestre\s*:\s*(\d+)",
                     soup.get_text(" ", strip=True), flags=re.S)
    if info:
        fac, prog = info.group(1).strip(), info.group(2).strip()
        log.append(f"Facultad: {fac} · Programa: {prog} · Semestre: {info.group(3)}")
    marcos, encabezado = [], None
    for df in tablas:
        h = _encabezado(df)
        if h is not None:
            encabezado = h
        elif encabezado is not None and df.shape[1] == len(encabezado):
            df.columns = encabezado
        d = estandarizar(df)
        if d is not None and len(d):
            d["facultad"] = d["facultad"].where(d["facultad"] != "", fac)
            d["programa"] = d["programa"].where(d["programa"] != "", prog)
            marcos.append(d)
            log.append(f"Tabla útil: {len(d)} filas.")
    if marcos:
        return pd.concat(marcos, ignore_index=True).drop_duplicates().reset_index(drop=True)
    log.append("No se detectaron tablas con materias; se intenta leer como texto.")
    return _leer_texto_plano([soup.get_text("\n")], log)


def leer_archivo(archivo, log):
    if archivo.name.lower().endswith((".html", ".htm")):
        return leer_html(archivo, log)
    return leer_pdf(archivo, log)


def leer_pdf(archivo, log):
    import pdfplumber
    marcos, encabezado, paginas_txt = [], None, []
    with pdfplumber.open(archivo) as pdf:
        for n, pagina in enumerate(pdf.pages, 1):
            paginas_txt.append(pagina.extract_text() or "")
            for tabla in pagina.extract_tables() or []:
                filas = [[(c or "").replace("\n", " ").strip() for c in fila] for fila in tabla if fila]
                if not filas:
                    continue
                df = pd.DataFrame(filas)
                h = _encabezado(df)
                if h is not None:
                    encabezado = h
                elif encabezado is not None and df.shape[1] == len(encabezado):
                    df.columns = encabezado  # página de continuación sin títulos
                d = estandarizar(df)
                if d is not None and len(d):
                    marcos.append(d)
            log.append(f"Página {n}: {sum(len(m) for m in marcos)} filas acumuladas")
    log.append(f"Archivo '{getattr(archivo, 'name', 'pdf')}': {len(paginas_txt)} páginas.")
    if marcos:
        return pd.concat(marcos, ignore_index=True).drop_duplicates().reset_index(drop=True)
    log.append("No se detectaron tablas; se intenta leer como texto.")
    return _leer_texto_plano(paginas_txt, log)


def datos_demo():
    filas = [
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1001", "Cálculo I", "01", "Ana Gómez", "Lunes 08:00-10:00 / Miércoles 08:00-10:00", "10-201", 25),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1001", "Cálculo I", "02", "Luis Pérez", "Martes 10:00-12:00 / Jueves 10:00-12:00", "10-202", 12),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1001", "Cálculo I", "03", "Marta Ríos", "Lu-Mi 14:00-16:00", "10-203", 0),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1002", "Química General", "01", "Carlos Soto", "Lunes 09:00-11:00 / Viernes 08:00-10:00", "5-101", 30),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1002", "Química General", "02", "Diana Mejía", "Martes 14:00-16:00 / Jueves 14:00-16:00", "5-102", 18),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1003", "Biología Celular", "01", "Juan Torres", "Miércoles 10:00-12:00 / Viernes 10:00-12:00", "4-301", 20),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1003", "Biología Celular", "02", "Sara Ospina", "Lunes 16:00-18:00 / Miércoles 16:00-18:00", "4-302", 8),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1004", "Inglés I", "01", "Paula Vélez", "Martes 08:00-10:00 / Jueves 08:00-10:00", "8-105", 22),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1004", "Inglés I", "02", "Mateo Cano", "Sábado 08:00-12:00", "8-106", 15),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1005", "Física Mecánica", "01", "Hernán Gil", "Lunes 10:00-12:00 / Jueves 08:00-10:00", "2-210", 28),
        ("Facultad de Ejemplo", "Programa de Ejemplo", "1005", "Física Mecánica", "02", "Laura Arias", "Martes 16:00-18:00 / Viernes 14:00-16:00", "2-211", 5),
    ]
    return pd.DataFrame(filas, columns=COLUMNAS)


def preparar(df):
    """Agrega las columnas calculadas (sesiones y clave de materia)."""
    df = df.copy()
    for c in COLUMNAS:
        if c not in df:
            df[c] = ""
    for c in ["facultad", "programa", "codigo", "materia", "grupo", "profesor", "horario", "aula"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    df["facultad"] = df["facultad"].replace("", "Sin facultad")
    df["programa"] = df["programa"].replace("", "Sin programa")
    df["cupos"] = pd.to_numeric(df["cupos"], errors="coerce")
    df["sesiones"] = df["horario"].map(parse_horario)
    df["mkey"] = [c if c else m for c, m in zip(df["codigo"], df["materia"])]
    return df


def cargar_datos(archivos=None, usar_demo=False, usar_guardado=False):
    log = [f"Carga: {datetime.now():%Y-%m-%d %H:%M:%S}"]
    df, estado = None, ""
    try:
        if usar_demo:
            df, estado = datos_demo(), "Datos de ejemplo (no son reales)."
        elif usar_guardado:
            df = pd.read_csv(CACHE_FILE, dtype=str, encoding="utf-8-sig").fillna("")
            estado = "Últimos datos guardados."
        else:
            marcos = [leer_archivo(a, log) for a in archivos]
            marcos = [m for m in marcos if m is not None and len(m)]
            if marcos:
                df = pd.concat(marcos, ignore_index=True).drop_duplicates().reset_index(drop=True)
                estado = "Materias cargadas desde: " + ", ".join(a.name for a in archivos)
                progs = [x for x in df["programa"].unique() if x and x != "Sin programa"]
                if progs:
                    estado += " · " + ", ".join(progs[:3])
    except Exception as e:  # noqa: BLE001
        log.append(f"No se pudo leer: {e}")
    if df is None or not len(df):
        st.session_state.error_carga = True
        st.session_state.log = log
        return False
    for c in COLUMNAS:
        if c not in df:
            df[c] = ""
    if not usar_demo and not usar_guardado:
        df[COLUMNAS].to_csv(CACHE_FILE, index=False, encoding="utf-8-sig")
    st.session_state.df = preparar(df)
    st.session_state.estado = estado
    st.session_state.log = log
    st.session_state.error_carga = False
    st.session_state.ultima = datetime.now()
    st.session_state.seleccion = {}
    st.session_state.auto = None
    return True


# ----------------------------------------------------------------------------
# Materias / grupos
# ----------------------------------------------------------------------------
# ----------------------------------------------------------------------------
# Sincronización con la página (robot con navegador: sincronizador.py)
# ----------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def asegurar_navegador():
    """Instala el navegador que usa el robot (solo la primera vez)."""
    try:
        r = subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"],
                           capture_output=True, text=True, timeout=900)
        return r.returncode == 0, (r.stdout + r.stderr)[-400:]
    except Exception as e:  # noqa: BLE001
        return False, str(e)


def _correr_robot(args, progreso=None, timeout=1500):
    ok, msg = asegurar_navegador()
    cmd = [sys.executable, str(BASE_DIR / "sincronizador.py"), *args]
    if os.environ.get("MARES_URL"):
        cmd += ["--url", os.environ["MARES_URL"]]
    lineas = [] if ok else [f"AVISO instalando el navegador: {msg}"]
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                            encoding="utf-8", errors="replace", cwd=str(BASE_DIR))
    reloj = threading.Timer(timeout, proc.kill)
    reloj.start()
    try:
        for linea in proc.stdout:
            linea = linea.rstrip()
            lineas.append(linea)
            if progreso and linea.startswith("PROG "):
                progreso(linea)
        proc.wait()
    finally:
        reloj.cancel()
    return proc.returncode, lineas


def buscar_programas(facultades):
    _, lineas = _correr_robot(["programas", *facultades], timeout=600)
    for linea in lineas:
        if linea.startswith("JSON "):
            return json.loads(linea[5:]), lineas
    return [], lineas


def sincronizar(pares, semestre="", progreso=None):
    """Descarga horarios y cupos de los programas indicados. Devuelve (DataFrame o None, registro)."""
    log = [f"Sincronización: {datetime.now():%Y-%m-%d %H:%M:%S} · {len(pares)} programas"]
    marcos = []
    with tempfile.TemporaryDirectory() as tmp:
        args = ["descargar", tmp] + [f"{f}:{p}" for f, p in pares]
        if semestre:
            args += ["--semestre", semestre]
        _, lineas = _correr_robot(args, progreso)
        log += [x for x in lineas if not x.startswith("PROG ")]
        meta = Path(tmp) / "meta.json"
        if meta.exists():
            for m in json.loads(meta.read_text(encoding="utf-8")):
                texto = (Path(tmp) / m["archivo"]).read_text(encoding="utf-8")
                d = leer_html_texto(texto, f"{m['fac']}:{m['prog']} (semestre {m['semestre']})", log)
                if d is not None and len(d):
                    marcos.append(d)
    if not marcos:
        return None, log
    return pd.concat(marcos, ignore_index=True).drop_duplicates().reset_index(drop=True), log


@st.cache_data(ttl=600, show_spinner=False)
def sincronizar_cacheado(pares, semestre):
    """Igual que sincronizar, pero recuerda el resultado 10 minutos para no saturar la página."""
    return sincronizar(list(pares), semestre)


def pares_desde_url():
    crudo = st.query_params.get("p", "")
    pares = tuple(tuple(x.split(":", 1)) for x in crudo.split(",") if ":" in x)
    return pares, st.query_params.get("s", "")


def guardar_en_url(pares, semestre):
    st.query_params["p"] = ",".join(f"{f}:{p}" for f, p in pares)
    if semestre:
        st.query_params["s"] = semestre
    elif "s" in st.query_params:
        del st.query_params["s"]


def cargar_df(df, estado, log):
    """Carga un DataFrame nuevo conservando las materias que ya estaban elegidas (si siguen existiendo)."""
    ss = st.session_state
    for c in COLUMNAS:
        if c not in df:
            df[c] = ""
    df[COLUMNAS].to_csv(CACHE_FILE, index=False, encoding="utf-8-sig")
    anterior = dict(ss.get("seleccion", {}))
    ss.df = preparar(df)
    indice = {(m["mkey"], g["grupo"]): g for m in materias_de(ss.df) for g in m["grupos"]}
    ss.seleccion = {mk: indice[(mk, g["grupo"])] for mk, g in anterior.items() if (mk, g["grupo"]) in indice}
    ss.estado, ss.log, ss.ultima, ss.error_carga, ss.auto = estado, log, datetime.now(), False, None


def materias_de(df_c):
    out = []
    for mkey, g in df_c.groupby("mkey", sort=False):
        grupos = {}
        for _, r in g.iterrows():
            gr = grupos.setdefault(r["grupo"], {
                "mkey": mkey, "codigo": r["codigo"], "materia": r["materia"],
                "grupo": r["grupo"], "profesor": [], "aula": [], "cupos": None,
                "sesiones": set(), "horario": []})
            if r["profesor"] and r["profesor"] not in gr["profesor"]:
                gr["profesor"].append(r["profesor"])
            if r["aula"] and r["aula"] not in gr["aula"]:
                gr["aula"].append(r["aula"])
            if r["horario"] and r["horario"] not in gr["horario"]:
                gr["horario"].append(r["horario"])
            if pd.notna(r["cupos"]) and gr["cupos"] is None:
                gr["cupos"] = int(r["cupos"])
            gr["sesiones"].update(r["sesiones"])
        lista = []
        for gr in grupos.values():
            gr["profesor"] = ", ".join(gr["profesor"])
            gr["aula"] = ", ".join(gr["aula"])
            gr["horario"] = " / ".join(gr["horario"])
            gr["sesiones"] = sorted(gr["sesiones"])
            lista.append(gr)
        lista.sort(key=lambda x: x["grupo"])
        out.append({"mkey": mkey, "codigo": g.iloc[0]["codigo"],
                    "materia": g.iloc[0]["materia"], "grupos": lista})
    out.sort(key=lambda x: norm(x["materia"]))
    return out


def texto_sesiones(sesiones):
    if not sesiones:
        return "Sin horario definido"
    return " · ".join(f"{DIAS[d][:3]} {fmt(i)}–{fmt(f)}" for d, i, f in sesiones)


def choca_con(grupo, excluir_mkey=None):
    for mk, otro in st.session_state.seleccion.items():
        if mk != excluir_mkey and hay_cruce(grupo["sesiones"], otro["sesiones"]):
            return otro["materia"]
    return None


def agregar(grupo):
    st.session_state.seleccion[grupo["mkey"]] = grupo


def quitar(mkey):
    st.session_state.seleccion.pop(mkey, None)


def color_de(mkey):
    cols = st.session_state.colores
    if mkey not in cols:
        cols[mkey] = PALETA[len(cols) % len(PALETA)]
    return cols[mkey]


def color_texto(hexcolor):
    h = hexcolor.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return "#1b1b1b" if (0.299 * r + 0.587 * g + 0.114 * b) > 150 else "#ffffff"


# ----------------------------------------------------------------------------
# Dibujo del horario: HTML (pantalla)
# ----------------------------------------------------------------------------
def extension(items):
    todas = [s for it in items for s in it["sesiones"]]
    if todas:
        ini = min(7, min(s[1] for s in todas) // 60)
        fin = max(18, math.ceil(max(s[2] for s in todas) / 60))
    else:
        ini, fin = 7, 18
    dias = [0, 1, 2, 3, 4, 5] + ([6] if any(s[0] == 6 for s in todas) else [])
    return ini, fin, dias


def horario_html(items):
    ini_h, fin_h, dias = extension(items)
    fila = 54
    alto = (fin_h - ini_h) * fila
    p = [f'<div class="tt" style="grid-template-columns:56px repeat({len(dias)},minmax(0,1fr));">']
    p.append('<div class="tt-h"></div>')
    for d in dias:
        p.append(f'<div class="tt-h">{DIAS[d]}</div>')
    horas = "".join(
        f'<div class="tt-hr" style="top:{(h - ini_h) * fila}px">{h:02d}:00</div>'
        for h in range(ini_h, fin_h))
    p.append(f'<div class="tt-hcol" style="height:{alto}px">{horas}</div>')
    for d in dias:
        bloques = []
        for it in items:
            col = color_de(it["mkey"])
            tc = color_texto(col)
            for dd, i, f in it["sesiones"]:
                if dd != d:
                    continue
                top = (i - ini_h * 60) / 60 * fila
                h = (f - i) / 60 * fila - 2
                bloques.append(
                    f'<div class="tt-b" style="top:{top:.1f}px;height:{h:.1f}px;'
                    f'background:{col};color:{tc}"><b>{esc(it["materia"])}</b><br>'
                    f'Gr. {esc(it["grupo"])} · {fmt(i)}–{fmt(f)}<br>{esc(prof_corto(it["profesor"]))}</div>')
        p.append(f'<div class="tt-col" style="height:{alto}px;background-size:100% {fila}px">'
                 + "".join(bloques) + "</div>")
    p.append("</div>")
    return "".join(p)


# ----------------------------------------------------------------------------
# Dibujo del horario: imagen / PDF / Excel
# ----------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def preparar_fuentes():
    """Descarga Montserrat si no está en la carpeta fonts/."""
    FONT_DIR.mkdir(exist_ok=True)
    fuentes = ["Montserrat-Regular.ttf", "Montserrat-SemiBold.ttf", "Montserrat-Bold.ttf"]
    for f in fuentes:
        destino = FONT_DIR / f
        if destino.exists() and destino.stat().st_size > 10000:
            continue
        try:
            r = requests.get(
                f"https://raw.githubusercontent.com/JulietaUla/Montserrat/master/fonts/ttf/{f}",
                timeout=30)
            if r.ok:
                destino.write_bytes(r.content)
        except requests.RequestException:
            pass
    return True


def fuente(peso, tam):
    preparar_fuentes()
    ruta = FONT_DIR / f"Montserrat-{peso}.ttf"
    try:
        return ImageFont.truetype(str(ruta), tam)
    except OSError:
        try:
            return ImageFont.load_default(size=tam)
        except TypeError:
            return ImageFont.load_default()


def _envolver(texto, f, ancho):
    lineas, actual = [], ""
    for palabra in str(texto).split():
        prueba = (actual + " " + palabra).strip()
        if f.getlength(prueba) <= ancho:
            actual = prueba
        else:
            if actual:
                lineas.append(actual)
            actual = palabra
    if actual:
        lineas.append(actual)
    return lineas


def horario_imagen(items):
    ini_h, fin_h, dias = extension(items)
    izq, arriba, ancho_col, fila = 90, 110, 230, 78
    ancho = izq + ancho_col * len(dias) + 30
    alto = arriba + (fin_h - ini_h) * fila + 30
    img = Image.new("RGB", (ancho, alto), "white")
    d = ImageDraw.Draw(img)
    d.text((izq - 60 + 20, 30), "Mi horario", font=fuente("Bold", 34), fill="#222222")
    f_cab, f_hora = fuente("Bold", 18), fuente("Regular", 15)
    f_n, f_t = fuente("Bold", 15), fuente("Regular", 13)
    for k, dia in enumerate(dias):
        x = izq + k * ancho_col
        w = f_cab.getlength(DIAS[dia])
        d.text((x + (ancho_col - w) / 2, arriba - 38), DIAS[dia], font=f_cab, fill="#222222")
    for h in range(ini_h, fin_h + 1):
        y = arriba + (h - ini_h) * fila
        d.line([(izq, y), (izq + ancho_col * len(dias), y)], fill="#E6E6E6", width=1)
        if h < fin_h:
            d.text((20, y + 4), f"{h:02d}:00", font=f_hora, fill="#777777")
    for k in range(len(dias) + 1):
        x = izq + k * ancho_col
        d.line([(x, arriba), (x, arriba + (fin_h - ini_h) * fila)], fill="#E6E6E6", width=1)
    for it in items:
        col = color_de(it["mkey"])
        tc = color_texto(col)
        for dia, i, f in it["sesiones"]:
            if dia not in dias:
                continue
            k = dias.index(dia)
            x0 = izq + k * ancho_col + 4
            x1 = izq + (k + 1) * ancho_col - 4
            y0 = arriba + (i - ini_h * 60) / 60 * fila + 2
            y1 = arriba + (f - ini_h * 60) / 60 * fila - 2
            d.rounded_rectangle([x0, y0, x1, y1], radius=10, fill=col)
            y = y0 + 8
            maxw = x1 - x0 - 16
            for ln in _envolver(it["materia"], f_n, maxw):
                if y + 18 > y1 - 4:
                    break
                d.text((x0 + 8, y), ln, font=f_n, fill=tc)
                y += 19
            detalles = [f"Gr. {it['grupo']} · {fmt(i)}–{fmt(f)}"]
            if it["profesor"]:
                detalles += _envolver(prof_corto(it["profesor"]), f_t, maxw)
            if it["aula"]:
                detalles.append(f"Aula {it['aula']}")
            for ln in detalles:
                if y + 16 > y1 - 4:
                    break
                d.text((x0 + 8, y), ln, font=f_t, fill=tc)
                y += 17
    return img


def a_png(items):
    b = io.BytesIO()
    horario_imagen(items).save(b, "PNG")
    return b.getvalue()


def a_pdf(items):
    b = io.BytesIO()
    horario_imagen(items).convert("RGB").save(b, "PDF", resolution=110)
    return b.getvalue()


def a_excel(items):
    wb = Workbook()
    ws = wb.active
    ws.title = "Horario"
    ini_h, fin_h, dias = extension(items)
    fino = Side(style="thin", color="DDDDDD")
    borde = Border(left=fino, right=fino, top=fino, bottom=fino)
    ws.cell(1, 1, "Hora").font = Font(name="Montserrat", bold=True)
    for k, dia in enumerate(dias):
        c = ws.cell(1, 2 + k, DIAS[dia])
        c.font = Font(name="Montserrat", bold=True)
        c.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(2 + k)].width = 28
    ws.column_dimensions["A"].width = 10
    medias = (fin_h - ini_h) * 2
    for r in range(medias):
        minutos = ini_h * 60 + r * 30
        ws.cell(2 + r, 1, fmt(minutos)).font = Font(name="Montserrat", size=9, color="777777")
        ws.row_dimensions[2 + r].height = 24
        for k in range(len(dias)):
            ws.cell(2 + r, 2 + k).border = borde
    for it in items:
        col = color_de(it["mkey"]).lstrip("#").upper()
        tc = color_texto("#" + col).lstrip("#").upper()
        for dia, i, f in it["sesiones"]:
            if dia not in dias:
                continue
            r0 = 2 + max(0, (i - ini_h * 60) // 30)
            r1 = 2 + min(medias, math.ceil((f - ini_h * 60) / 30)) - 1
            c = 2 + dias.index(dia)
            if r1 > r0:
                ws.merge_cells(start_row=r0, start_column=c, end_row=r1, end_column=c)
            celda = ws.cell(r0, c, f"{it['materia']}\nGr. {it['grupo']} · {fmt(i)}–{fmt(f)}\n{prof_corto(it['profesor'])}")
            celda.fill = PatternFill("solid", start_color=col, end_color=col)
            celda.font = Font(name="Montserrat", size=9, bold=True, color=tc)
            celda.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    ws2 = wb.create_sheet("Materias")
    enc = ["Código", "Materia", "Grupo", "Profesor", "Horario", "Aula"]
    for j, t in enumerate(enc, 1):
        c = ws2.cell(1, j, t)
        c.font = Font(name="Montserrat", bold=True)
    for n, it in enumerate(items, 2):
        vals = [it["codigo"], it["materia"], it["grupo"], it["profesor"],
                texto_sesiones(it["sesiones"]), it["aula"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(n, j, v)
            c.font = Font(name="Montserrat")
        ws2.cell(n, 2).fill = PatternFill("solid", start_color=color_de(it["mkey"]).lstrip("#").upper(),
                                          end_color=color_de(it["mkey"]).lstrip("#").upper())
    for j, w in enumerate([12, 40, 8, 30, 50, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


# ----------------------------------------------------------------------------
# Horario automático
# ----------------------------------------------------------------------------
def calidad(elegidos, w):
    por_dia = {}
    for g in elegidos:
        for d, i, f in g["sesiones"]:
            por_dia.setdefault(d, []).append((i, f))
    huecos = fuera = 0
    for d, lista in por_dia.items():
        lista.sort()
        for a, b in zip(lista, lista[1:]):
            huecos += max(0, b[0] - a[1])
        for i, f in lista:
            if w["jornada"] == "Mañana":
                fuera += max(0, f - max(i, 720))
            elif w["jornada"] == "Tarde":
                fuera += max(0, min(f, 720) - i)
    return -(w["huecos"] * huecos / 60 + w["dias"] * len(por_dia) + w["jornada_peso"] * fuera / 60)


def optimizar(materias, w, permitir_omitir, max_nodos=300000, top=3):
    orden = sorted(range(len(materias)), key=lambda i: len(materias[i]["grupos"]))
    resultados, estado = [], {"nodos": 0, "cortado": False}

    def dfs(k, elegidos, omitidas):
        if estado["nodos"] > max_nodos:
            estado["cortado"] = True
            return
        estado["nodos"] += 1
        if k == len(orden):
            punt = calidad(elegidos, w) - 1000 * len(omitidas)
            resultados.append((punt, list(elegidos), list(omitidas)))
            if len(resultados) > 400:
                resultados.sort(key=lambda x: -x[0])
                del resultados[60:]
            return
        m = materias[orden[k]]
        for g in m["grupos"]:
            if all(not hay_cruce(g["sesiones"], c["sesiones"]) for c in elegidos):
                elegidos.append(g)
                dfs(k + 1, elegidos, omitidas)
                elegidos.pop()
        if permitir_omitir:
            omitidas.append(m["materia"])
            dfs(k + 1, elegidos, omitidas)
            omitidas.pop()

    dfs(0, [], [])
    resultados.sort(key=lambda x: -x[0])
    vistos, finales = set(), []
    for punt, el, om in resultados:
        firma = tuple(sorted((g["mkey"], g["grupo"]) for g in el))
        if firma in vistos:
            continue
        vistos.add(firma)
        finales.append({"puntaje": punt, "grupos": el, "omitidas": om})
        if len(finales) == top:
            break
    return finales, estado["cortado"]


def resumen_opcion(op):
    por_dia = {}
    for g in op["grupos"]:
        for d, i, f in g["sesiones"]:
            por_dia.setdefault(d, []).append((i, f))
    huecos = 0
    for lista in por_dia.values():
        lista.sort()
        huecos += sum(max(0, b[0] - a[1]) for a, b in zip(lista, lista[1:]))
    return len(por_dia), huecos / 60


# ----------------------------------------------------------------------------
# Estilos
# ----------------------------------------------------------------------------
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;500;600;700&display=swap');
html, body, .stApp, .stApp p, .stApp label, .stApp h1, .stApp h2, .stApp h3, .stApp h4,
.stApp button, .stApp input, .stApp textarea, .stApp li, .stApp td, .stApp th,
.stApp [data-baseweb], .stApp [data-testid="stMarkdownContainer"],
.stApp [data-testid="stCaptionContainer"], .stApp summary {
  font-family: 'Montserrat', sans-serif !important;
}
.stApp { background: #ffffff; }
[data-testid="stSidebar"] { background: #f7f8fa; }
.tt { display: grid; border: 1px solid #e6e6e6; border-radius: 10px; overflow: hidden; background: #fff; }
.tt-h { padding: 8px 4px; text-align: center; font-weight: 700; font-size: 13px; border-bottom: 1px solid #e6e6e6; background:#fafafa; }
.tt-hcol, .tt-col { position: relative; }
.tt-hr { position: absolute; left: 4px; font-size: 11px; color: #888; transform: translateY(-1px); }
.tt-col { border-left: 1px solid #eeeeee;
  background-image: repeating-linear-gradient(to bottom, #eeeeee 0, #eeeeee 1px, transparent 1px, transparent 100%); }
.tt-b { position: absolute; left: 3px; right: 3px; border-radius: 8px; padding: 4px 6px;
  font-size: 11px; line-height: 1.25; overflow: hidden; box-sizing: border-box; }
.tt-b b { font-weight: 700; }
</style>
"""


# ----------------------------------------------------------------------------
# Interfaz
# ----------------------------------------------------------------------------
def main():
    st.set_page_config(page_title="Armador de horario UdeA", page_icon="📅", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)

    ss = st.session_state
    ss.setdefault("seleccion", {})
    ss.setdefault("colores", {})
    ss.setdefault("auto", None)
    ss.setdefault("estado", "")
    ss.setdefault("log", [])
    ss.setdefault("ultima", None)
    ss.setdefault("error_carga", False)
    ss.setdefault("firma", None)
    ss.setdefault("progs", [])
    ss.setdefault("pares_sync", None)
    ss.setdefault("semestre_sync", "")
    if "df" not in ss:
        ss.df = None
        pares, sem = pares_desde_url()
        if pares:  # enlace guardado con programas: se actualiza al abrir la app
            with st.spinner("Actualizando horarios y cupos desde la página de la universidad..."):
                df_web, log_web = sincronizar_cacheado(pares, sem)
            if df_web is not None:
                cargar_df(df_web, f"Sincronizado con la página · {len(pares)} programas", log_web)
                ss.pares_sync, ss.semestre_sync = pares, sem
            else:
                ss.log, ss.error_carga = log_web, True
        if ss.df is None and CACHE_FILE.exists():  # plan B: últimos datos guardados
            cargar_datos(usar_guardado=True)
            ss.estado = "⚠️ No se pudo sincronizar; se muestran los últimos datos guardados." if pares else ss.estado

    def sincronizar_ahora(pares, semestre):
        barra = st.progress(0.0, text="Abriendo la página...")

        def avance(linea):
            m = re.match(r"PROG (\d+)/(\d+)", linea)
            if m:
                barra.progress((int(m.group(1)) - 1) / int(m.group(2)),
                               text=f"Descargando programa {m.group(1)} de {m.group(2)}...")

        df_web, log_web = sincronizar(pares, semestre, avance)
        barra.empty()
        if df_web is None:
            ss.log, ss.error_carga = log_web, ss.df is None
            st.error("No pude descargar los horarios. Revisa la pestaña Diagnóstico.")
            return
        sincronizar_cacheado.clear()
        cargar_df(df_web, f"Sincronizado con la página · {len(pares)} programas", log_web)
        ss.pares_sync, ss.semestre_sync = tuple(pares), semestre
        guardar_en_url(pares, semestre)

    # ---------------- Barra lateral ----------------
    with st.sidebar:
        st.markdown("## 📅 Armador de horario")
        with st.expander("🔄 Sincronizar con la página", expanded=ss.df is None):
            facs = st.multiselect("Facultades", list(FACULTADES), format_func=FACULTADES.get)
            if st.button("1 · Buscar programas", disabled=not facs):
                with st.spinner("Consultando la página (puede tardar unos segundos)..."):
                    ss.progs, lineas = buscar_programas(facs)
                if not ss.progs:
                    ss.log, ss.error_carga = lineas, ss.df is None
                    st.error("No pude obtener los programas. Revisa la pestaña Diagnóstico.")
            if ss.progs:
                etiquetas = {f"{x['fac']}:{x['prog']}": f"{x['prog_nombre']} · {x['fac_nombre'].title()}"
                             for x in ss.progs}
                elegidos = st.multiselect("Programas", list(etiquetas), format_func=etiquetas.get)
                semestre = st.text_input("Semestre (opcional)", placeholder="Ej: 20271 · vacío = el más reciente")
                if st.button("2 · Descargar horarios y cupos", type="primary", disabled=not elegidos):
                    sincronizar_ahora([tuple(x.split(":", 1)) for x in elegidos], semestre.strip())
            if ss.pares_sync and st.button("🔁 Actualizar ahora"):
                sincronizar_ahora(list(ss.pares_sync), ss.semestre_sync)
            st.caption("Al abrir la app con el mismo enlace, se vuelve a sincronizar sola.")
        with st.expander("📄 O sube un archivo (HTML o PDF)"):
            archivos = st.file_uploader("Archivo con todas las materias", type=["html", "htm", "pdf"],
                                        accept_multiple_files=True)
        if archivos:
            firma = tuple((a.name, a.size) for a in archivos)
            if firma != ss.firma:
                ss.firma = firma
                with st.spinner("Leyendo el archivo..."):
                    cargar_datos(archivos)
        if ss.df is not None:
            ss.ultima and st.caption(f"{ss.estado}  \nCargado: {ss.ultima:%d/%m/%Y %H:%M}")
        st.divider()
        st.metric("Materias en mi horario", len(ss.seleccion))
        if ss.seleccion and st.button("🗑️ Vaciar horario"):
            ss.seleccion.clear()
            st.rerun()
        with st.expander("⚙️ Avanzado"):
            if st.button("Ver con datos de ejemplo"):
                cargar_datos(usar_demo=True)
                st.rerun()

    st.title("Armador de horario")

    df = ss.df
    if df is None:
        if ss.error_carga:
            st.error("No pude obtener materias. Mira el registro abajo.")
            st.code("\n".join(ss.log) or "(sin detalles)")
        else:
            st.info("👈 Abre en la barra lateral **🔄 Sincronizar con la página** y elige tu facultad y programa. También puedes subir un archivo HTML o PDF.")
        return

    materias = materias_de(df)
    sin_horario = df[df["sesiones"].map(len) == 0]

    t1, t2, t3 = st.tabs(["1 · Armar mi horario", "2 · Horario automático", "Diagnóstico"])
    items = list(ss.seleccion.values())

    # ---------------- Pestaña 1: materias (izquierda) + mi horario (derecha) ----------------
    with t1:
        izq, der = st.columns([5, 6], gap="large")

        with izq:
            q = st.text_input("🔎 Buscar materia, código o profesor", placeholder="Ej: cálculo, 1001, Gómez")
            nq = norm(q)
            mostradas = []
            for m in materias:
                texto = norm(m["materia"] + " " + m["codigo"] + " " + " ".join(g["profesor"] for g in m["grupos"]))
                if not nq or all(p in texto for p in nq.split()):
                    mostradas.append(m)
            st.caption(f"{len(mostradas)} de {len(materias)} materias")
            with st.container(height=700, border=False):
                for m in mostradas:
                    elegido = ss.seleccion.get(m["mkey"])
                    marca = f"✅ Gr. {elegido['grupo']} · " if elegido else ""
                    with st.expander(f"{marca}{m['materia']}  ·  {m['codigo']}"):
                        for g in m["grupos"]:
                            c1, c2 = st.columns([3, 1.4])
                            cupos = str(g["cupos"]) if g["cupos"] is not None else "—"
                            horario_txt = texto_sesiones(g["sesiones"]) if g["sesiones"] else (g["horario"] or "Sin horario")
                            c1.markdown(f"**Gr. {g['grupo']}** · {esc(g['profesor']) or 'Profesor sin asignar'} · Cupos: {cupos}  \n"
                                        f"<small>{esc(horario_txt)}</small>", unsafe_allow_html=True)
                            kb = hashlib.md5(f"{m['mkey']}|{g['grupo']}".encode()).hexdigest()[:12]
                            if elegido and elegido["grupo"] == g["grupo"]:
                                c2.button("Quitar", key="q" + kb, on_click=quitar, args=(m["mkey"],))
                            else:
                                otra = choca_con(g, excluir_mkey=m["mkey"])
                                if otra:
                                    c2.button("⛔ Se cruza", key="x" + kb, disabled=True, help=f"Se cruza con: {otra}")
                                else:
                                    c2.button("Agregar", key="a" + kb, on_click=agregar, args=(g,))

        with der:
            st.markdown("#### Mi horario")
            st.markdown(horario_html(items), unsafe_allow_html=True)
            if not items:
                st.info("Aún no has agregado materias. Búscalas a la izquierda y pulsa **Agregar**.")
            else:
                st.markdown("#### Materias y colores")
                for it in items:
                    a, b, c = st.columns([1, 6, 2])
                    nuevo = a.color_picker("Color", value=color_de(it["mkey"]), key="cp_" + it["mkey"],
                                           label_visibility="collapsed")
                    ss.colores[it["mkey"]] = nuevo
                    b.markdown(f"**{esc(it['materia'])}** · Gr. {esc(it['grupo'])} · {esc(it['profesor']) or 'Sin profesor'}  \n"
                               f"<small>{texto_sesiones(it['sesiones'])}</small>", unsafe_allow_html=True)
                    c.button("Quitar", key="rm_" + it["mkey"], on_click=quitar, args=(it["mkey"],))
                st.markdown("#### Descargar")
                d1, d2, d3 = st.columns(3)
                d1.download_button("🖼️ Imagen (PNG)", a_png(items), "horario.png", "image/png")
                d2.download_button("📄 PDF", a_pdf(items), "horario.pdf", "application/pdf")
                d3.download_button("📊 Excel", a_excel(items), "horario.xlsx",
                                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # ---------------- Pestaña 2: automático ----------------
    with t2:
        st.write("Elige las materias que quieres ver este semestre y la app busca la mejor "
                 "combinación de grupos **sin cruces**, según tus preferencias.")
        opciones = {f"{m['materia']} · {m['codigo']}": m for m in materias}
        elegidas = st.multiselect("Materias a cursar", list(opciones.keys()))
        c1, c2, c3 = st.columns(3)
        jornada = c1.radio("Jornada preferida", ["Sin preferencia", "Mañana", "Tarde"], horizontal=False)
        peso_huecos = c2.slider("Evitar horas libres entre clases", 0, 10, 5)
        peso_dias = c3.slider("Venir menos días a la universidad", 0, 10, 3)
        c4, c5, c6 = st.columns(3)
        hmin, hmax = c4.slider("Rango de horas permitido", 6, 22, (6, 22))
        solo_cupo = c5.checkbox("Solo grupos con cupos disponibles", value=True)
        permitir_omitir = c6.checkbox("Si es imposible incluir todas, omitir las que choquen", value=True)

        if st.button("✨ Generar mejor horario", type="primary", disabled=not elegidas):
            w = {"jornada": jornada, "huecos": peso_huecos, "dias": peso_dias,
                 "jornada_peso": 4 if jornada != "Sin preferencia" else 0}
            candidatas, problemas = [], []
            for nombre in elegidas:
                m = opciones[nombre]
                gs = [g for g in m["grupos"] if g["sesiones"]
                      and all(hmin * 60 <= f and i <= hmax * 60 and i >= hmin * 60 and f <= hmax * 60
                              for _, i, f in g["sesiones"])
                      and not (solo_cupo and g["cupos"] is not None and g["cupos"] <= 0)]
                if gs:
                    candidatas.append({"materia": m["materia"], "grupos": gs})
                else:
                    problemas.append(m["materia"])
            if problemas:
                st.warning("Sin grupos disponibles con tus filtros: " + ", ".join(problemas))
            if candidatas:
                with st.spinner("Buscando la mejor combinación..."):
                    ops, cortado = optimizar(candidatas, w, permitir_omitir)
                ss.auto = {"ops": ops, "cortado": cortado}
            else:
                ss.auto = None

        if ss.auto:
            if not ss.auto["ops"]:
                st.error("No existe ninguna combinación sin cruces con esas materias y filtros.")
            if ss.auto["cortado"]:
                st.caption("La búsqueda fue muy grande y se revisó solo una parte; el resultado sigue siendo válido.")
            for n, op in enumerate(ss.auto["ops"], 1):
                dias_n, huecos_h = resumen_opcion(op)
                with st.expander(f"Opción {n} · {dias_n} días · {huecos_h:.1f} h libres entre clases"
                                 + (f" · ⚠️ sin: {', '.join(op['omitidas'])}" if op["omitidas"] else ""),
                                 expanded=(n == 1)):
                    st.markdown(horario_html(op["grupos"]), unsafe_allow_html=True)
                    st.write(" · ".join(f"**{g['materia']}** Gr. {g['grupo']} ({g['profesor'] or 's/p'})"
                                        for g in op["grupos"]))
                    if st.button("Usar esta opción", key=f"usar{n}"):
                        ss.seleccion = {g["mkey"]: g for g in op["grupos"]}
                        st.rerun()

    # ---------------- Pestaña 3: diagnóstico ----------------
    with t3:
        st.write("Sirve para revisar que la app entendió bien el archivo.")
        st.markdown(f"**Filas leídas:** {len(df)} · **Materias:** {len(materias)}")
        vacios = sin_horario[sin_horario["horario"].str.strip() == ""]
        raros = sin_horario[sin_horario["horario"].str.strip() != ""]
        if len(raros):
            st.warning(f"{len(raros)} filas tienen un horario que la app no pudo interpretar. "
                       "Aparecen abajo con el texto original.")
            st.dataframe(raros[["materia", "grupo", "horario"]])
        else:
            st.success("Todos los horarios escritos en el archivo se interpretaron correctamente.")
        if len(vacios):
            st.caption(f"{len(vacios)} filas no traen horario en la página (por ejemplo prácticas o "
                       "trabajos de grado); se pueden agregar pero no aparecen en la cuadrícula.")
        st.markdown("**Registro de la última lectura**")
        st.code("\n".join(ss.log[-60:]) or "(vacío)")
        st.markdown("**Muestra de datos**")
        st.dataframe(df[COLUMNAS].head(30))


if __name__ == "__main__":
    main()
