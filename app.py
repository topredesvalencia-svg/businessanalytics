"""
Dashboard de gastos — SOSMADERA, S.L. (SOS Madera + Top Redes Valencia)

Herramienta de gestión interna: aproximación de costes y gastos para ver dónde se gasta el dinero
y cómo se reparte entre los dos negocios. NO es un registro contable.

Sube el Excel de gastos ("Gastos 3T y 4T 2026.xlsx" o posteriores, con la hoja "Gastos")
y, si quieres, el fichero de coste de empresa de nóminas y Seguridad Social de la gestoría.
"""
import io
import re
import unicodedata

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Dashboard de gastos · SOS Madera / Top Redes", page_icon="📊", layout="wide")

# --------------------------------------------------------------------------------------
# Colores (paleta categórica validada: azul, naranja, aqua) — cada negocio siempre igual
# --------------------------------------------------------------------------------------
C_SOS = "#257de0"      # SOS Madera
C_TR = "#f47230"       # Top Redes Valencia
C_COMP = "#00b894"     # Compartido / personal
C_GRID = "#e5e5e5"
C_TEXT2 = "#666666"
NEG_SOS, NEG_TR, NEG_COMP = "SOS Madera", "Top Redes Valencia", "Compartido"
COLORES = {NEG_SOS: C_SOS, NEG_TR: C_TR, NEG_COMP: C_COMP}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]


def eur(x, dec=0):
    """Formato español: 12.345,67 €"""
    if x is None or pd.isna(x):
        return "–"
    s = f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{s} €"


def pct(x, dec=0):
    if x is None or pd.isna(x):
        return "–"
    return f"{x * 100:.{dec}f} %".replace(".", ",")


def mes_txt(d):
    return f"{MESES[d.month - 1][:3]} {d.year}"


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9%]+", " ", s).strip()


def layout(fig, height=360, legend=True):
    fig.update_layout(
        template="plotly_white", height=height, margin=dict(l=10, r=10, t=30, b=10),
        font=dict(family="Arial", size=13, color="#191919"),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, title=None, traceorder="normal") if legend else None,
        showlegend=legend, bargap=0.35, bargroupgap=0.08,
        hoverlabel=dict(bgcolor="white", font_size=13),
        separators=",.",
    )
    fig.update_xaxes(showgrid=False, linecolor=C_GRID)
    fig.update_yaxes(gridcolor=C_GRID, zeroline=False, ticksuffix=" €", tickformat=",.0f")
    return fig


# --------------------------------------------------------------------------------------
# Lectura del Excel de gastos
# --------------------------------------------------------------------------------------
COLS = {
    "fecha": ["fecha"],
    "proveedor": ["proveedor"],
    "num": ["n documento", "numero documento", "n factura"],
    "concepto": ["concepto"],
    "categoria": ["categoria"],
    "base": ["base imponible"],
    "iva_pct": ["iva"],
    "cuota": ["cuota iva"],
    "ret": ["retencion irpf"],
    "total": ["total"],
    "negocio": ["negocio"],
    "pct_tr": ["top redes"],
    "obs": ["observaciones"],
    "criterio": ["criterio"],
    "trimestre": ["trimestre"],
}


def _match(cols, keys, exact_first=True):
    n = {c: norm(c) for c in cols}
    for k in keys:  # exact start
        for c, v in n.items():
            if v == k or v.startswith(k + " "):
                return c
    for k in keys:
        for c, v in n.items():
            if k in v:
                return c
    return None


@st.cache_data(show_spinner=False)
def leer_gastos(data: bytes):
    xl = pd.ExcelFile(io.BytesIO(data))
    hoja = "Gastos" if "Gastos" in xl.sheet_names else xl.sheet_names[0]
    df = pd.read_excel(xl, sheet_name=hoja)
    cols = list(df.columns)
    m = {}
    m["fecha"] = _match(cols, ["fecha"])
    m["proveedor"] = _match(cols, ["proveedor"])
    m["num"] = _match(cols, ["n documento", "numero documento"])
    m["concepto"] = _match(cols, ["concepto"])
    m["categoria"] = _match(cols, ["categoria"])
    m["base"] = _match(cols, ["base imponible"])
    m["cuota"] = _match(cols, ["cuota iva"])
    m["ret"] = _match(cols, ["retencion irpf"])
    m["total"] = next((c for c in cols if norm(c) in ("total", "total eur", "total e")), None) or _match(cols, ["total"])
    m["negocio"] = _match(cols, ["negocio"])
    m["pct_tr"] = _match(cols, ["top redes"]) if any("%" in str(c) for c in cols) else None
    m["pct_tr"] = next((c for c in cols if "%" in str(c) and "top redes" in norm(c)), m["pct_tr"])
    m["obs"] = _match(cols, ["observaciones"])
    m["criterio"] = _match(cols, ["criterio"])
    faltan = [k for k in ("fecha", "proveedor", "categoria", "total") if m[k] is None]
    if faltan:
        raise ValueError("No encuentro estas columnas en la hoja de gastos: " + ", ".join(faltan))

    out = pd.DataFrame({k: df[v] if v is not None else None for k, v in m.items()})
    out["fecha"] = pd.to_datetime(out["fecha"], errors="coerce", dayfirst=True)
    out = out[out["fecha"].notna() & pd.to_numeric(out["total"], errors="coerce").notna()].copy()
    for k in ("base", "cuota", "ret", "total", "pct_tr"):
        out[k] = pd.to_numeric(out[k], errors="coerce").fillna(0.0)
    if m["negocio"] is None:
        out["negocio"] = NEG_COMP
    out["negocio"] = out["negocio"].fillna(NEG_COMP).astype(str)
    for k in ("proveedor", "num", "concepto", "categoria", "obs", "criterio"):
        out[k] = out[k].fillna("").astype(str)
    out["mes"] = out["fecha"].dt.to_period("M").dt.to_timestamp()
    out["trimestre"] = out["fecha"].dt.quarter.astype(str) + "T " + out["fecha"].dt.year.astype(str)
    # % compartido que venía en el Excel (para proponerlo por defecto)
    comp = out[out["negocio"] == NEG_COMP]
    comp_no_fijo = comp[~comp["criterio"].str.contains("Bétera", case=False)]
    pct_defecto = float(comp_no_fijo["pct_tr"].median()) if len(comp_no_fijo) else 0.5
    out["fijo"] = out["criterio"].str.contains("Bétera", case=False) | (out["negocio"] != NEG_COMP)
    return out.reset_index(drop=True), pct_defecto, hoja


def aplicar_reparto(df, pct_comp):
    df = df.copy()
    df["pct_tr_ap"] = df["pct_tr"].where(df["fijo"], pct_comp)
    df.loc[df["negocio"] == NEG_TR, "pct_tr_ap"] = 1.0
    df.loc[df["negocio"] == NEG_SOS, "pct_tr_ap"] = 0.0
    df["imp_tr"] = df["total"] * df["pct_tr_ap"]
    df["imp_sos"] = df["total"] - df["imp_tr"]
    df["iva_tr"] = df["cuota"] * df["pct_tr_ap"]
    df["iva_sos"] = df["cuota"] - df["iva_tr"]
    return df


# --------------------------------------------------------------------------------------
# Lectura del fichero de nóminas (coste de empresa)
# --------------------------------------------------------------------------------------
KW_NOMBRE = ["trabajador", "empleado", "nombre", "apellidos", "persona"]
KW_PERIODO = ["periodo", "mes", "fecha", "liquidacion"]
KW_BRUTO = ["bruto", "devengado", "total devengos", "devengos", "salario"]
KW_SS = ["ss empresa", "seguridad social empresa", "seg social empresa", "cuota empresa", "cuota patronal",
         "coste ss", "s s empresa", "aportacion empresa", "cotizacion empresa", "tc empresa"]
KW_COSTE = ["coste empresa", "coste total", "total coste", "coste"]


def _tabla_desde_pdf(data: bytes):
    import pdfplumber
    filas = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for p in pdf.pages:
            for t in p.extract_tables() or []:
                filas += [[(c or "").strip() for c in r] for r in t if any(c for c in r)]
    if not filas:
        raise ValueError("No he encontrado ninguna tabla en el PDF. Pide a la gestoría el informe en Excel o CSV.")
    ancho = max(len(r) for r in filas)
    filas = [r + [""] * (ancho - len(r)) for r in filas]
    return pd.DataFrame(filas)


def _a_num(s):
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    t = s.astype(str).str.replace("€", "").str.replace(" ", "").str.strip()
    t = t.where(~t.str.contains(r"\d\.\d{3},", regex=True), t.str.replace(".", "", regex=False))
    t = t.str.replace(",", ".", regex=False)
    return pd.to_numeric(t, errors="coerce")


@st.cache_data(show_spinner=False)
def leer_nominas_bruto(data: bytes, nombre: str):
    n = nombre.lower()
    if n.endswith(".pdf"):
        raw = _tabla_desde_pdf(data)
    elif n.endswith(".csv"):
        txt = data.decode("utf-8", errors="ignore")
        sep = ";" if txt.count(";") > txt.count(",") else ","
        raw = pd.read_csv(io.StringIO(txt), sep=sep, header=None, dtype=str)
    else:
        raw = pd.read_excel(io.BytesIO(data), header=None)
    # localizar la fila de cabecera: la primera con varias palabras clave
    claves = KW_NOMBRE + KW_PERIODO + KW_BRUTO + KW_SS + KW_COSTE
    mejor, fila_cab = 0, 0
    for i in range(min(len(raw), 30)):
        txt = " | ".join(norm(x) for x in raw.iloc[i].tolist())
        puntos = sum(1 for k in claves if k in txt)
        if puntos > mejor:
            mejor, fila_cab = puntos, i
    cab = [str(x).strip() if str(x).strip() not in ("", "nan", "None") else f"Columna {j + 1}"
           for j, x in enumerate(raw.iloc[fila_cab].tolist())]
    vistos = {}
    for j, c in enumerate(cab):  # cabeceras únicas
        if c in vistos:
            vistos[c] += 1
            cab[j] = f"{c} ({vistos[c]})"
        else:
            vistos[c] = 0
    df = raw.iloc[fila_cab + 1:].copy()
    df.columns = cab
    df = df.dropna(how="all")
    return df.reset_index(drop=True)


def a_mes(v):
    """Convierte '10/2026', 'octubre 2026', '2026-10', fechas… al primer día del mes."""
    if isinstance(v, (pd.Timestamp,)) or hasattr(v, "year"):
        return pd.Timestamp(v).to_period("M").to_timestamp()
    t = norm(v)
    mm = next((k + 1 for k, n_ in enumerate(MESES) if n_ in t), None)
    yy = re.search(r"(20\d\d)", t)
    if mm and yy:
        return pd.Timestamp(int(yy.group(1)), mm, 1)
    m2 = re.search(r"\b(\d{1,2})\D+(20\d\d)\b", t) or re.search(r"\b(20\d\d)\D+(\d{1,2})\b", t)
    if m2:
        a, b = m2.groups()
        mo, ye = (int(a), int(b)) if len(b) == 4 else (int(b), int(a))
        if 1 <= mo <= 12:
            return pd.Timestamp(ye, mo, 1)
    f = pd.to_datetime(str(v), errors="coerce", dayfirst=True)
    return f.to_period("M").to_timestamp() if not pd.isna(f) else pd.NaT


_NUM = r"-?\d{1,3}(?:\.\d{3})*,\d{2}"


@st.cache_data(show_spinner=False)
def leer_resumen_nomina(data: bytes):
    """Lee el PDF «Resumen de Nómina» de la gestoría (columnas TRABAJADOR, BRUTO, LIQUIDO, COSTE EMP, TOTAL TC1…).
    Las tres primeras cifras de cada trabajador son siempre bruto, líquido y coste empresa;
    la Seguridad Social a cargo de la empresa = coste empresa − bruto. Devuelve None si no es ese formato."""
    import pdfplumber
    filas, mes = [], None
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            for page in pdf.pages:
                txt = page.extract_text() or ""
                if mes is None:
                    m = re.search(r"DEL\s+(\d{2})/(\d{2})/(\d{4})\s+AL", txt, re.I)
                    if m:
                        mes = pd.Timestamp(int(m.group(3)), int(m.group(2)), 1)
                if "COSTE EMP" not in txt.upper():
                    continue
                for ln in txt.splitlines():
                    m = re.match(rf"^\s*(\d{{4,8}})\s+(.+?)\s+({_NUM})\s+({_NUM})\s+({_NUM})\b", ln)
                    if m:
                        f = lambda s: float(s.replace(".", "").replace(",", "."))
                        filas.append({"trabajador": m.group(2).strip(), "bruto": f(m.group(3)),
                                      "liquido": f(m.group(4)), "coste": f(m.group(5))})
    except Exception:
        return None
    if not filas or mes is None:
        return None
    d = pd.DataFrame(filas)
    d["ss"] = d["coste"] - d["bruto"]
    d["mes"] = mes
    return d[["trabajador", "mes", "bruto", "ss", "coste"]]


def pct_tr_defecto(nombre):
    """Reparto indicado por la empresa: Juan Brox, Dulce, Ray y Christian Villamizar 95 % Top Redes;
    el resto (Raúl López, Jose Ferreros, Yunelfri, Edwin Villamizar…) 100 % SOS Madera."""
    palabras = set(norm(nombre).split())
    if "edwin" in palabras:
        return 0
    if palabras & {"brox", "dulce", "ray", "raj", "christ", "christian", "cristian"}:
        return 95
    return 0


# --------------------------------------------------------------------------------------
# Ingresos: facturas emitidas (Excel/CSV o PDF)
# --------------------------------------------------------------------------------------
_NUMX = r"-?\d{1,3}(?:[.\s]\d{3})*(?:,\d{1,2})|-?\d+(?:[.,]\d{1,2})?"
_FECHA = r"\d{1,2}[/\-.]\d{1,2}[/\-.](?:20)?\d{2}"
KW_TR = ["red ", "redes", "tiaki", "gato", "palomas", "balcon", "top redes", "mosquitera", "antipalomas", "terraza", "ventana"]
KW_SOS = ["madera", "forjado", "viga", "xilofago", "termita", "carcoma", "estructura", "refuerzo", "consolidacion",
          "resistografo", "inspeccion", "tratamiento", "sos madera", "rehabilitacion", "diagnostico"]


def num_es(s):
    """'1.234,56' / '1234.56' / '1 234,56' -> float"""
    if s is None:
        return float("nan")
    if isinstance(s, (int, float)):
        return float(s)
    t = str(s).replace("€", "").replace("EUR", "").strip().replace("\u00a0", " ")
    t = t.replace(" ", "")
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    elif "," in t:
        t = t.replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return float("nan")


def negocio_ingreso(texto):
    t = norm(texto) + " "
    tr = sum(k in t for k in KW_TR)
    so = sum(k in t for k in KW_SOS)
    if tr > so:
        return NEG_TR
    if so > tr:
        return NEG_SOS
    return None


def _fecha_txt(s):
    t = str(s).strip()
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", t):  # formato ISO 2026-12-07 (año-mes-día): no invertir día y mes
        f = pd.to_datetime(t[:19], errors="coerce", dayfirst=False)
        return f if not pd.isna(f) else pd.NaT
    f = pd.to_datetime(s, errors="coerce", dayfirst=True)
    return f if not pd.isna(f) else pd.NaT


def _importe_tras(etiqueta_regex, txt):
    """Último importe que aparece en la misma línea tras la etiqueta (p. ej. 'Base imponible ... 1.234,56')."""
    for ln in txt.splitlines():
        if re.search(etiqueta_regex, ln, re.I):
            nums = re.findall(r"-?\d{1,3}(?:\.\d{3})*,\d{2}|-?\d+\.\d{2}\b|-?\d+,\d{2}", ln.split(re.search(etiqueta_regex, ln, re.I).group(0), 1)[-1])
            if nums:
                return num_es(nums[-1])
    return float("nan")


def _factura_desde_texto(txt, nombre):
    """Extrae una factura individual del texto de un PDF."""
    num = None
    for pat in [r"N[º°o\.]*\s*(?:de\s+)?factura\s*[:#]?\s*([A-Z0-9][\w\-/\.]*)",
                r"Factura\s*(?:n[º°o\.]*|num(?:ero)?\.?)\s*[:#]?\s*([A-Z0-9][\w\-/\.]*)",
                r"FACTURA\s+([A-Z]{0,4}[\-/]?\d[\w\-/\.]*)"]:
        m = re.search(pat, txt, re.I)
        if m and re.search(r"\d", m.group(1)):
            num = m.group(1).strip(".:")
            break
    fecha = pd.NaT
    m = re.search(rf"Fecha(?:\s+(?:de\s+)?(?:factura|emisi[oó]n|expedici[oó]n))?\s*[:]?\s*({_FECHA})", txt, re.I)
    if m:
        fecha = _fecha_txt(m.group(1))
    if pd.isna(fecha):
        m = re.search(_FECHA, txt)
        fecha = _fecha_txt(m.group(0)) if m else pd.NaT
    cliente = ""
    lineas = [l.strip() for l in txt.splitlines()]
    for i, ln in enumerate(lineas):
        m = re.match(r"(?:datos\s+(?:del\s+)?cliente|cliente|facturar\s+a|nombre|raz[oó]n\s+social)\s*[:]?\s*(.*)$", ln, re.I)
        if m:
            cliente = m.group(1).strip() or next((x for x in lineas[i + 1:i + 3] if x), "")
            if cliente and not re.search(r"SOS\s*MADERA|B26945873", cliente, re.I):
                break
            cliente = ""
    base = _importe_tras(r"base\s+imponible", txt)
    total = _importe_tras(r"total\s+(?:factura|a\s+pagar|€|eur)|^\s*total\b", txt)
    m = re.search(r"IVA\s*\(?\s*(\d{1,2})(?:[,.]\d+)?\s*%", txt, re.I)
    iva_pct = float(m.group(1)) if m else float("nan")
    cuota = _importe_tras(r"(?:cuota\s+)?I\.?V\.?A\.?(?:\s*\(?\d{1,2}\s*%\)?)?(?!\s*incl)", txt)
    if pd.isna(base) and not pd.isna(total) and not pd.isna(iva_pct):
        base = round(total / (1 + iva_pct / 100), 2)
    if pd.isna(total) and not pd.isna(base):
        total = base + (cuota if not pd.isna(cuota) else 0)
    if pd.isna(cuota) or (not pd.isna(base) and not pd.isna(total) and abs(base + cuota - total) > 0.05):
        cuota = total - base if not (pd.isna(total) or pd.isna(base)) else float("nan")
    if pd.isna(total) or pd.isna(fecha):
        return None
    return {"fecha": fecha, "num": num or nombre, "cliente": cliente[:60], "concepto": "",
            "base": base, "cuota": cuota, "total": total, "texto": txt[:3000], "archivo": nombre}


def _registro_desde_texto(txt, nombre):
    """Listado de facturas emitidas (libro registro): una línea por factura con fecha y 2-3 importes."""
    filas = []
    for ln in txt.splitlines():
        if not re.search(_FECHA, ln):
            continue
        nums = re.findall(r"-?\d{1,3}(?:\.\d{3})*,\d{2}", ln)
        if len(nums) < 2:
            continue
        fecha = _fecha_txt(re.search(_FECHA, ln).group(0))
        resto = re.sub(_FECHA, " ", ln, count=1)
        m_num = re.search(r"\b([A-Z]{0,4}[\-/]?\d{1,6}(?:[\-/]\d{1,6})?)\b", resto)
        vals = [num_es(n) for n in nums]
        if len(vals) >= 3:
            base, cuota, total = vals[-3], vals[-2], vals[-1]
            if abs(base + cuota - total) > 0.05:  # p. ej. base, %iva, cuota, total
                base, cuota, total = vals[0], vals[-1] - vals[0], vals[-1]
        else:
            base, total = vals[0], vals[-1]
            cuota = total - base
        cliente = re.sub(r"-?\d{1,3}(?:\.\d{3})*,\d{2}", " ", resto)
        if m_num:
            cliente = cliente.replace(m_num.group(1), " ")
        cliente = re.sub(r"\s+", " ", re.sub(r"\b\d+(?:[.,]\d+)?\s*%?", " ", cliente)).strip(" -|;")
        filas.append({"fecha": fecha, "num": m_num.group(1) if m_num else "", "cliente": cliente[:60], "concepto": "",
                      "base": base, "cuota": cuota, "total": total, "texto": ln, "archivo": nombre})
    return filas


@st.cache_data(show_spinner=False)
def leer_ingresos_pdf(data: bytes, nombre: str):
    import pdfplumber
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        textos = [p.extract_text() or "" for p in pdf.pages]
    txt = "\n".join(textos)
    if len(txt.strip()) < 30:
        raise ValueError("el PDF no tiene texto (¿es un escaneo?). Súbelo en Excel o pide el PDF original.")
    reg = _registro_desde_texto(txt, nombre)
    if len(reg) >= 3:
        return pd.DataFrame(reg), "listado"
    # una factura por página o una por fichero
    fs = [_factura_desde_texto(t, f"{nombre} (pág. {i + 1})") for i, t in enumerate(textos)] if len(textos) > 1 else []
    fs = [f for f in fs if f]
    if len(fs) <= 1:
        f = _factura_desde_texto(txt, nombre)
        fs = [f] if f else []
    if not fs:
        raise ValueError("no he encontrado fecha e importe total en el PDF.")
    return pd.DataFrame(fs), "factura"


KW_I_FECHA = ["fecha factura", "fecha emision", "fecha finalizado", "fecha cobro", "fecha"]
KW_I_NUM = ["n factura", "numero factura", "num factura", "factura", "n presupuesto", "presupuesto", "numero"]
KW_I_CLI = ["cliente", "razon social", "nombre", "destinatario"]
KW_I_CON = ["concepto", "descripcion", "detalle", "trabajo", "servicio"]
KW_I_BASE = ["base imponible", "base", "importe sin iva", "neto", "subtotal"]
KW_I_IVA = ["cuota iva", "importe iva", "cuota", "iva e", "iva"]
KW_I_TOT = ["total factura", "total con iva", "total", "importe total", "importe"]
KW_I_NEG = ["negocio", "linea", "empresa", "serie", "division", "tecnico"]


def hojas_excel(data: bytes, nombre: str):
    if nombre.lower().endswith(".csv"):
        return []
    return pd.ExcelFile(io.BytesIO(data)).sheet_names


def _mejor_cabecera(raw, claves):
    """Fila de cabecera = la que más palabras clave tiene; devuelve (puntuación, fila)."""
    mejor, fila = 0, 0
    for i in range(min(len(raw), 30)):
        txt = " | ".join(norm(x) for x in raw.iloc[i].tolist())
        p = sum(1 for k in claves if k in txt)
        if p > mejor:
            mejor, fila = p, i
    # bonus si debajo hay muchas filas con fecha (es la hoja de detalle, no un resumen)
    debajo = raw.iloc[fila + 1:fila + 200]
    n_fechas = 0
    for c in debajo.columns:
        f = pd.to_datetime(debajo[c], errors="coerce", dayfirst=True)
        n_fechas = max(n_fechas, int(f.notna().sum()))
    return mejor + min(n_fechas, 50) / 5, fila


def hoja_recomendada(data: bytes, nombre: str, claves):
    hs = hojas_excel(data, nombre)
    if len(hs) <= 1:
        return hs[0] if hs else None
    punt = {}
    for h in hs:
        raw = pd.read_excel(io.BytesIO(data), sheet_name=h, header=None)
        punt[h] = _mejor_cabecera(raw, claves)[0] if len(raw) else -1
    return max(punt, key=punt.get)


def leer_tabla_generica(data: bytes, nombre: str, claves, hoja=None):
    """Lee Excel/CSV con cabecera en cualquier fila (la que más palabras clave tenga)."""
    n = nombre.lower()
    if n.endswith(".csv"):
        t = data.decode("utf-8", errors="ignore")
        sep = ";" if t.count(";") > t.count(",") else ","
        raw = pd.read_csv(io.StringIO(t), sep=sep, header=None, dtype=str)
    else:
        raw = pd.read_excel(io.BytesIO(data), sheet_name=hoja if hoja is not None else 0, header=None)
    _, fila = _mejor_cabecera(raw, claves)
    cab = [str(x).strip() if str(x).strip() not in ("", "nan", "None") else f"Columna {j + 1}"
           for j, x in enumerate(raw.iloc[fila].tolist())]
    vistos = {}
    for j, c in enumerate(cab):
        if c in vistos:
            vistos[c] += 1
            cab[j] = f"{c} ({vistos[c]})"
        else:
            vistos[c] = 0
    df = raw.iloc[fila + 1:].copy()
    df.columns = cab
    return df.dropna(how="all").reset_index(drop=True)


def adivinar_datos(df, kws, tipo):
    """Como adivinar(), pero exige que la columna tenga datos del tipo esperado (fecha / número)."""
    cols = list(df.columns)
    for k in kws:
        for c in cols:
            nc = norm(c)
            if k not in nc:
                continue
            if tipo == "num" and ("%" in str(c) or "?" in str(c) or "incluid" in nc):
                continue
            v = df[c].dropna()
            v = v[v.astype(str).str.strip() != ""]
            if len(v) == 0:
                continue
            if tipo == "fecha":
                ok = v.map(lambda x: x if hasattr(x, "year") else _fecha_txt(x)).notna().mean()
            elif tipo == "num":
                ok = v.map(num_es).notna().mean()
            else:
                ok = 1
            if ok >= 0.5:
                return c
    return None


def adivinar(cols, kws):
    for k in kws:
        for c in cols:
            if k in norm(c):
                return c
    return None


# --------------------------------------------------------------------------------------
# Interfaz
# --------------------------------------------------------------------------------------
st.title("Dashboard de gastos")
st.caption("SOSMADERA, S.L. · reparto entre **SOS Madera** y **Top Redes Valencia** · "
           "herramienta de gestión interna, **no es un registro contable**")

EXPLICACION = """
#### Para qué sirve

Esta app da una **visión aproximada de dónde se está gastando el dinero** en la empresa
y de cuánto corresponde a cada negocio: **SOS Madera** (estructuras de madera) y
**Top Redes Valencia** (redes de seguridad).

Está pensada para **tomar decisiones de gestión**: ver qué meses y categorías concentran
el gasto, qué proveedores pesan más, cuánto cuesta el personal y cómo se reparte todo
entre los dos negocios.

#### Lo que NO es

- **No es la contabilidad oficial** ni sustituye a la gestoría. Los importes salen de
  fotos y PDF de tickets y facturas, y puede haber errores de lectura, duplicados o
  facturas que falten.
- **El reparto entre negocios es una estimación.** Se basa en criterios internos (el tipo
  de material, los viajes a Madrid, el 20 % del local de Bétera…) y en un % para los
  gastos compartidos que se puede mover.
- No sirve para el IVA ni para los impuestos: para eso, los libros de la gestoría.

#### Cómo funciona

1. **Sube el Excel de gastos** (hoja «Gastos»). Cada gasto trae su negocio: *SOS Madera*,
   *Top Redes Valencia* o *Compartido*, y el % que va a Top Redes.
2. **Opcional: sube el coste de empresa de las nóminas** (el «Resumen de Nómina» en PDF
   de la gestoría, uno o varios meses). Cada trabajador se asigna a un negocio:
   - Juan Brox, Dulce, Ray y Christian: 95 % Top Redes y 5 % SOS Madera.
   - Raúl, Jose, Yunelfri y Edwin: 100 % SOS Madera.
3. **Elige los trimestres** y el **% de los gastos compartidos** que va a Top Redes en la
   barra lateral. Todos los gráficos y cifras se recalculan al momento.
4. **Opcional: sube las facturas emitidas** para ver ingresos y rentabilidad.
5. Revisa las pestañas: evolución mensual, rentabilidad, categorías, proveedores, personal,
   documentos con observaciones y el detalle con filtros y descarga.

Los importes de las facturas llevan **IVA incluido** (menos la retención de IRPF en el alquiler).
El personal es **coste de empresa**: salario bruto + Seguridad Social a cargo de la empresa.

#### Ingresos, rentabilidad y viabilidad

- **Ingresos:** sube las **facturas emitidas** en la barra lateral: un Excel/CSV con el listado
  (hay plantilla), los PDF de las facturas o el listado en PDF de la gestoría. Cada factura se
  asigna a un negocio (por la columna Negocio o por palabras como «red» o «madera») y se puede
  corregir a mano.
- **Rentabilidad** (pestaña propia): ingresos − gastos − personal, **sin IVA**, por mes y por negocio.
  Si faltan las nóminas de un mes, la app avisa porque el resultado saldría mejor de lo real.
- **Punto de equilibrio:** cuánto hay que facturar al mes, y cuántos trabajos, para cubrir costes.
- **Simulador de viabilidad:** precio, material, horas, kilómetros y otros gastos de un trabajo
  para ver su margen antes de aceptarlo (objetivo: 30–40 %).

#### Próximas mejoras

- Vincular gastos concretos (material, desplazamientos) a cada trabajo para ver su margen real.
- Comparar zonas o ciudades (Valencia, Madrid…) y el coste de cada viaje.
"""


with st.sidebar:
    st.header("1 · Ficheros")
    f_gastos = st.file_uploader("Excel de gastos (hoja «Gastos»)", type=["xlsx"], key="gastos")
    f_nom = st.file_uploader("Coste de empresa de nóminas y S. Social (opcional, uno o varios meses)",
                             type=["xlsx", "xls", "csv", "pdf"], key="nominas", accept_multiple_files=True,
                             help="El «Resumen de Nómina» en PDF que envía la gestoría (se lee solo), o un Excel/CSV con "
                                  "trabajador, mes, salario bruto, SS empresa y coste total. Puedes subir varios meses a la vez.")
    plantilla = pd.DataFrame({
        "Periodo": ["2026-10", "2026-10"], "Trabajador": ["Nombre Apellido", "Nombre Apellido 2"],
        "Salario bruto": [1500.00, 1400.00], "SS empresa": [480.00, 450.00], "Coste empresa": [1980.00, 1850.00]})
    st.download_button("Descargar plantilla de nóminas (CSV)", plantilla.to_csv(index=False, sep=";").encode("utf-8-sig"),
                       "plantilla_coste_nominas.csv", "text/csv",
                       help="Por si la gestoría no envía Excel: rellena una fila por trabajador y mes.")
    f_ing = st.file_uploader("Ingresos: facturas emitidas (opcional, Excel o PDF)",
                             type=["xlsx", "xls", "csv", "pdf"], key="ingresos", accept_multiple_files=True,
                             help="Un Excel/CSV con el listado de facturas emitidas (fecha, nº, cliente, base, IVA, total), "
                                  "o los PDF de las facturas (una por fichero o varias), o el listado en PDF de la gestoría.")
    plantilla_i = pd.DataFrame({
        "Fecha": ["15/10/2026", "20/10/2026"], "Nº factura": ["TR-2026-001", "SM-2026-001"],
        "Cliente": ["Nombre cliente", "Comunidad de propietarios"], "Concepto": ["Instalación red gatos balcón", "Refuerzo forjado de madera"],
        "Negocio": [NEG_TR, NEG_SOS], "Base imponible": [363.64, 2500.00], "IVA": [36.36, 250.00], "Total": [400.00, 2750.00]})
    st.download_button("Descargar plantilla de ingresos (CSV)", plantilla_i.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       "plantilla_facturas_emitidas.csv", "text/csv",
                       help="Una fila por factura emitida. La columna Negocio es opcional: si falta, se deduce del concepto.")

if not f_gastos:
    st.info("Sube el **Excel de gastos** en la barra lateral para ver el dashboard. "
            "Es el fichero con la hoja «Gastos» (columnas Fecha, Proveedor, Categoría, Total, Negocio, % Top Redes…).")
    st.markdown(EXPLICACION)
    st.stop()

with st.expander("ℹ️ Qué es esta app y cómo funciona", expanded=False):
    st.markdown(EXPLICACION)

try:
    gastos, pct_defecto, hoja = leer_gastos(f_gastos.getvalue())
except Exception as e:
    st.error(f"No he podido leer el Excel de gastos: {e}")
    st.stop()

with st.sidebar:
    st.header("2 · Filtros")
    trims = sorted(gastos["trimestre"].unique(), key=lambda s: (s[-4:], s))
    sel_trim = st.multiselect("Trimestre", trims, default=trims)
    st.header("3 · Reparto")
    pct_comp = st.slider("% de los gastos «Compartido» que va a Top Redes", 0, 100,
                         int(round(pct_defecto * 100)), step=5,
                         help="Se aplica a los gastos marcados como Compartido. El alquiler de Bétera mantiene "
                              "su % fijo (20 %) y los gastos asignados a un solo negocio no cambian.") / 100

if not sel_trim:
    st.warning("Selecciona al menos un trimestre.")
    st.stop()

g = aplicar_reparto(gastos[gastos["trimestre"].isin(sel_trim)], pct_comp)

# ---------------- nóminas ----------------
nom = None
if f_nom:
    partes, desconocidos = [], []
    for f in f_nom:
        d0 = leer_resumen_nomina(f.getvalue()) if f.name.lower().endswith(".pdf") else None
        if d0 is not None and not d0.empty:
            partes.append(d0)
        else:
            desconocidos.append(f)
    with st.expander("Nóminas · ficheros leídos y a qué negocio va cada trabajador", expanded=False):
        if partes:
            meses_leidos = sorted(pd.concat(partes)["mes"].unique())
            st.success(f"Leído el «Resumen de Nómina» de la gestoría: {', '.join(mes_txt(pd.Timestamp(m)) for m in meses_leidos)}.")
        for f in desconocidos:
            st.markdown(f"**{f.name}** · formato no reconocido: indica las columnas")
            try:
                nb = leer_nominas_bruto(f.getvalue(), f.name)
            except Exception as e:
                st.error(f"No he podido leer {f.name}: {e}")
                continue
            cols = list(nb.columns)
            c1, c2, c3, c4, c5 = st.columns(5)
            ninguna = "(ninguna)"
            def sel(col, label, kws, _f=f.name):
                g_ = adivinar(cols, kws)
                ops = [ninguna] + cols
                return col.selectbox(label, ops, index=ops.index(g_) if g_ in ops else 0, key=f"map_{_f}_{label}")
            c_nom = sel(c1, "Trabajador", KW_NOMBRE)
            c_per = sel(c2, "Periodo / mes", KW_PERIODO)
            c_bru = sel(c3, "Salario bruto", KW_BRUTO)
            c_ss = sel(c4, "SS a cargo de la empresa", KW_SS)
            c_cos = sel(c5, "Coste empresa total", KW_COSTE)
            mes_unico = None
            if c_per == ninguna:
                mes_unico = st.date_input("El fichero no trae periodo: ¿de qué mes es?", value=g["mes"].max().date(),
                                          format="DD/MM/YYYY", key=f"mes_{f.name}")
            if c_nom == ninguna or (c_cos == ninguna and (c_bru == ninguna or c_ss == ninguna)):
                st.warning("Necesito al menos la columna del trabajador y el coste empresa (o bruto + SS empresa).")
                continue
            d = pd.DataFrame({"trabajador": nb[c_nom].astype(str).str.strip()})
            d["bruto"] = _a_num(nb[c_bru]) if c_bru != ninguna else float("nan")
            d["ss"] = _a_num(nb[c_ss]) if c_ss != ninguna else float("nan")
            d["coste"] = _a_num(nb[c_cos]) if c_cos != ninguna else d["bruto"] + d["ss"]
            d["coste"] = d["coste"].fillna(d["bruto"].fillna(0) + d["ss"].fillna(0))
            if c_ss == ninguna and c_bru != ninguna:
                d["ss"] = d["coste"] - d["bruto"]
            if c_per != ninguna:
                d["mes"] = nb[c_per].map(a_mes)
            else:
                d["mes"] = pd.Timestamp(mes_unico).to_period("M").to_timestamp()
            d = d[d["trabajador"].ne("") & ~d["trabajador"].str.lower().isin(["nan", "none"])
                  & ~d["trabajador"].map(norm).str.startswith(("total", "suma", "totales"))
                  & d["coste"].notna() & d["mes"].notna()]
            partes.append(d[["trabajador", "mes", "bruto", "ss", "coste"]])

        if not partes:
            st.warning("No he encontrado filas de trabajadores con importe y mes.")
        else:
            d = pd.concat(partes, ignore_index=True)
            d["mes"] = pd.to_datetime(d["mes"])
            trab = sorted(d["trabajador"].unique())
            if "asig" not in st.session_state or set(st.session_state["asig"]["Trabajador"]) != set(trab):
                st.session_state["asig"] = pd.DataFrame({"Trabajador": trab,
                                                         "% Top Redes": [pct_tr_defecto(t) for t in trab]})
            st.markdown("**¿A qué negocio va el coste de cada trabajador?** "
                        "100 = todo Top Redes, 0 = todo SOS Madera.")
            asig = st.data_editor(st.session_state["asig"], hide_index=True, width="stretch",
                                  column_config={"Trabajador": st.column_config.TextColumn(disabled=True),
                                                 "% Top Redes": st.column_config.NumberColumn(min_value=0, max_value=100, step=5, format="%d %%")},
                                  key="editor_asig")
            st.caption("Por defecto: Juan Brox, Dulce, Ray (Raj Kumar) y Christian Villamizar 95 % Top Redes y 5 % SOS Madera; "
                       "Raúl López, Jose Ferreros, Yunelfri y Edwin Villamizar 100 % SOS Madera.")
            d = d.merge(asig.rename(columns={"Trabajador": "trabajador", "% Top Redes": "p"}), on="trabajador", how="left")
            d["p"] = d["p"].fillna(0) / 100
            d["imp_tr"] = d["coste"] * d["p"]
            d["imp_sos"] = d["coste"] - d["imp_tr"]
            d["trimestre"] = d["mes"].dt.quarter.astype(str) + "T " + d["mes"].dt.year.astype(str)
            fuera = d[~d["trimestre"].isin(sel_trim)]
            nom = d[d["trimestre"].isin(sel_trim)]
            if len(fuera):
                st.caption(f"{len(fuera)} filas de nóminas quedan fuera de los trimestres seleccionados.")

# ---------------- ingresos (facturas emitidas) ----------------
ing = None
if f_ing:
    with st.expander("Ingresos · facturas emitidas leídas y negocio de cada una", expanded=False):
        partes_i, stats_i = [], []
        for f in f_ing:
            if f.name.lower().endswith(".pdf"):
                try:
                    d0, tipo = leer_ingresos_pdf(f.getvalue(), f.name)
                    partes_i.append(d0)
                    stats_i.append({"Fichero": f.name, "Filas con datos": len(d0), "Sin fecha (subtotales, notas…)": 0, "Sin importe": 0, "Filas de totales": 0})
                    st.caption(f"**{f.name}**: {len(d0)} factura{'s' if len(d0) != 1 else ''} leída{'s' if len(d0) != 1 else ''} "
                               f"({'listado' if tipo == 'listado' else 'PDF de factura'}).")
                except Exception as e:
                    st.error(f"{f.name}: {e}")
                continue
            claves_i = KW_I_FECHA + KW_I_CLI + KW_I_BASE + KW_I_TOT + KW_I_IVA + KW_I_CON + KW_I_NUM
            st.markdown(f"**{f.name}** · comprueba la hoja y las columnas")
            try:
                hs = hojas_excel(f.getvalue(), f.name)
                hoja = None
                if len(hs) > 1:
                    rec = hoja_recomendada(f.getvalue(), f.name, claves_i)
                    hoja = st.selectbox("Hoja del Excel con el detalle de facturas", hs, index=hs.index(rec), key=f"hoja_{f.name}")
                tb = leer_tabla_generica(f.getvalue(), f.name, claves_i, hoja)
            except Exception as e:
                st.error(f"No he podido leer {f.name}: {e}")
                continue
            cols = list(tb.columns)
            ninguna = "(ninguna)"
            cc = st.columns(4) + st.columns(4)
            def sel(i, label, kws, tipo=None, _f=f.name, _h=hoja):
                g_ = adivinar_datos(tb, kws, tipo) if tipo else adivinar(cols, kws)
                ops = [ninguna] + cols
                return cc[i].selectbox(label, ops, index=ops.index(g_) if g_ in ops else 0, key=f"ing_{_f}_{_h}_{label}")
            c_fe = sel(0, "Fecha", KW_I_FECHA, "fecha")
            c_nu = sel(1, "Nº factura", KW_I_NUM)
            c_cl = sel(2, "Cliente", KW_I_CLI)
            c_co = sel(3, "Concepto", KW_I_CON)
            c_ba = sel(4, "Base imponible", KW_I_BASE, "num")
            c_iv = sel(5, "Cuota IVA", KW_I_IVA, "num")
            c_to = sel(6, "Total", KW_I_TOT, "num")
            c_ne = sel(7, "Negocio (opcional)", KW_I_NEG)
            iva_def = None
            con_iva = True
            if c_ba == ninguna and c_iv == ninguna:
                st.info(f"**{f.name}** solo trae un importe, sin base ni IVA por separado. Indica cómo es ese importe:")
                r1, r2 = st.columns([2, 1])
                con_iva = r1.radio("El importe es…", ["Sin IVA (es la base imponible)", "Con IVA incluido"], horizontal=True,
                                   key=f"coniva_{f.name}") == "Con IVA incluido"
                iva_def = r2.number_input("% de IVA", 0.0, 21.0, 10.0, 1.0, key=f"ivadef_{f.name}")
            if c_fe == ninguna or (c_to == ninguna and c_ba == ninguna):
                st.warning("Necesito al menos la fecha y el total (o la base imponible).")
                continue
            d = pd.DataFrame({"fecha": tb[c_fe].map(lambda v: v if hasattr(v, "year") else _fecha_txt(v))})
            d["num"] = tb[c_nu].astype(str) if c_nu != ninguna else ""
            d["cliente"] = tb[c_cl].astype(str) if c_cl != ninguna else ""
            d["concepto"] = tb[c_co].astype(str) if c_co != ninguna else ""
            d["total"] = tb[c_to].map(num_es) if c_to != ninguna else float("nan")
            d["base"] = tb[c_ba].map(num_es) if c_ba != ninguna else float("nan")
            d["cuota"] = tb[c_iv].map(num_es) if c_iv != ninguna else float("nan")
            if iva_def is not None:
                if con_iva:
                    d["base"] = (d["total"] / (1 + iva_def / 100)).round(2)
                else:
                    d["base"] = d["total"]
                    d["total"] = (d["base"] * (1 + iva_def / 100)).round(2)
                d["cuota"] = d["total"] - d["base"]
            d["base"] = d["base"].fillna(d["total"] - d["cuota"])
            d["cuota"] = d["cuota"].fillna(d["total"] - d["base"])
            d["total"] = d["total"].fillna(d["base"] + d["cuota"].fillna(0))
            d["neg_fichero"] = tb[c_ne].astype(str) if c_ne != ninguna else ""
            d["texto"] = d["cliente"] + " " + d["concepto"]
            d["archivo"] = f.name
            n_fich = len(d)
            es_total = d["cliente"].map(norm).str.startswith(("total", "suma")) | d["num"].map(norm).str.startswith(("total", "suma"))
            sin_fecha = pd.to_datetime(d["fecha"], errors="coerce").isna() & ~es_total
            sin_imp = d["total"].isna() & ~es_total & ~sin_fecha
            d = d[~es_total & ~sin_fecha & ~sin_imp]
            stats_i.append({"Fichero": f.name, "Filas con datos": n_fich, "Sin fecha (subtotales, notas…)": int(sin_fecha.sum()),
                            "Sin importe": int(sin_imp.sum()), "Filas de totales": int(es_total.sum())})
            partes_i.append(d)

        if partes_i:
            d = pd.concat(partes_i, ignore_index=True)
            d["fecha"] = pd.to_datetime(d["fecha"], errors="coerce")
            for c in ("num", "cliente", "concepto", "texto", "archivo"):
                d[c] = d.get(c, "").fillna("").astype(str)
            d["neg_fichero"] = d.get("neg_fichero", pd.Series("", index=d.index)).fillna("").astype(str)
            # quitar duplicados (misma factura subida dos veces)
            # quitar solo la misma factura subida en ficheros distintos: mismo nº (no vacío), fecha y total
            nn = d["num"].map(norm)
            valido = ~nn.isin(["", "nan", "none"])
            d["_k"] = nn + "|" + d["fecha"].dt.strftime("%Y%m%d").fillna("") + "|" + d["total"].round(2).astype(str)
            primero = d.groupby("_k")["archivo"].transform("first")
            dup = valido & d.duplicated("_k", keep="first") & (d["archivo"] != primero)
            # misma operación registrada en dos ficheros con numeraciones distintas (p. ej. factura y agenda)
            cli1 = d["cliente"].map(lambda x: (norm(x).split() or [""])[0])
            d["_k2"] = d["fecha"].dt.strftime("%Y%m%d").fillna("") + "|" + d["total"].round(2).astype(str) + "|" + cli1
            primero2 = d.groupby("_k2")["archivo"].transform("first")
            dup2 = (cli1 != "") & d.duplicated("_k2", keep="first") & (d["archivo"] != primero2) & ~dup
            if dup2.any():
                st.caption("Posibles repetidas entre ficheros (misma fecha, importe y cliente), contadas una sola vez: "
                           + "; ".join(f"{r.cliente} {r.fecha:%d/%m/%Y} {eur(r.total, 2)} ({r.archivo})" for r in d[dup2].itertuples()))
            dup = dup | dup2
            d = d.drop(columns="_k2")
            dups_por_fichero = d[dup].groupby("archivo").size()
            d = d[~dup].drop(columns="_k")
            for st_ in stats_i:
                st_["Repetidas en otro fichero"] = int(dups_por_fichero.get(st_["Fichero"], 0))

            def neg_auto(r):
                nf = norm(r["neg_fichero"])
                if "top" in nf or "redes" in nf or nf.startswith("tr") or nf in ("ray", "raj"):
                    return NEG_TR
                if "sos" in nf or "madera" in nf or nf in ("sm",):
                    return NEG_SOS
                return negocio_ingreso(r["texto"] + " " + r["num"])
            d["negocio"] = d.apply(neg_auto, axis=1)
            sin = d["negocio"].isna().sum()
            defecto_i = NEG_TR
            if sin:
                defecto_i = st.radio(f"{sin} factura(s) sin negocio claro (no traen columna Negocio ni palabras como «red» o «madera»). "
                                     "Asignarlas a:", [NEG_TR, NEG_SOS], horizontal=True, key="ing_def")
            d["negocio"] = d["negocio"].fillna(defecto_i)
            clave = "ing_" + "|".join(sorted(f.name for f in f_ing)) + str(defecto_i)
            if st.session_state.get("ing_clave") != clave:
                st.session_state["ing_clave"] = clave
                st.session_state["ing_tab"] = pd.DataFrame({
                    "Fecha": d["fecha"].dt.date, "Nº factura": d["num"], "Cliente": d["cliente"], "Concepto": d["concepto"],
                    "Base": d["base"].round(2), "IVA": d["cuota"].round(2), "Total": d["total"].round(2),
                    "Negocio": d["negocio"], "Archivo": d["archivo"]})
            st.markdown("**Revisa las facturas leídas.** Puedes corregir el negocio o cualquier importe.")
            ed = st.data_editor(st.session_state["ing_tab"], hide_index=True, width="stretch", num_rows="dynamic",
                                column_config={"Negocio": st.column_config.SelectboxColumn(options=[NEG_SOS, NEG_TR], required=True),
                                               "Fecha": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                               "Base": st.column_config.NumberColumn(format="%.2f €"),
                                               "IVA": st.column_config.NumberColumn(format="%.2f €"),
                                               "Total": st.column_config.NumberColumn(format="%.2f €")},
                                key="ing_editor")
            ing = pd.DataFrame({"fecha": pd.to_datetime(ed["Fecha"], errors="coerce"), "num": ed["Nº factura"],
                                "cliente": ed["Cliente"], "concepto": ed["Concepto"],
                                "base": pd.to_numeric(ed["Base"], errors="coerce").fillna(0),
                                "cuota": pd.to_numeric(ed["IVA"], errors="coerce").fillna(0),
                                "total": pd.to_numeric(ed["Total"], errors="coerce").fillna(0), "negocio": ed["Negocio"],
                                "archivo": ed["Archivo"].fillna("añadida a mano")})
            ing = ing[ing["fecha"].notna()]
            ing["mes"] = ing["fecha"].dt.to_period("M").dt.to_timestamp()
            ing["trimestre"] = ing["fecha"].dt.quarter.astype(str) + "T " + ing["fecha"].dt.year.astype(str)
            fuera_mask = ~ing["trimestre"].isin(sel_trim)
            fuera_por = ing[fuera_mask].groupby("archivo").size()
            ing_todo = ing.copy()
            ing = ing[~fuera_mask]
            suma_por = ing.groupby("archivo")["base"].sum()
            tot_por = ing.groupby("archivo")["total"].sum()
            cnt_por = ing.groupby("archivo").size()
            st.markdown("**Control por fichero** (para comprobar que no se pierde nada)")
            tabla_c = pd.DataFrame(stats_i)
            for c in ("Repetidas en otro fichero",):
                if c not in tabla_c:
                    tabla_c[c] = 0
            tabla_c["Fuera de los trimestres elegidos"] = tabla_c["Fichero"].map(lambda f_: int(fuera_por.get(f_, 0)))
            tabla_c["Facturas contadas"] = tabla_c["Fichero"].map(lambda f_: int(cnt_por.get(f_, 0)))
            tabla_c["Base contada (sin IVA)"] = tabla_c["Fichero"].map(lambda f_: eur(suma_por.get(f_, 0.0), 2))
            tabla_c["Total contado (con IVA)"] = tabla_c["Fichero"].map(lambda f_: eur(tot_por.get(f_, 0.0), 2))
            st.dataframe(tabla_c, hide_index=True, width="stretch")
            perdidas = int(tabla_c[["Sin importe", "Fuera de los trimestres elegidos"]].sum().sum())
            if perdidas:
                st.warning(f"{perdidas} fila(s) con fecha no se cuentan (sin importe o fuera de los trimestres "
                           "elegidos). Revisa las columnas elegidas o los trimestres de la barra lateral.")
            st.caption("Las filas sin fecha suelen ser subtotales o notas al final del Excel y no se cuentan. "
                       "Si alguna es una factura real, revisa la columna de fecha elegida.")
            st.caption("Los PDF se leen de forma automática y aproximada: comprueba fecha, número y base imponible.")

# --------------------------------------------------------------------------------------
# KPIs
# --------------------------------------------------------------------------------------
tot = g["total"].sum()
sos, tr = g["imp_sos"].sum(), g["imp_tr"].sum()
iva = g["cuota"].sum()
n_rev = int((g["obs"].str.len() > 0).sum())
per = ", ".join(sel_trim)

st.subheader(f"Resumen · {per}")
k = st.columns(5)
k[0].metric("Gasto total (facturas)", eur(tot), help="Suma de la columna Total: base + IVA − retención IRPF")
k[1].metric(f"SOS Madera · {pct(sos / tot) if tot else '–'}", eur(sos))
k[2].metric(f"Top Redes Valencia · {pct(tr / tot) if tot else '–'}", eur(tr))
k[3].metric("IVA soportado", eur(iva), help="Cuota de IVA de las facturas (no incluye el IVA autorrepercutido de proveedores extranjeros)")
k[4].metric("Documentos", f"{len(g)}", help=f"{n_rev} con observaciones (pestaña «A revisar»)")

if nom is not None and not nom.empty:
    cp = nom["coste"].sum()
    k2 = st.columns(5)
    k2[0].metric("Coste de personal", eur(cp), help="Coste empresa de las nóminas (bruto + Seguridad Social empresa). Solo de los meses cuyas nóminas has subido: " + ", ".join(mes_txt(m) for m in sorted(nom['mes'].unique())))
    k2[1].metric("Personal SOS Madera", eur(nom["imp_sos"].sum()))
    k2[2].metric("Personal Top Redes", eur(nom["imp_tr"].sum()))
    k2[3].metric("Gasto total con personal", eur(tot + cp))
    k2[4].metric("Trabajadores", f"{nom['trabajador'].nunique()}")

if ing is not None and not ing.empty:
    k3 = st.columns(5)
    k3[0].metric("Ingresos (sin IVA)", eur(ing["base"].sum()), help="Base imponible de las facturas emitidas subidas")
    k3[1].metric("Ingresos SOS Madera", eur(ing.loc[ing["negocio"] == NEG_SOS, "base"].sum()))
    k3[2].metric("Ingresos Top Redes", eur(ing.loc[ing["negocio"] == NEG_TR, "base"].sum()))
    k3[3].metric("Facturas emitidas", f"{len(ing)}")
    k3[4].metric("Importe medio (sin IVA)", eur(ing["base"].mean()))

# ---- Explicaciones automáticas
def explicaciones():
    out = []
    por_mes = g.groupby("mes")[["imp_sos", "imp_tr", "total"]].sum().sort_index()
    if len(por_mes):
        mx = por_mes["total"].idxmax()
        out.append(f"El mes con más gasto es **{mes_txt(mx)}**, con {eur(por_mes.loc[mx, 'total'])}.")
    cat = g.groupby("categoria")["total"].sum().sort_values(ascending=False)
    if len(cat):
        out.append(f"La categoría principal es **{cat.index[0]}**: {eur(cat.iloc[0])}, "
                   f"el {pct(cat.iloc[0] / tot)} del gasto.")
    if tot:
        out.append(f"Del gasto en facturas, **{pct(sos / tot)} es de SOS Madera** y **{pct(tr / tot)} de Top Redes**.")
    q = g.groupby("trimestre")["total"].sum()
    if len(q) >= 2:
        qs = sorted(q.index, key=lambda s: (s[-4:], s))
        a, b = q[qs[-2]], q[qs[-1]]
        if a:
            var = (b - a) / a
            out.append(f"Del {qs[-2]} al {qs[-1]} el gasto {'sube' if var > 0 else 'baja'} un {pct(abs(var))} "
                       f"({eur(a)} → {eur(b)}).")
    comp = g[g["negocio"] == NEG_COMP]["total"].sum()
    if comp:
        out.append(f"Hay {eur(comp)} en gastos **compartidos**; con el reparto elegido, el {pct(pct_comp)} va a Top Redes. "
                   "Puedes moverlo en la barra lateral.")
    grandes = g.sort_values("total", ascending=False).head(3)
    if len(grandes):
        out.append("Las tres facturas más grandes: " + "; ".join(
            f"{r.proveedor.split('(')[0].strip()} ({eur(r.total)})" for r in grandes.itertuples()) + ".")
    if nom is not None and not nom.empty and tot:
        cp = nom["coste"].sum()
        ms = sorted(nom["mes"].unique())
        fm = g[g["mes"].isin(ms)]["total"].sum()
        out.append(f"Nóminas subidas de {', '.join(mes_txt(pd.Timestamp(m)) for m in ms)}: coste de personal {eur(cp)}. "
                   f"En esos meses el personal es el {pct(cp / (fm + cp))} del gasto (facturas {eur(fm)} + nóminas).")
    if ing is not None and not ing.empty:
        mi = sorted(ing["mes"].unique())
        gb_ = g[g["mes"].isin(mi)]["base"].sum() + (nom[nom["mes"].isin(mi)]["coste"].sum() if nom is not None and not nom.empty else 0)
        out.append(f"Ingresos sin IVA de las facturas emitidas ({', '.join(mes_txt(pd.Timestamp(m)) for m in mi)}): "
                   f"**{eur(ing['base'].sum())}**. En esos meses, resultado aproximado (ingresos − gastos sin IVA − personal): "
                   f"**{eur(ing['base'].sum() - gb_)}**. Detalle en la pestaña «Rentabilidad».")
    if n_rev:
        out.append(f"**{n_rev} documentos tienen observaciones** pendientes de revisar (pestaña «A revisar»).")
    return out

with st.container(border=True):
    st.markdown("**Lo más importante**")
    for t in explicaciones():
        st.markdown("- " + t)

# --------------------------------------------------------------------------------------
# Pestañas
# --------------------------------------------------------------------------------------
tabs = st.tabs(["Evolución", "Rentabilidad", "Por categoría", "Proveedores", "Personal", "A revisar", "Detalle"])

# ---- Evolución mensual
with tabs[0]:
    pm = g.groupby("mes")[["imp_sos", "imp_tr"]].sum().sort_index()
    if nom is not None and not nom.empty:
        pn = nom.groupby("mes")[["imp_sos", "imp_tr"]].sum()
        pm = pm.add(pn, fill_value=0) if st.toggle("Incluir coste de personal", value=True) else pm
    x = [mes_txt(m) for m in pm.index]
    fig = go.Figure()
    fig.add_bar(x=x, y=pm["imp_sos"], name=NEG_SOS, marker_color=C_SOS,
                hovertemplate="%{x}<br>SOS Madera: %{y:,.2f} €<extra></extra>")
    fig.add_bar(x=x, y=pm["imp_tr"], name=NEG_TR, marker_color=C_TR,
                hovertemplate="%{x}<br>Top Redes: %{y:,.2f} €<extra></extra>")
    fig.update_traces(marker_line_width=0, marker_cornerradius=4)
    st.plotly_chart(layout(fig, 380), width="stretch")
    st.caption("Gasto de cada mes por negocio (IVA incluido). Los gastos compartidos se reparten con el % de la barra lateral.")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Reparto por trimestre**")
        pq = g.groupby("trimestre")[["total", "imp_sos", "imp_tr", "cuota"]].sum()
        pq = pq.loc[sorted(pq.index, key=lambda s: (s[-4:], s))]
        t = pd.DataFrame({"Trimestre": pq.index, "Total": pq["total"].map(lambda v: eur(v, 2)),
                          "SOS Madera": pq["imp_sos"].map(lambda v: eur(v, 2)),
                          "Top Redes": pq["imp_tr"].map(lambda v: eur(v, 2)),
                          "% Top Redes": (pq["imp_tr"] / pq["total"]).map(pct),
                          "IVA soportado": pq["cuota"].map(lambda v: eur(v, 2))})
        st.dataframe(t, hide_index=True, width="stretch")
    with c2:
        st.markdown("**Cómo se ha asignado cada gasto**")
        pa = g.groupby("negocio").agg(docs=("total", "size"), total=("total", "sum")).reindex([NEG_SOS, NEG_TR, NEG_COMP]).fillna(0)
        fig = go.Figure(go.Bar(y=pa.index, x=pa["total"], orientation="h",
                               marker_color=[COLORES[i] for i in pa.index], marker_cornerradius=4,
                               text=[f"{eur(v)} · {int(d)} docs" for v, d in zip(pa["total"], pa["docs"])],
                               textposition="outside", cliponaxis=False,
                               hovertemplate="%{y}: %{x:,.2f} €<extra></extra>"))
        fig = layout(fig, 220, legend=False)
        fig.update_xaxes(ticksuffix=" €", tickformat=",.0f", gridcolor=C_GRID, showgrid=True)
        fig.update_yaxes(ticksuffix="", autorange="reversed", showgrid=False)
        fig.update_layout(margin=dict(l=10, r=120, t=10, b=10))
        st.plotly_chart(fig, width="stretch")
        st.caption("«Compartido» son los gastos generales (combustible, comidas, gestoría, alquiler…) que se reparten entre los dos.")

# ---- Rentabilidad
with tabs[1]:
    C_ING, C_GAS, C_PER = "#00b894", "#6a4ce2", "#ee7fac"
    if ing is None or ing.empty:
        st.info("Sube en la barra lateral las **facturas emitidas** (Excel, CSV o PDF) para calcular la rentabilidad: "
                "ingresos menos gastos y personal, por mes y por negocio. Hay una plantilla CSV por si la necesitas.")
    else:
        st.caption("Todo **sin IVA**: ingresos = base imponible de las facturas emitidas; gastos = base imponible de las "
                   "facturas recibidas (repartida entre negocios); personal = coste de empresa. Es una aproximación de gestión.")
        meses_nom = set(nom["mes"].unique()) if nom is not None and not nom.empty else set()
        filas = []
        for ng, col_g, col_n in [(NEG_SOS, "imp_sos", "imp_sos"), (NEG_TR, "imp_tr", "imp_tr")]:
            share = (1 - g["pct_tr_ap"]) if ng == NEG_SOS else g["pct_tr_ap"]
            gb = (g["base"] * share).groupby(g["mes"]).sum()
            ib = ing[ing["negocio"] == ng].groupby("mes")["base"].sum()
            pb = nom.groupby("mes")[col_n].sum() if meses_nom else pd.Series(dtype=float)
            for m in sorted(set(gb.index) | set(ib.index)):
                filas.append({"negocio": ng, "mes": m, "ingresos": ib.get(m, 0.0), "gastos": gb.get(m, 0.0),
                              "personal": pb.get(m, 0.0), "con_nominas": m in meses_nom})
        R_ = pd.DataFrame(filas)
        R_["resultado"] = R_["ingresos"] - R_["gastos"] - R_["personal"]
        meses_ing = set(ing["mes"].unique())
        if not st.toggle("Incluir también los meses sin facturas emitidas subidas", value=False, key="rent_todos"):
            R_ = R_[R_["mes"].isin(meses_ing)]
            st.caption("Solo se comparan los meses con facturas emitidas subidas: "
                       + ", ".join(mes_txt(pd.Timestamp(m)) for m in sorted(meses_ing)) + ".")

        tot_n = R_.groupby("negocio")[["ingresos", "gastos", "personal", "resultado"]].sum().reindex([NEG_SOS, NEG_TR]).fillna(0)
        kk = st.columns(4)
        I_, G_, P_, Rs = tot_n.sum()
        kk[0].metric("Ingresos (sin IVA)", eur(I_))
        kk[1].metric("Gastos (sin IVA)", eur(G_))
        kk[2].metric("Personal", eur(P_))
        kk[3].metric("Resultado aproximado", eur(Rs), help="Ingresos − gastos − personal, en los meses seleccionados")
        sin_nom = sorted({m for m in R_["mes"] if m not in meses_nom})
        if sin_nom:
            st.warning("Faltan las nóminas de " + ", ".join(mes_txt(pd.Timestamp(m)) for m in sin_nom)
                       + ": en esos meses el personal cuenta 0 € y el resultado sale mejor de lo real.")

        c1, c2 = st.columns(2)
        for col, ng in [(c1, NEG_SOS), (c2, NEG_TR)]:
            with col:
                st.markdown(f"**{ng}**")
                r = R_[R_["negocio"] == ng].sort_values("mes")
                x = [mes_txt(pd.Timestamp(m)) for m in r["mes"]]
                fig = go.Figure()
                fig.add_bar(x=x, y=r["ingresos"], name="Ingresos", marker_color=C_ING, offsetgroup="i",
                            hovertemplate="%{x}<br>Ingresos: %{y:,.2f} €<extra></extra>")
                fig.add_bar(x=x, y=r["gastos"], name="Gastos", marker_color=C_GAS, offsetgroup="c",
                            hovertemplate="%{x}<br>Gastos: %{y:,.2f} €<extra></extra>")
                fig.add_bar(x=x, y=r["personal"], name="Personal", marker_color=C_PER, offsetgroup="c", base=r["gastos"],
                            hovertemplate="%{x}<br>Personal: %{y:,.2f} €<extra></extra>")
                fig.update_traces(marker_line_color="white", marker_line_width=1.5, marker_cornerradius=4)
                st.plotly_chart(layout(fig, 320), width="stretch", key=f"rent_{ng}")
                t = tot_n.loc[ng]
                mg = t["resultado"] / t["ingresos"] if t["ingresos"] else float("nan")
                st.markdown(f"Ingresos {eur(t['ingresos'])} · costes {eur(t['gastos'] + t['personal'])} · "
                            f"**resultado {eur(t['resultado'])}** ({pct(mg) if not pd.isna(mg) else '–'} de margen)")

        st.markdown("**Detalle mensual**")
        vt = R_.sort_values(["negocio", "mes"]).copy()
        vt["margen"] = vt["resultado"] / vt["ingresos"].where(vt["ingresos"] != 0)
        st.dataframe(pd.DataFrame({"Negocio": vt["negocio"], "Mes": vt["mes"].map(lambda m: mes_txt(pd.Timestamp(m))),
                                   "Ingresos": vt["ingresos"].map(lambda v: eur(v, 2)), "Gastos": vt["gastos"].map(lambda v: eur(v, 2)),
                                   "Personal": vt["personal"].map(lambda v: eur(v, 2)) + vt["con_nominas"].map(lambda b: "" if b else " (sin nóminas)"),
                                   "Resultado": vt["resultado"].map(lambda v: eur(v, 2)), "Margen": vt["margen"].map(pct)}),
                     hide_index=True, width="stretch")

        # ---- Punto de equilibrio
        st.markdown("---")
        st.markdown("### ¿Cuánto hay que facturar para cubrir costes?")
        meses_ok = sorted(set(R_["mes"]) & meses_nom) if meses_nom else sorted(set(R_["mes"]))
        st.caption("Coste medio mensual de cada negocio (gastos + personal) en "
                   + (", ".join(mes_txt(pd.Timestamp(m)) for m in meses_ok) if meses_ok else "–")
                   + ("" if meses_nom else " — sin nóminas subidas, solo gastos")
                   + ". Los gastos de un mes concreto pueden incluir compras grandes puntuales.")
        cc = st.columns(2)
        for col, ng in zip(cc, [NEG_SOS, NEG_TR]):
            r = R_[(R_["negocio"] == ng) & R_["mes"].isin(meses_ok)]
            coste_m = (r["gastos"] + r["personal"]).mean() if len(r) else float("nan")
            ii = ing[ing["negocio"] == ng]["base"]
            ticket_def = float(ii.mean()) if len(ii) else (364.0 if ng == NEG_TR else 2000.0)
            with col:
                st.markdown(f"**{ng}**")
                ticket = st.number_input("Importe medio por trabajo (sin IVA)", 0.0, 1_000_000.0, round(ticket_def, 2), 10.0,
                                         key=f"ticket_{ng}", help="Por defecto, la media de las facturas emitidas subidas")
                if pd.isna(coste_m) or not ticket:
                    st.write("–")
                else:
                    st.metric("Coste medio mensual", eur(coste_m))
                    st.markdown(f"Para cubrir costes hay que facturar unos **{eur(coste_m)} al mes sin IVA**, "
                                f"es decir, **{coste_m / ticket:.0f} trabajos al mes** de {eur(ticket)}.")
                    fm = ing[(ing["negocio"] == ng) & ing["mes"].isin(meses_ok)].groupby("mes")["base"].sum().mean()
                    if not pd.isna(fm):
                        st.caption(f"Facturación media actual en esos meses: {eur(fm)} al mes "
                                   f"({pct(fm / coste_m) if coste_m else '–'} de lo necesario).")

        # ---- Simulador de viabilidad de un trabajo
        st.markdown("---")
        st.markdown("### Simulador: ¿es viable este trabajo?")
        st.caption("Calcula el margen de un trabajo o proyecto antes de aceptarlo. Todo sin IVA.")
        s1, s2, s3 = st.columns(3)
        ng_s = s1.selectbox("Negocio", [NEG_TR, NEG_SOS], key="sim_neg")
        precio = s1.number_input("Precio al cliente (sin IVA)", 0.0, 1_000_000.0, 364.0 if ng_s == NEG_TR else 3000.0, 10.0, key="sim_precio")
        material = s1.number_input("Material", 0.0, 1_000_000.0, 60.0 if ng_s == NEG_TR else 800.0, 10.0, key="sim_mat")
        # coste/hora por defecto a partir de las nóminas (≈ 160 h al mes por persona)
        ch_def = 20.0
        if meses_nom:
            col_n = "imp_tr" if ng_s == NEG_TR else "imp_sos"
            pm_ = nom.groupby("mes")[col_n].sum().mean()
            per_ = nom[nom[col_n] > 0].groupby("mes")["trabajador"].nunique().mean()
            if per_ and pm_:
                ch_def = round(pm_ / (per_ * 160), 2)
        horas = s2.number_input("Horas de trabajo (personas × horas)", 0.0, 10_000.0, 6.0 if ng_s == NEG_TR else 40.0, 0.5, key="sim_h")
        coste_h = s2.number_input("Coste por hora de personal", 0.0, 500.0, ch_def, 0.5, key="sim_ch",
                                  help="Por defecto: coste de personal medio del negocio ÷ (trabajadores × 160 h)")
        km = s2.number_input("Kilómetros (ida y vuelta)", 0.0, 10_000.0, 40.0, 5.0, key="sim_km")
        eur_km = s3.number_input("Coste por km (combustible + desgaste)", 0.0, 5.0, 0.25, 0.01, key="sim_ekm")
        otros = s3.number_input("Otros (dietas, alojamiento, parking, peajes…)", 0.0, 100_000.0, 0.0, 5.0, key="sim_otros")
        gen = s3.number_input("% de gastos generales a cubrir (local, gestoría, publicidad…)", 0.0, 100.0, 10.0, 1.0, key="sim_gen",
                              help="Porcentaje del precio que reservas para los costes fijos de la empresa") / 100
        coste_dir = material + horas * coste_h + km * eur_km + otros
        coste_tot = coste_dir + precio * gen
        margen = precio - coste_tot
        mpct = margen / precio if precio else float("nan")
        m1, m2, m3 = st.columns(3)
        m1.metric("Coste directo", eur(coste_dir, 2))
        m2.metric("Coste total (con generales)", eur(coste_tot, 2))
        m3.metric("Margen", eur(margen, 2), pct(mpct) if not pd.isna(mpct) else None,
                  delta_color="normal" if margen >= 0 else "inverse")
        if pd.isna(mpct):
            pass
        elif mpct >= 0.30:
            st.success(f"✅ Viable: margen del {pct(mpct)}, dentro o por encima del objetivo del 30–40 %.")
        elif mpct >= 0.15:
            st.warning(f"⚠️ Ajustado: margen del {pct(mpct)}. Revisa el precio o los costes.")
        else:
            st.error(f"❌ Poco rentable: margen del {pct(mpct)}.")
        if precio and margen < precio * 0.30:
            precio_min = coste_dir / (1 - gen - 0.30) if (1 - gen - 0.30) > 0 else float("nan")
            if not pd.isna(precio_min):
                st.caption(f"Para llegar a un 30 % de margen, el precio debería ser de unos {eur(precio_min, 2)} sin IVA.")

# ---- Por categoría
with tabs[2]:
    pc = g.groupby("categoria")[["imp_sos", "imp_tr", "total"]].sum().sort_values("total")
    fig = go.Figure()
    fig.add_bar(y=pc.index, x=pc["imp_sos"], name=NEG_SOS, orientation="h", marker_color=C_SOS,
                hovertemplate="%{y}<br>SOS Madera: %{x:,.2f} €<extra></extra>")
    fig.add_bar(y=pc.index, x=pc["imp_tr"], name=NEG_TR, orientation="h", marker_color=C_TR,
                hovertemplate="%{y}<br>Top Redes: %{x:,.2f} €<extra></extra>")
    fig.update_traces(marker_line_width=0, marker_cornerradius=4)
    fig = layout(fig, max(380, 32 * len(pc) + 80))
    fig.update_layout(barmode="stack")
    fig.update_traces(marker_line_color="white", marker_line_width=2)
    fig.update_xaxes(ticksuffix=" €", tickformat=",.0f", gridcolor=C_GRID, showgrid=True)
    fig.update_yaxes(ticksuffix="", tickformat=None, showgrid=False)
    st.plotly_chart(fig, width="stretch")
    cat = g.groupby("categoria")["total"].sum().sort_values(ascending=False)
    top3 = cat.head(3)
    st.caption("Gasto por categoría, dividido entre los dos negocios. Las tres primeras ("
               + ", ".join(f"{c}: {pct(v / tot)}" for c, v in top3.items()) + ") concentran el "
               + pct(top3.sum() / tot) + " del gasto.")

# ---- Proveedores
with tabs[3]:
    n_top = st.slider("Número de proveedores", 5, 25, 12)
    g["prov_corto"] = g["proveedor"].str.replace(r"\s*\(.*\)", "", regex=True).str.strip()
    pp = g.groupby("prov_corto").agg(total=("total", "sum"), docs=("total", "size"),
                                     sos=("imp_sos", "sum"), tr=("imp_tr", "sum")).sort_values("total", ascending=False).head(n_top)
    pp = pp.iloc[::-1]
    fig = go.Figure()
    fig.add_bar(y=pp.index, x=pp["sos"], name=NEG_SOS, orientation="h", marker_color=C_SOS,
                customdata=pp["docs"], hovertemplate="%{y}<br>SOS Madera: %{x:,.2f} €<br>%{customdata} documentos<extra></extra>")
    fig.add_bar(y=pp.index, x=pp["tr"], name=NEG_TR, orientation="h", marker_color=C_TR,
                customdata=pp["docs"], hovertemplate="%{y}<br>Top Redes: %{x:,.2f} €<br>%{customdata} documentos<extra></extra>")
    fig = layout(fig, max(380, 30 * len(pp) + 80))
    fig.update_layout(barmode="stack")
    fig.update_traces(marker_line_color="white", marker_line_width=2, marker_cornerradius=4)
    fig.update_xaxes(ticksuffix=" €", tickformat=",.0f", gridcolor=C_GRID, showgrid=True)
    fig.update_yaxes(ticksuffix="", tickformat=None, showgrid=False)
    st.plotly_chart(fig, width="stretch")
    st.caption(f"Los {n_top} proveedores con más gasto suman {eur(pp['total'].sum())} "
               f"({pct(pp['total'].sum() / tot)} del total).")

# ---- Personal
with tabs[4]:
    if nom is None or nom.empty:
        st.info("Sube en la barra lateral el **fichero de coste de empresa** que envía la gestoría "
                "(Excel, CSV o PDF con una tabla) para ver aquí el coste de nóminas y Seguridad Social. "
                "Si no tienes el formato, descarga la plantilla CSV.")
    else:
        c1, c2 = st.columns([3, 2])
        with c1:
            pn = nom.groupby("mes")[["imp_sos", "imp_tr"]].sum().sort_index()
            fig = go.Figure()
            fig.add_bar(x=[mes_txt(m) for m in pn.index], y=pn["imp_sos"], name=NEG_SOS, marker_color=C_SOS,
                        hovertemplate="%{x}<br>SOS Madera: %{y:,.2f} €<extra></extra>")
            fig.add_bar(x=[mes_txt(m) for m in pn.index], y=pn["imp_tr"], name=NEG_TR, marker_color=C_TR,
                        hovertemplate="%{x}<br>Top Redes: %{y:,.2f} €<extra></extra>")
            fig.update_traces(marker_line_width=0, marker_cornerradius=4)
            st.plotly_chart(layout(fig, 340), width="stretch")
            st.caption("Coste de empresa de las nóminas cada mes, según la asignación de cada trabajador.")
        with c2:
            pt = nom.groupby("trabajador").agg(bruto=("bruto", "sum"), ss=("ss", "sum"), coste=("coste", "sum"),
                                               p=("p", "first")).sort_values("coste", ascending=False)
            st.dataframe(pd.DataFrame({
                "Trabajador": pt.index, "Bruto": pt["bruto"].map(lambda v: eur(v, 2)),
                "SS empresa": pt["ss"].map(lambda v: eur(v, 2)), "Coste empresa": pt["coste"].map(lambda v: eur(v, 2)),
                "% Top Redes": pt["p"].map(pct)}), hide_index=True, width="stretch")
            ss_tot, br_tot = nom["ss"].sum(), nom["bruto"].sum()
            if br_tot and not pd.isna(ss_tot):
                st.caption(f"La Seguridad Social a cargo de la empresa equivale al {pct(ss_tot / br_tot, 1)} del salario bruto.")

        st.markdown("**Coste total por negocio (facturas + personal)**")
        tabla = pd.DataFrame({
            "Concepto": ["Facturas de gastos", "Personal (nóminas + SS)", "Total"],
            "SOS Madera": [sos, nom["imp_sos"].sum(), sos + nom["imp_sos"].sum()],
            "Top Redes Valencia": [tr, nom["imp_tr"].sum(), tr + nom["imp_tr"].sum()]})
        tabla["Total"] = tabla["SOS Madera"] + tabla["Top Redes Valencia"]
        st.dataframe(tabla.assign(**{c: tabla[c].map(lambda v: eur(v, 2)) for c in ["SOS Madera", "Top Redes Valencia", "Total"]}),
                     hide_index=True, width="stretch")

# ---- A revisar
with tabs[5]:
    rev = g[g["obs"].str.len() > 0].sort_values("fecha")
    st.caption(f"{len(rev)} documentos con observaciones (facturas a pedir, duplicados posibles, IVA a revisar…).")
    st.dataframe(pd.DataFrame({"Fecha": rev["fecha"].dt.strftime("%d/%m/%Y"), "Proveedor": rev["proveedor"],
                               "Nº doc.": rev["num"], "Total": rev["total"].map(lambda v: eur(v, 2)),
                               "Negocio": rev["negocio"], "Observación": rev["obs"]}),
                 hide_index=True, width="stretch", height=520)

# ---- Detalle
with tabs[6]:
    c1, c2, c3 = st.columns(3)
    f_neg = c1.multiselect("Negocio", [NEG_SOS, NEG_TR, NEG_COMP], default=[NEG_SOS, NEG_TR, NEG_COMP])
    f_cat = c2.multiselect("Categoría", sorted(g["categoria"].unique()))
    f_txt = c3.text_input("Buscar proveedor o concepto")
    d = g[g["negocio"].isin(f_neg)]
    if f_cat:
        d = d[d["categoria"].isin(f_cat)]
    if f_txt:
        d = d[d["proveedor"].str.contains(f_txt, case=False) | d["concepto"].str.contains(f_txt, case=False)]
    vista = pd.DataFrame({"Fecha": d["fecha"].dt.date, "Proveedor": d["proveedor"], "Nº doc.": d["num"],
                          "Concepto": d["concepto"], "Categoría": d["categoria"], "Base": d["base"],
                          "IVA": d["cuota"], "Total": d["total"], "Negocio": d["negocio"],
                          "% Top Redes": d["pct_tr_ap"] * 100, "SOS Madera": d["imp_sos"], "Top Redes": d["imp_tr"]})
    st.dataframe(vista, hide_index=True, width="stretch", height=520,
                 column_config={k: st.column_config.NumberColumn(format="%.2f €") for k in ["Base", "IVA", "Total", "SOS Madera", "Top Redes"]}
                 | {"% Top Redes": st.column_config.NumberColumn(format="%.0f %%"),
                    "Fecha": st.column_config.DateColumn(format="DD/MM/YYYY")})
    st.caption(f"{len(d)} documentos · {eur(d['total'].sum(), 2)}")
    st.download_button("Descargar esta vista (CSV)", vista.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                       "gastos_filtrados.csv", "text/csv")
