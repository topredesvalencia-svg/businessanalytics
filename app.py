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
4. Revisa las pestañas: evolución mensual, categorías, proveedores, personal, documentos
   con observaciones y el detalle con filtros y descarga.

Los importes de las facturas llevan **IVA incluido** (menos la retención de IRPF en el alquiler).
El personal es **coste de empresa**: salario bruto + Seguridad Social a cargo de la empresa.

#### Próximas mejoras

- **Ingresos:** subir los trabajos realizados y facturados (instalaciones de Top Redes y
  obras de SOS Madera), con su importe y su fecha.
- **Rentabilidad:** cruzar ingresos con gastos y personal para sacar el margen por mes,
  por negocio y por trabajo.
- **Viabilidad de proyectos:** estimar si un proyecto o una zona nueva sale rentable
  (material, desplazamientos, horas de personal y precio) antes de aceptarlo.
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
tabs = st.tabs(["Evolución", "Por categoría", "Proveedores", "Personal", "A revisar", "Detalle"])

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

# ---- Por categoría
with tabs[1]:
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
with tabs[2]:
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
with tabs[3]:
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
with tabs[4]:
    rev = g[g["obs"].str.len() > 0].sort_values("fecha")
    st.caption(f"{len(rev)} documentos con observaciones (facturas a pedir, duplicados posibles, IVA a revisar…).")
    st.dataframe(pd.DataFrame({"Fecha": rev["fecha"].dt.strftime("%d/%m/%Y"), "Proveedor": rev["proveedor"],
                               "Nº doc.": rev["num"], "Total": rev["total"].map(lambda v: eur(v, 2)),
                               "Negocio": rev["negocio"], "Observación": rev["obs"]}),
                 hide_index=True, width="stretch", height=520)

# ---- Detalle
with tabs[5]:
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
