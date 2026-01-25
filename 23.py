# -*- coding: utf-8 -*-
"""
App monolítica con:
- Autoguardado de Usuarios (agregar / reset / activar-desactivar).
- Permisos finos (Admin/Editor/Lector).
- Validación de folios duplicados (estricto configurable).
- Reporte mensual automático y manual (PDF + Excel) para la hoja del periodo (Pagos YYYY-MM, **mes calendario 1→último día**).
- Auditoría segura (discreta) PERSISTENTE fuera de Excel, en carpeta oculta ./.audit al lado del Excel maestro.
  * Ofuscación básica (XOR + Base64) con llave derivada de la ruta del Excel.
  * Opcional: también registrar en la hoja Seguimiento del Excel.
- **Regla de pago 1–10**: del 1 al 10 puedes pagar; si HOY > 10 y el domicilio no ha pagado el **mes actual**, el **chip se desactiva**.
- Todo en UN SOLO archivo (ideal para empaquetar con PyInstaller).
"""
import os
import json
import hashlib
import unicodedata
from datetime import datetime, date
from typing import Optional, Tuple, List, Dict
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd

# Librerías para PDF
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import cm

# ===============================
# CONFIGURACIÓN GENERAL
# ===============================
APP_TITLE = "Sistema General"
# Excel maestro: un solo archivo con varias hojas
HOJA_PAGOS_PREFIX = "Pagos"  # Se usa 'Pagos YYYY-MM' por **mes calendario**
HOJA_CHIPS = "Chips"
HOJA_USUARIOS = "Usuarios"
HOJA_SEGUIMIENTO = "Seguimiento"  # Bitácora (opcional, se puede apagar)

# Config local (para recordar ruta del Excel y opciones)
CONFIG_FILE = "app_config.json"

# Auditoría segura (discreta) fuera de Excel
AUDIT_DIR_NAME = ".audit"  # carpeta oculta junto al Excel maestro
AUDIT_FILE_NAME = "seguimiento.log"

# Inicio de ventana
START_MODE = "maximized"

# Criterio de pago “al día” y ventana 1–10
PAGO_UMBRAL = 1.0
MONTO_MENSUAL_FIJO = 700.00
VIALIDAD_DEFAULT = "AVENIDA PROLONGACIÓN LOMAS DEL ÁNGEL"

# Roles
ROLES_PERMITIDOS = ("Admin", "Editor", "Lector")

# Permisos finos
PERMISOS = {
    "Admin":   {"registrar": True,  "editar": True,  "eliminar": True},
    "Editor":  {"registrar": True,  "editar": True,  "eliminar": False},
    "Lector":  {"registrar": False, "editar": False, "eliminar": False},
}

# --- ADMIN TOTAL (fallback) ---
SUPERADMIN_USER = "admin"
SUPERADMIN_PASS = "151312"

# Columnas internas
PAGOS_COLS = [
    "calle", "numero", "folio_pago",
    "monto_mensual", "monto_pagado",
    "monto_efectivo", "monto_transferencia",
    "metodo_pago", "fecha", "hora"
]

CHIPS_COLS = [
    "numero_registro", "codigo", "registrante",
    "calle", "numero", "telefono", "fecha_registro",
    "chip", "marca", "modelo", "placas", "color",
    "vialidad", "activo"
]

USUARIOS_COLS = [
    "usuario", "nombre_completo", "password_hash", "rol", "activo", "creado", "actualizado"
]

SEGUIMIENTO_COLS = [
    "timestamp", "usuario", "nombre", "rol", "accion", "modulo", "detalle"
]

HEADERS_BONITOS_PAGOS = {
    "calle": "Calle", "numero": "Número", "folio_pago": "Folio de pago",
    "monto_mensual": "Monto mensual", "monto_pagado": "Monto pagado (total)",
    "monto_efectivo": "Monto en efectivo", "monto_transferencia": "Monto en transferencia",
    "metodo_pago": "Método de pago", "fecha": "Fecha", "hora": "Hora",
}

HEADERS_BONITOS_CHIPS = {
    "numero_registro": "Número de registro", "codigo": "Código", "registrante": "Registrante",
    "calle": "Calle", "numero": "Número", "telefono": "Teléfono", "fecha_registro": "Fecha de registro",
    "chip": "Chip", "marca": "Marca", "modelo": "Modelo", "placas": "Placas", "color": "Color",
    "vialidad": "Vialidad", "activo": "Estado del chip",
}

HEADERS_BONITOS_USUARIOS = {
    "usuario": "Usuario", "nombre_completo": "Nombre completo", "password_hash": "Hash", "rol": "Rol",
    "activo": "Activo", "creado": "Creado", "actualizado": "Actualizado"
}

HEADERS_INTERNOS_POR_BONITO_PAGOS = {v: k for k, v in HEADERS_BONITOS_PAGOS.items()}
HEADERS_INTERNOS_POR_BONITO_CHIPS = {v: k for k, v in HEADERS_BONITOS_CHIPS.items()}
HEADERS_INTERNOS_POR_BONITO_USUARIOS = {v: k for k, v in HEADERS_BONITOS_USUARIOS.items()}

# ============ CALLES CANÓNICAS ============
CALLES_COMPLETAS = [
    "AVENIDA PROLONGACIÓN LOMAS DEL ÁNGEL",
    "CERRADA ARENOSO",
    "CERRADA LA MALINCHE",
    "CERRADA NEVADO DE COLIMA",
    "CERRADA NEVADO DE TOLUCA",
    "CERRADA PICO DE ORIZABA",
    "CERRADA POPOCATEPETL",
    "CERRADA TEOTEPEC",
    "RETORNO LOMA BONITA",
    "RETORNO LOMA HERRADURA",
    "RETORNO LOMA ESMERALDA",
    "RETORNO LOMA LINDA",
]

CODIGO_CALLE = {
    "avenida prolongación lomas del ángel": "LA",
    "arenoso": "AR", "la malinche": "LM",
    "nevado de colima": "NC", "nevado de toluca": "NT",
    "pico de orizaba": "PO", "popocatepetl": "PP",
    "teotepec": "TE",
    "loma bonita": "LB", "loma herradura": "LH",
    "loma esmeralda": "LE", "loma linda": "LL",
}

MESES_ES = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]
MESES_POR_NUM = {i+1: MESES_ES[i] for i in range(12)}
MESES_POR_NOMBRE = {m: i+1 for i, m in enumerate(MESES_ES)}

# ===============================
# UTILIDADES
# ===============================
def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except:
            return {}
    return {}


def save_config(cfg: dict):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except:
        pass


def hash_password(s: str) -> str:
    return hashlib.sha256((s or "").encode("utf-8")).hexdigest()


def quitar_acentos(s: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')


def norm(s: str) -> str:
    s = str(s or "").strip()
    s = quitar_acentos(s).lower()
    s = ' '.join(s.split())
    return s


def smart_title_es(texto: str) -> str:
    excepciones = {"de","del","la","las","los","y","o","u","e","al"}
    palabras = (texto or "").split()
    res = []
    for i, p in enumerate(palabras):
        pl = p.lower()
        res.append(pl if (i>0 and pl in excepciones) else pl.capitalize())
    return " ".join(res)


def display_desde_completo(full: str) -> str:
    s = (full or "").strip()
    us = s.upper()
    if us.startswith("CERRADA "): s = s[8:].strip()
    elif us.startswith("RETORNO "): s = s[8:].strip()
    elif s.startswith("Cda. "): s = s[5:].strip()
    elif s.startswith("Retn. "): s = s[6:].strip()
    return smart_title_es(s)


def construir_mapeos_calles() -> Tuple[Dict[str,str], Dict[str,str], Dict[str,str]]:
    disp2full, full2disp, normdisp2full = {}, {}, {}
    for full in CALLES_COMPLETAS:
        disp = display_desde_completo(full)
        disp2full[disp] = full
        full2disp[full] = disp
        normdisp2full[norm(disp)] = full
    return disp2full, full2disp, normdisp2full

DISP2FULL, FULL2DISP, NORMDISP2FULL = construir_mapeos_calles()
CALLES_DISPLAY = sorted(DISP2FULL.keys())


def fecha_hoy_texto():
    hoy = datetime.now()
    return f"{hoy.day:02d}", MESES_ES[hoy.month-1], f"{hoy.year}"


def hora_actual_hm():
    now = datetime.now()
    return f"{now.hour:02d}", f"{now.minute:02d}"


def construir_fecha_texto(dia_2d: str, mes_palabra: str, anio_4d: str) -> str:
    m = norm(mes_palabra)
    if m.isdigit():
        m = MESES_POR_NUM.get(int(m), m)
    return f"{dia_2d} {m} {anio_4d}"


def formatear_fecha_si_posible(val):
    if pd.isna(val):
        return ""
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return ""
        partes = s.split()
        if len(partes) == 3 and partes[1].lower() in MESES_POR_NOMBRE:
            try:
                d = int(partes[0]); a = int(partes[2])
                return f"{d:02d} {partes[1].lower()} {a}"
            except:
                pass
        try:
            dt = pd.to_datetime(s, dayfirst=True, errors="raise")
            return f"{dt.day:02d} {MESES_POR_NUM[dt.month]} {dt.year}"
        except:
            return s
    try:
        dt = pd.to_datetime(val, dayfirst=True, errors="raise")
        return f"{dt.day:02d} {MESES_POR_NUM[dt.month]} {dt.year}"
    except:
        return str(val)


# Manejo fiel de NUMERO: siempre TEXTO EXACTO
def _to_str_exact(x):
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if s.endswith(".0"):
        try:
            f = float(s)
            if f.is_integer():
                return str(int(f))
        except:
            pass
    return s

# ===============================
# AUDITORÍA SEGURA (obfuscada + carpeta oculta)
# ===============================
def _get_audit_dir(base_path: str) -> str:
    base_dir = os.path.dirname(base_path) if base_path else os.getcwd()
    audit_dir = os.path.join(base_dir, AUDIT_DIR_NAME)
    try:
        os.makedirs(audit_dir, exist_ok=True)
        if os.name == "nt":
            try:
                import ctypes
                FILE_ATTRIBUTE_HIDDEN = 0x02
                ctypes.windll.kernel32.SetFileAttributesW(str(audit_dir), FILE_ATTRIBUTE_HIDDEN)
            except Exception:
                pass
        # POSIX: oculto por punto inicial
    except Exception:
        pass
    return audit_dir


def _audit_file_path(base_path: str) -> str:
    return os.path.join(_get_audit_dir(base_path), AUDIT_FILE_NAME)


def _derive_key(master_path: str) -> bytes:
    salt = b"MANTENIMIENTO_CONDOMINIO_V1"
    s = (master_path or "").encode("utf-8")
    return hashlib.sha256(salt + s).digest()


def _obf_encrypt(plain: str, key: bytes) -> str:
    b = plain.encode("utf-8")
    x = bytes([b[i] ^ key[i % len(key)] for i in range(len(b))])
    import base64
    return base64.b64encode(x).decode("ascii")


def _obf_decrypt(token: str, key: bytes) -> str:
    import base64
    x = base64.b64decode(token.encode("ascii"))
    b = bytes([x[i] ^ key[i % len(key)] for i in range(len(x))])
    return b.decode("utf-8", errors="replace")


def _secure_audit_append(base_path: str, row: dict):
    try:
        key = _derive_key(base_path or "")
        payload = json.dumps(row, ensure_ascii=False)
        token = _obf_encrypt(payload, key)
        apath = _audit_file_path(base_path)
        with open(apath, "a", encoding="utf-8") as f:
            f.write(f"{row.get('timestamp','')}\t{token}\n")
    except Exception:
        pass


def _secure_audit_load(base_path: str) -> pd.DataFrame:
    apath = _audit_file_path(base_path)
    rows = []
    if not os.path.exists(apath):
        return pd.DataFrame(columns=SEGUIMIENTO_COLS)
    key = _derive_key(base_path or "")
    try:
        with open(apath, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    ts, token = line.split("\t", 1)
                    payload = _obf_decrypt(token, key)
                    data = json.loads(payload)
                    row = {c: data.get(c, "") for c in SEGUIMIENTO_COLS}
                    if not row.get("timestamp"):
                        row["timestamp"] = ts
                    rows.append(row)
                except Exception:
                    pass
    except Exception:
        return pd.DataFrame(columns=SEGUIMIENTO_COLS)
    return pd.DataFrame(rows)

# ===============================
# PERIODO: Mes calendario (1 -> último día)
# ===============================

def _periodo_actual_info(hoy: Optional[date] = None) -> Dict[str, object]:
    """Periodo por mes calendario (1 al último día), hoja: 'Pagos YYYY-MM'."""
    hoy = hoy or date.today()
    # primer día del mes
    inicio = date(hoy.year, hoy.month, 1)
    # último día del mes: avanzar al 1 del mes siguiente y restar 1 día
    if hoy.month == 12:
        siguiente_mes = date(hoy.year+1, 1, 1)
    else:
        siguiente_mes = date(hoy.year, hoy.month+1, 1)
    fin = siguiente_mes - pd.Timedelta(days=1)
    # etiqueta y nombre de hoja
    label = f"{inicio.year:04d}-{inicio.month:02d}"
    sheet = f"{HOJA_PAGOS_PREFIX} {label}"
    return {"inicio": inicio, "fin": fin.date() if hasattr(fin, 'date') else fin, "label": label, "sheet": sheet}


def _listar_hojas_xlsx(path: str) -> List[str]:
    if not os.path.exists(path):
        return []
    try:
        x = pd.ExcelFile(path, engine="openpyxl")
        return list(x.sheet_names)
    except:
        return []


def _crear_hoja_periodo_si_falta(path: str, sheet_name: str, df_chips_base: pd.DataFrame):
    hojas = _listar_hojas_xlsx(path)
    if sheet_name in hojas:
        return
    base = pd.DataFrame(columns=PAGOS_COLS)
    if df_chips_base is not None and not df_chips_base.empty:
        doms = df_chips_base[["calle", "numero"]].copy()
        doms["calle"] = doms["calle"].astype(str)
        doms["numero"] = doms["numero"].apply(_to_str_exact)
        doms = doms.drop_duplicates().sort_values(["calle", "numero"])
        base["calle"] = doms["calle"]; base["numero"] = doms["numero"]
        base["folio_pago"] = ""
        base["monto_mensual"] = MONTO_MENSUAL_FIJO
        base["monto_pagado"] = 0.0
        base["monto_efectivo"] = 0.0
        base["monto_transferencia"] = 0.0
        base["metodo_pago"] = ""
        base["fecha"] = ""
        base["hora"] = ""
    try:
        mode = "a" if os.path.exists(path) else "w"
        if mode == "a":
            with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
                base.rename(columns=HEADERS_BONITOS_PAGOS).to_excel(w, sheet_name=sheet_name, index=False)
        else:
            with pd.ExcelWriter(path, engine="openpyxl", mode="w") as w:
                base.rename(columns=HEADERS_BONITOS_PAGOS).to_excel(w, sheet_name=sheet_name, index=False)
    except (PermissionError, OSError):
        pass

# ===============================
# PAGO EN MES ACTUAL + REGLA 1–10
# ===============================

def pago_al_dia_para(calle_full: str, numero_raw: str, df_pagos_periodo: pd.DataFrame) -> Tuple[bool, Optional[date]]:
    """
    Determina si el domicilio está al día en el MES ACTUAL.

    - Se considera al día si en la hoja del mes actual existe un pago con
      monto_pagado >= MONTO_MENSUAL_FIJO.
    - Ventana de pago: del 1 al 10. Si HOY > 10 y no hay pago del mes actual,
      se considera NO al día.
    """
    calle_full = str(calle_full or "")
    numero_raw = _to_str_exact(numero_raw)
    if df_pagos_periodo is None or df_pagos_periodo.empty:
        return (False, None)
    try:
        df = df_pagos_periodo.copy()
        dom_norm = norm(display_desde_completo(calle_full))
        df["_calle_disp_norm"] = df["calle"].astype(str).apply(display_desde_completo).apply(norm)
        df["_numero_raw"] = df["numero"].astype(str).apply(_to_str_exact)
        df = df.loc[(df["_calle_disp_norm"] == dom_norm) & (df["_numero_raw"] == numero_raw)]
    except Exception:
        return (False, None)
    if df.empty:
        return (False, None)
    al_dia, ultima = False, None
    for _, r in df.iterrows():
        mp = pd.to_numeric(r.get("monto_pagado", 0), errors="coerce")
        if (mp or 0) >= MONTO_MENSUAL_FIJO * PAGO_UMBRAL:
            al_dia = True
            f_txt = str(r.get("fecha","" )).strip()
            try:
                f_dt = pd.to_datetime(f_txt, dayfirst=True, errors="coerce")
                if not pd.isna(f_dt):
                    ultima = date(f_dt.year, f_dt.month, f_dt.day)
            except:
                pass
    return (al_dia, ultima)

# ===============================
# CÓDIGOS (chips)
# ===============================

def sugerir_siguiente_folio(df: pd.DataFrame) -> int:
    if df is None or df.empty or "folio_pago" not in df.columns: return 1
    serie = pd.to_numeric(df["folio_pago"], errors="coerce").dropna()
    if serie.empty: return 1
    try: return int(serie.max()) + 1
    except: return 1


def siguiente_numero_registro(df_chips: pd.DataFrame) -> str:
    if df_chips is None or df_chips.empty or "numero_registro" not in df_chips.columns:
        return "numero 001"
    nums = []
    for v in df_chips["numero_registro"].astype(str):
        v = v.strip().lower()
        digits = ""
        for ch in reversed(v):
            if ch.isdigit(): digits = ch + digits
            else:
                if digits: break
        if digits:
            try: nums.append(int(digits))
            except: pass
    nxt = (max(nums)+1) if nums else 1
    ancho = 3 if nxt < 1000 else len(str(nxt))
    return f"numero {nxt:0{ancho}d}"


def codigo_por_calle_display(calle_display: str) -> str:
    if not calle_display: return ""
    base = norm(calle_display)
    if " y " in base: base = base.split(" y ")[0].strip()
    if base in CODIGO_CALLE: return CODIGO_CALLE[base]
    for k, v in CODIGO_CALLE.items():
        if k in base: return v
    return ""


def construir_codigo(calle_display: str, numero_registro: str) -> str:
    pref = codigo_por_calle_display(calle_display)
    digits = "".join(ch for ch in str(numero_registro) if ch.isdigit())
    return f"{pref}{digits}" if pref and digits else ""

# ===============================
# EXCEL I/O
# ===============================

def cargar_df_pagos(path: str, sheet_name: str) -> pd.DataFrame:
    if os.path.exists(path):
        try:
            df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl",
                                converters={"numero": _to_str_exact})
            df = df.rename(columns=lambda c: HEADERS_INTERNOS_POR_BONITO_PAGOS.get(c, c))
            for c in PAGOS_COLS:
                if c not in df.columns: df[c] = ""
            df = df[PAGOS_COLS].copy()
            df["numero"] = df["numero"].apply(_to_str_exact)
            for c in ["monto_mensual", "monto_pagado", "monto_efectivo", "monto_transferencia"]:
                df[c] = pd.to_numeric(df[c], errors="coerce")
            df["fecha"] = df["fecha"].apply(formatear_fecha_si_posible)
            df = migrar_calles_a_canon(df, "calle")
            return df.fillna("")
        except Exception as e:
            messagebox.showwarning("Info", f"No se pudo leer '{sheet_name}'. Se creará al guardar.\n\n{e}")
            return pd.DataFrame(columns=PAGOS_COLS)
    return pd.DataFrame(columns=PAGOS_COLS)


def guardar_df_pagos(df: pd.DataFrame, path: str, sheet_name: str):
    out = df.copy()
    out["numero"] = out["numero"].apply(_to_str_exact)
    out = out[PAGOS_COLS].rename(columns=HEADERS_BONITOS_PAGOS)
    mode = "a" if os.path.exists(path) else "w"
    if mode == "a":
        with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
            out.to_excel(w, sheet_name=sheet_name, index=False)
    else:
        with pd.ExcelWriter(path, engine="openpyxl", mode="w") as w:
            out.to_excel(w, sheet_name=sheet_name, index=False)


def cargar_df_chips(path: str) -> pd.DataFrame:
    if os.path.exists(path):
        try:
            df = pd.read_excel(path, sheet_name=HOJA_CHIPS, engine="openpyxl",
                                converters={"numero": _to_str_exact})
            df = df.rename(columns=lambda c: HEADERS_INTERNOS_POR_BONITO_CHIPS.get(c, c))
            for c in CHIPS_COLS:
                if c not in df.columns: df[c] = ""
            df = df[CHIPS_COLS].copy()
            df["fecha_registro"] = df["fecha_registro"].apply(formatear_fecha_si_posible)
            df["numero"] = df["numero"].apply(_to_str_exact)
            df["activo"] = df["activo"].apply(lambda v: "Activo" if str(v).strip().lower() in ("activo","si","sí","true","1") else "Desactivado")
            df = migrar_calles_a_canon(df, "calle")
            return df.fillna("")
        except Exception as e:
            messagebox.showwarning("Info", f"No se pudo leer '{HOJA_CHIPS}'. Se creará al guardar.\n\n{e}")
            return pd.DataFrame(columns=CHIPS_COLS)
    return pd.DataFrame(columns=CHIPS_COLS)


def guardar_df_chips(df: pd.DataFrame, path: str):
    out = df.copy()
    out["numero"] = out["numero"].apply(_to_str_exact)
    out = out[CHIPS_COLS].rename(columns=HEADERS_BONITOS_CHIPS)
    mode = "a" if os.path.exists(path) else "w"
    if mode == "a":
        with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
            out.to_excel(w, sheet_name=HOJA_CHIPS, index=False)
    else:
        with pd.ExcelWriter(path, engine="openpyxl", mode="w") as w:
            out.to_excel(w, sheet_name=HOJA_CHIPS, index=False)


def cargar_df_usuarios(path: str) -> pd.DataFrame:
    if os.path.exists(path):
        try:
            df = pd.read_excel(path, sheet_name=HOJA_USUARIOS, engine="openpyxl")
            df = df.rename(columns=lambda c: HEADERS_INTERNOS_POR_BONITO_USUARIOS.get(c, c))
            for c in USUARIOS_COLS:
                if c not in df.columns: df[c] = ""
            df = df[USUARIOS_COLS].copy()
            df["usuario"] = df["usuario"].astype(str).str.strip().str.lower()
            df["rol"] = df["rol"].astype(str).str.strip().str.title()
            df["activo"] = df["activo"].astype(str).str.strip()
            df["nombre_completo"] = df["nombre_completo"].astype(str).str.strip()
            return df.fillna("")
        except Exception:
            return pd.DataFrame(columns=USUARIOS_COLS)
    return pd.DataFrame(columns=USUARIOS_COLS)


def guardar_df_usuarios(df: pd.DataFrame, path: str):
    if not path:
        return
    out = df.copy()
    out = out[USUARIOS_COLS].rename(columns=HEADERS_BONITOS_USUARIOS)
    try:
        mode = "a" if os.path.exists(path) else "w"
        if mode == "a":
            with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
                out.to_excel(w, sheet_name=HOJA_USUARIOS, index=False)
        else:
            with pd.ExcelWriter(path, engine="openpyxl", mode="w") as w:
                out.to_excel(w, sheet_name=HOJA_USUARIOS, index=False)
    except (PermissionError, OSError):
        messagebox.showerror("Excel bloqueado", "No se pudo guardar Usuarios. Cierra el archivo Excel si está abierto.")


def cargar_df_seguimiento(path: str) -> pd.DataFrame:
    if os.path.exists(path):
        try:
            df = pd.read_excel(path, sheet_name=HOJA_SEGUIMIENTO, engine="openpyxl")
            for c in SEGUIMIENTO_COLS:
                if c not in df.columns: df[c] = ""
            return df[SEGUIMIENTO_COLS].copy()
        except Exception:
            return pd.DataFrame(columns=SEGUIMIENTO_COLS)
    return pd.DataFrame(columns=SEGUIMIENTO_COLS)


def guardar_df_seguimiento(df: pd.DataFrame, path: str):
    out = df.copy()[SEGUIMIENTO_COLS]
    try:
        mode = "a" if os.path.exists(path) else "w"
        if mode == "a":
            with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
                out.to_excel(w, sheet_name=HOJA_SEGUIMIENTO, index=False)
        else:
            with pd.ExcelWriter(path, engine="openpyxl", mode="w") as w:
                out.to_excel(w, sheet_name=HOJA_SEGUIMIENTO, index=False)
    except (PermissionError, OSError):
        messagebox.showerror("Excel bloqueado", "No se pudo guardar Seguimiento (Excel). Cierra el archivo si está abierto.")


def ensure_admin_user(path: str):
    df = cargar_df_usuarios(path)
    if df.empty:
        df = pd.DataFrame(columns=USUARIOS_COLS)
    if not ((df.get("usuario") == "admin").any()):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        admin_row = {
            "usuario": "admin",
            "nombre_completo": "Administrador",
            "password_hash": hash_password("151312"),
            "rol": "Admin",
            "activo": "Sí",
            "creado": now,
            "actualizado": now
        }
        df = pd.concat([df, pd.DataFrame([admin_row])], ignore_index=True)
        guardar_df_usuarios(df, path)

# ===============================
# MIGRACIÓN DE CALLES
# ===============================

def migrar_calles_a_canon(df: pd.DataFrame, columna="calle") -> pd.DataFrame:
    if df is None or df.empty or columna not in df.columns:
        return df
    def to_full_canon(v):
        disp = display_desde_completo(str(v))
        clave = norm(disp)
        if clave in NORMDISP2FULL:
            return NORMDISP2FULL[clave]
        return v
    df[columna] = df[columna].astype(str).apply(to_full_canon)
    return df

# ===============================
# DIÁLOGOS REUSABLES
# ===============================

class DetalleDialog(tk.Toplevel):
    def __init__(self, master, title: str, campos: List[Tuple[str, str]]):
        super().__init__(master)
        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()
        frm = ttk.Frame(self, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        r = 0
        for label, value in campos:
            ttk.Label(frm, text=f"{label}:", font=("Segoe UI", 9, "bold")).grid(row=r, column=0, sticky="w", padx=(0,8), pady=2)
            ttk.Label(frm, text=str(value)).grid(row=r, column=1, sticky="w", pady=2)
            r += 1
        ttk.Button(frm, text="Cerrar", command=self.destroy).grid(row=r, column=0, columnspan=2, pady=(10,0))
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.wait_visibility()
        self.update_idletasks()
        w = self.winfo_width() or self.winfo_reqwidth()
        h = self.winfo_height() or self.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        x, y = int((sw - w) / 2), int((sh - h) / 2)
        self.geometry(f"+{x}+{y}")
        self.focus()

# ===============================
# LOGIN
# ===============================

class LoginFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        root = ttk.Frame(self, padding=20)
        root.pack(fill="both", expand=True)
        center = ttk.Frame(root)
        center.pack(expand=True)

        ttk.Label(center, text="Iniciar sesión", font=("Segoe UI", 16, "bold")).grid(row=0, column=0, columnspan=2, pady=(0,16))
        ttk.Label(center, text="Usuario:").grid(row=1, column=0, sticky="e", pady=4, padx=(0,8))
        ttk.Label(center, text="Contraseña:").grid(row=2, column=0, sticky="e", pady=4, padx=(0,8))

        self.var_user = tk.StringVar()
        self.var_pass = tk.StringVar()
        ent_user = ttk.Entry(center, textvariable=self.var_user, width=32)
        ent_pass = ttk.Entry(center, textvariable=self.var_pass, width=32, show="•")
        ent_user.grid(row=1, column=1, sticky="w", pady=4)
        ent_pass.grid(row=2, column=1, sticky="w", pady=4)

        self.lbl_excel = ttk.Label(center, text="Excel maestro: (no seleccionado)", foreground="#555")
        self.lbl_excel.grid(row=3, column=0, columnspan=2, sticky="w", pady=(12,4))
        btns_excel = ttk.Frame(center)
        btns_excel.grid(row=4, column=0, columnspan=2, sticky="w")
        ttk.Button(btns_excel, text="Seleccionar Excel maestro…", command=self._select_excel).pack(side="left")

        btns = ttk.Frame(center)
        btns.grid(row=5, column=0, columnspan=2, pady=(16,0))
        ttk.Button(btns, text="Salir", command=self.controller.destroy).pack(side="left", padx=6)
        ttk.Button(btns, text="Entrar", command=self._login).pack(side="left", padx=6)

        self.bind_all("<Return>", lambda e: self._login())

        cfg = load_config()
        excel_path = cfg.get("excel_master_path", "")
        if excel_path and os.path.exists(excel_path):
            self.controller.master_path = excel_path
            self.lbl_excel.config(text=f"Excel maestro: {excel_path}")
            ensure_admin_user(self.controller.master_path)
            self.controller.strict_folio = bool(cfg.get("strict_folio", True))
            self.controller.auto_report_pagos = bool(cfg.get("auto_report_pagos", True))
            self.controller.audit_secure = bool(cfg.get("audit_secure", True))
            self.controller.audit_to_excel = bool(cfg.get("audit_to_excel", False))

    def _select_excel(self):
        path = filedialog.askopenfilename(title="Selecciona el Excel maestro", filetypes=[("Excel","*.xlsx")])
        if not path:
            return
        self.controller.master_path = path
        self.lbl_excel.config(text=f"Excel maestro: {path}")
        cfg = load_config();
        cfg["excel_master_path"] = path
        cfg.setdefault("strict_folio", True)
        cfg.setdefault("auto_report_pagos", True)
        cfg.setdefault("audit_secure", True)
        cfg.setdefault("audit_to_excel", False)
        save_config(cfg)
        self.controller.strict_folio = bool(cfg.get("strict_folio", True))
        self.controller.auto_report_pagos = bool(cfg.get("auto_report_pagos", True))
        self.controller.audit_secure = bool(cfg.get("audit_secure", True))
        self.controller.audit_to_excel = bool(cfg.get("audit_to_excel", False))
        ensure_admin_user(self.controller.master_path)

    def _login(self):
        user = (self.var_user.get() or "").strip().lower()
        pwd = (self.var_pass.get() or "")
        if not user or not pwd:
            messagebox.showwarning("Inicio de sesión", "Captura usuario y contraseña.")
            return
        if not self.controller.master_path or not os.path.exists(self.controller.master_path):
            messagebox.showwarning("Excel maestro", "Selecciona el archivo Excel maestro.")
            return
        if user == SUPERADMIN_USER and pwd == SUPERADMIN_PASS:
            ensure_admin_user(self.controller.master_path)
            self.controller.current_user = user
            self.controller.current_role = "Admin"
            self.controller.current_fullname = "Administrador"
            self.controller.log_event("Login", "iniciar_sesion", {"resultado": "ok", "modo": "superadmin"})
            self.controller.show_frame("MainMenuFrame")
            return
        dfu = cargar_df_usuarios(self.controller.master_path)
        if dfu.empty:
            ensure_admin_user(self.controller.master_path)
            dfu = cargar_df_usuarios(self.controller.master_path)
        dfu["_u"] = dfu["usuario"].astype(str).str.strip().str.lower()
        row = dfu.loc[(dfu["_u"] == user) & (dfu["activo"].astype(str).str.lower().isin(["si","sí","yes","true","1"]))]
        if row.empty:
            messagebox.showerror("Acceso denegado", "Usuario no encontrado o inactivo.")
            self.controller.log_event("Login", "iniciar_sesion", {"resultado": "usuario_invalido", "usuario": user})
            return
        row = row.iloc[0]
        if hash_password(pwd) != str(row["password_hash"]).strip():
            messagebox.showerror("Acceso denegado", "Contraseña incorrecta.")
            self.controller.log_event("Login", "iniciar_sesion", {"resultado": "password_incorrecto", "usuario": user})
            return
        self.controller.current_user = user
        self.controller.current_role = str(row["rol"]).strip().title()
        self.controller.current_fullname = str(row.get("nombre_completo", "")).strip() or user
        self.controller.log_event("Login", "iniciar_sesion", {"resultado": "ok"})
        self.controller.show_frame("MainMenuFrame")

# ===============================
# DIÁLOGOS DE CAPTURA
# ===============================

class RegistroPagoDialog(tk.Toplevel):
    def __init__(self, master, on_save, existente=None, folio_sugerido=None, calles_display=None):
        super().__init__(master)
        self.title("Registrar pago" if existente is None else "Editar registro")
        self.resizable(False, False)
        self.transient(master); self.grab_set()
        self.on_save = on_save
        self.existente = existente or {}
        calles_display = CALLES_COMPLETAS

        frm = ttk.Frame(self, padding=12); frm.grid(row=0, column=0, sticky="nsew")
        left = ttk.Frame(frm); left.grid(row=0, column=0, sticky="nw", padx=(0,10))
        right = ttk.Frame(frm); right.grid(row=0, column=1, sticky="ne")

        ttk.Label(left, text="Calle:").grid(row=0, column=0, sticky="w", pady=3)
        self.var_calle_disp = tk.StringVar()
        cb = ttk.Combobox(left, textvariable=self.var_calle_disp, values=calles_display, width=48, state="readonly")
        cb.grid(row=0, column=1, sticky="w", pady=3)
        if self.existente.get("calle"):
            self.var_calle_disp.set(str(self.existente["calle"]))
        else:
            self.var_calle_disp.set(calles_display[0] if calles_display else "")

        ttk.Label(left, text="Número (domicilio):").grid(row=1, column=0, sticky="w", pady=3)
        self.var_numero = tk.StringVar(value=_to_str_exact(self.existente.get("numero", "")))
        ttk.Entry(left, textvariable=self.var_numero, width=18).grid(row=1, column=1, sticky="w", pady=3)

        ttk.Label(left, text="Folio de pago:").grid(row=2, column=0, sticky="w", pady=3)
        valor_folio = str(self.existente.get("folio_pago", "")).strip() if self.existente else ""
        if not valor_folio and folio_sugerido is not None:
            valor_folio = str(folio_sugerido)
        self.var_folio = tk.StringVar(value=valor_folio)
        ttk.Entry(left, textvariable=self.var_folio, width=18).grid(row=2, column=1, sticky="w", pady=3)

        ttk.Label(left, text="Método de pago:").grid(row=3, column=0, sticky="w", pady=3)
        self.var_metodo = tk.StringVar(value=str(self.existente.get("metodo_pago", "")) or "Efectivo")
        self.cb_metodo = ttk.Combobox(left, textvariable=self.var_metodo, values=["Efectivo","Transferencia","Ambos"], state="readonly", width=16)
        self.cb_metodo.grid(row=3, column=1, sticky="w", pady=3)

        self.frame_montos = ttk.Frame(right)
        self.frame_montos.grid(row=0, column=0, columnspan=2, sticky="w")

        ttk.Label(right, text="Monto mensual (fijo):").grid(row=1, column=0, sticky="w", pady=3)
        self.var_monto_mensual = tk.StringVar(value=f"{MONTO_MENSUAL_FIJO:.2f}")
        ttk.Entry(right, textvariable=self.var_monto_mensual, width=14, state="readonly").grid(row=1, column=1, sticky="w", pady=3)

        ttk.Label(right, text="Fecha:").grid(row=2, column=0, sticky="w", pady=3)
        d0, m0, a0 = fecha_hoy_texto()
        if self.existente and str(self.existente.get("fecha", "")).strip():
            partes = str(self.existente["fecha"]).split()
            if len(partes) == 3:
                d0, m0, a0 = partes[0], partes[1], partes[2]
        f_fecha = ttk.Frame(right); f_fecha.grid(row=2, column=1, sticky="w", pady=3)
        self.var_dia = tk.StringVar(value=d0); self.var_mes = tk.StringVar(value=m0); self.var_anio = tk.StringVar(value=a0)
        ttk.Entry(f_fecha, textvariable=self.var_dia, width=4).grid(row=0, column=0, padx=(0,6))
        ttk.Combobox(f_fecha, textvariable=self.var_mes, values=MESES_ES, width=12, state="readonly").grid(row=0, column=1, padx=(0,6))
        ttk.Entry(f_fecha, textvariable=self.var_anio, width=6).grid(row=0, column=2)

        ttk.Label(right, text="Hora:").grid(row=3, column=0, sticky="w", pady=3)
        h0, min0 = hora_actual_hm()
        if self.existente and str(self.existente.get("hora", "")).strip():
            try:
                hh, mm = str(self.existente["hora"]).split(":")
                h0, min0 = f"{int(hh):02d}", f"{int(mm):02d}"
            except:
                pass
        f_hora = ttk.Frame(right); f_hora.grid(row=3, column=1, sticky="w", pady=3)
        self.var_hora = tk.StringVar(value=h0)
        self.var_minuto = tk.StringVar(value=min0)
        ttk.Combobox(f_hora, textvariable=self.var_hora, values=[f"{i:02d}" for i in range(24)], width=4, state="readonly").grid(row=0, column=0, padx=(0,6))
        ttk.Combobox(f_hora, textvariable=self.var_minuto, values=[f"{i:02d}" for i in range(60)], width=4, state="readonly").grid(row=0, column=1)

        ttk.Label(right, text="Monto pagado (total):").grid(row=4, column=0, sticky="w", pady=3)
        self.var_monto_total = tk.StringVar(value=str(self.existente.get("monto_pagado", "")))
        self.ent_total = ttk.Entry(right, textvariable=self.var_monto_total, width=14)
        self.ent_total.grid(row=4, column=1, sticky="w", pady=3)

        self.var_monto_efectivo = tk.StringVar(value=str(self.existente.get("monto_efectivo", "")))
        self.var_monto_transf = tk.StringVar(value=str(self.existente.get("monto_transferencia", "")))
        self.frm_ambos = ttk.Frame(self.frame_montos)
        ttk.Label(self.frm_ambos, text="Monto efectivo:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(self.frm_ambos, textvariable=self.var_monto_efectivo, width=14).grid(row=0, column=1, sticky="w", pady=3, padx=(6,0))
        ttk.Label(self.frm_ambos, text="Monto transferencia:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(self.frm_ambos, textvariable=self.var_monto_transf, width=14).grid(row=1, column=1, sticky="w", pady=3, padx=(6,0))

        def refresh_montos(*_):
            metodo = self.var_metodo.get().strip()
            if metodo == "Ambos":
                self.ent_total.configure(state="readonly")
                self.frm_ambos.grid(row=0, column=0, sticky="w", pady=(0,6))
                try:
                    me = float((self.var_monto_efectivo.get() or "0").replace(",", "."))
                except:
                    me = 0.0
                try:
                    mt = float((self.var_monto_transf.get() or "0").replace(",", "."))
                except:
                    mt = 0.0
                self.var_monto_total.set(f"{me+mt:.2f}")
            else:
                self.ent_total.configure(state="normal")
                self.frm_ambos.grid_remove()

        self.cb_metodo.bind("<<ComboboxSelected>>", refresh_montos)
        for v in (self.var_monto_efectivo, self.var_monto_transf):
            v.trace_add("write", lambda *_: refresh_montos())
        refresh_montos()

        f_btn = ttk.Frame(frm); f_btn.grid(row=1, column=0, columnspan=2, pady=(10,0))
        ttk.Button(f_btn, text="Cancelar", command=self.destroy).grid(row=0, column=0, padx=6)
        ttk.Button(f_btn, text="Guardar", command=self._on_guardar).grid(row=0, column=1, padx=6)

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.wait_visibility(); self.update_idletasks()
        w = self.winfo_width() or self.winfo_reqwidth(); h = self.winfo_height() or self.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        x, y = int((sw - w)/2), int((sh - h)/2)
        self.geometry(f"+{x}+{y}")
        self.focus()

    def _on_guardar(self):
        calle_full = self.var_calle_disp.get().strip()
        numero = _to_str_exact(self.var_numero.get())
        folio = self.var_folio.get().strip()
        metodo = self.var_metodo.get().strip()
        dia = self.var_dia.get().strip()
        mes = self.var_mes.get().strip().lower()
        anio = self.var_anio.get().strip()
        hh = self.var_hora.get().strip(); mm = self.var_minuto.get().strip()

        if not calle_full:
            messagebox.showwarning("Validación", "Selecciona la calle.", parent=self); return
        if not numero:
            messagebox.showwarning("Validación", "El número no puede estar vacío.", parent=self); return
        if not folio:
            messagebox.showwarning("Validación", "El folio no puede estar vacío.", parent=self); return

        monto_total_txt = (self.var_monto_total.get() or "0").replace(",", ".")
        me_txt = (self.var_monto_efectivo.get() or "0").replace(",", ".")
        mt_txt = (self.var_monto_transf.get() or "0").replace(",", ".")
        try:
            if metodo == "Ambos":
                me = float(me_txt); mt = float(mt_txt)
                if me < 0 or mt < 0: raise ValueError()
                monto_pagado = me + mt
            else:
                me = me_txt if metodo == "Efectivo" else "0"
                mt = mt_txt if metodo == "Transferencia" else "0"
                monto_pagado = float(monto_total_txt)
                me = float(str(me).replace(",", "."))
                mt = float(str(mt).replace(",", "."))
                if monto_pagado < 0 or me < 0 or mt < 0:
                    raise ValueError()
        except:
            messagebox.showwarning("Validación", "Montos inválidos.", parent=self); return

        if metodo not in ("Efectivo","Transferencia","Ambos"):
            messagebox.showwarning("Validación", "Selecciona método de pago válido.", parent=self); return
        if not (dia.isdigit() and 1 <= int(dia) <= 31):
            messagebox.showwarning("Validación", "Día inválido (01-31).", parent=self); return
        if mes not in MESES_POR_NOMBRE:
            messagebox.showwarning("Validación", f"Mes inválido. Usa: {', '.join(MESES_ES)}", parent=self); return
        if not (anio.isdigit() and len(anio)==4 and 1900 <= int(anio) <= 2100):
            messagebox.showwarning("Validación", "Año inválido (YYYY).", parent=self); return
        if not (hh.isdigit() and mm.isdigit() and 0 <= int(hh) <= 23 and 0 <= int(mm) <= 59):
            messagebox.showwarning("Validación", "Hora inválida (HH:MM 24h).", parent=self); return

        fecha_txt = construir_fecha_texto(f"{int(dia):02d}", mes, anio)
        hora_txt = f"{int(hh):02d}:{int(mm):02d}"

        data = {
            "calle": calle_full, "numero": numero, "folio_pago": folio,
            "monto_mensual": MONTO_MENSUAL_FIJO, "monto_pagado": float(f"{monto_pagado:.2f}"),
            "monto_efectivo": float(f"{me:.2f}"), "monto_transferencia": float(f"{mt:.2f}"),
            "metodo_pago": metodo, "fecha": fecha_txt, "hora": hora_txt
        }
        self.on_save(data)
        self.destroy()


class RegistroChipDialog(tk.Toplevel):
    def __init__(self, master, on_save, existente=None, numero_sugerido=None, calles_display=None):
        super().__init__(master)
        self.title("Registrar chip" if existente is None else "Editar registro de chip")
        self.resizable(False, False)
        self.transient(master); self.grab_set()
        self.on_save = on_save
        self.existente = existente or {}
        self._controller = master.controller
        calles_display = CALLES_COMPLETAS

        frm = ttk.Frame(self, padding=12); frm.grid(row=0, column=0, sticky="nsew")
        left = ttk.Frame(frm); left.grid(row=0, column=0, sticky="nw", padx=(0,10))
        right = ttk.Frame(frm); right.grid(row=0, column=1, sticky="ne")

        r = 0
        ttk.Label(left, text="Registrante:").grid(row=r, column=0, sticky="w", pady=3)
        registrante_init = str(self.existente.get("registrante","")) or getattr(self._controller, "current_fullname", "")
        self.var_registrante = tk.StringVar(value=registrante_init)
        ttk.Entry(left, textvariable=self.var_registrante, width=40).grid(row=r, column=1, sticky="w", pady=3); r += 1

        ttk.Label(left, text="Calle:").grid(row=r, column=0, sticky="w", pady=3)
        self.var_calle_disp = tk.StringVar()
        self.cb_calle = ttk.Combobox(left, textvariable=self.var_calle_disp, values=calles_display, width=48, state="readonly")
        self.cb_calle.grid(row=r, column=1, sticky="w", pady=3); r += 1
        if self.existente.get("calle"):
            self.var_calle_disp.set(str(self.existente["calle"]))
        else:
            self.var_calle_disp.set(calles_display[0] if calles_display else "")

        ttk.Label(left, text="Número (domicilio):").grid(row=r, column=0, sticky="w", pady=3)
        self.var_numero = tk.StringVar(value=_to_str_exact(self.existente.get("numero","")))
        ttk.Entry(left, textvariable=self.var_numero, width=18).grid(row=r, column=1, sticky="w", pady=3); r += 1

        ttk.Label(left, text="Teléfono:").grid(row=r, column=0, sticky="w", pady=3)
        self.var_telefono = tk.StringVar(value=str(self.existente.get("telefono","")))
        ttk.Entry(left, textvariable=self.var_telefono, width=16).grid(row=r, column=1, sticky="w", pady=3); r += 1

        ttk.Label(left, text="Fecha de registro:").grid(row=r, column=0, sticky="w", pady=3)
        f_fecha = ttk.Frame(left); f_fecha.grid(row=r, column=1, sticky="w", pady=3); r += 1
        d0, m0, a0 = fecha_hoy_texto()
        if self.existente and str(self.existente.get("fecha_registro","" )).strip():
            partes = str(self.existente["fecha_registro"]).split()
            if len(partes)==3: d0, m0, a0 = partes[0], partes[1], partes[2]
        self.var_dia = tk.StringVar(value=d0); self.var_mes = tk.StringVar(value=m0); self.var_anio = tk.StringVar(value=a0)
        ttk.Entry(f_fecha, textvariable=self.var_dia, width=4).grid(row=0, column=0, padx=(0,6))
        ttk.Combobox(f_fecha, textvariable=self.var_mes, values=MESES_ES, width=12, state="readonly").grid(row=0, column=1, padx=(0,6))
        ttk.Entry(f_fecha, textvariable=self.var_anio, width=6).grid(row=0, column=2)

        ttk.Label(left, text="Chip:").grid(row=r, column=0, sticky="w", pady=3)
        self.var_chip = tk.StringVar(value=str(self.existente.get("chip","")))
        ttk.Entry(left, textvariable=self.var_chip, width=20).grid(row=r, column=1, sticky="w", pady=3); r += 1

        rr = 0
        ttk.Label(right, text="Marca:").grid(row=rr, column=0, sticky="w", pady=3)
        self.var_marca = tk.StringVar(value=str(self.existente.get("marca","")))
        ttk.Entry(right, textvariable=self.var_marca, width=20).grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        ttk.Label(right, text="Modelo:").grid(row=rr, column=0, sticky="w", pady=3)
        self.var_modelo = tk.StringVar(value=str(self.existente.get("modelo","")))
        ttk.Entry(right, textvariable=self.var_modelo, width=20).grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        ttk.Label(right, text="Placas:").grid(row=rr, column=0, sticky="w", pady=3)
        self.var_placas = tk.StringVar(value=str(self.existente.get("placas","")))
        ttk.Entry(right, textvariable=self.var_placas, width=20).grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        ttk.Label(right, text="Color:").grid(row=rr, column=0, sticky="w", pady=3)
        self.var_color = tk.StringVar(value=str(self.existente.get("color","")))
        ttk.Entry(right, textvariable=self.var_color, width=20).grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        ttk.Label(right, text="Vialidad:").grid(row=rr, column=0, sticky="w", pady=3)
        self.var_vialidad = tk.StringVar(value=str(self.existente.get("vialidad","")) or VIALIDAD_DEFAULT)
        ttk.Entry(right, textvariable=self.var_vialidad, width=40).grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        ttk.Label(right, text="Número de registro:").grid(row=rr, column=0, sticky="w", pady=3)
        nro_val = str(self.existente.get("numero_registro","" )).strip()
        if not nro_val and numero_sugerido:
            nro_val = numero_sugerido
        self.var_numero_reg = tk.StringVar(value=nro_val)
        ttk.Entry(right, textvariable=self.var_numero_reg, width=16, state="readonly").grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        ttk.Label(right, text="Código:").grid(row=rr, column=0, sticky="w", pady=3)
        codigo_ini = construir_codigo(display_desde_completo(self.var_calle_disp.get()), self.var_numero_reg.get())
        self.var_codigo = tk.StringVar(value=str(self.existente.get("codigo","")) or codigo_ini)
        self.ent_codigo = ttk.Entry(right, textvariable=self.var_codigo, width=16, state="readonly")
        self.ent_codigo.grid(row=rr, column=1, sticky="w", pady=3); rr += 1

        def _update_codigo(_e=None):
            display = display_desde_completo(self.var_calle_disp.get())
            self.var_codigo.set(construir_codigo(display, self.var_numero_reg.get()))
        self.cb_calle.bind("<<ComboboxSelected>>", _update_codigo)

        f_btn = ttk.Frame(frm); f_btn.grid(row=1, column=0, columnspan=2, pady=(10,0))
        ttk.Button(f_btn, text="Cancelar", command=self.destroy).grid(row=0, column=0, padx=6)
        ttk.Button(f_btn, text="Guardar", command=self._on_guardar).grid(row=0, column=1, padx=6)

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.wait_visibility(); self.update_idletasks()
        w = self.winfo_width() or self.winfo_reqwidth(); h = self.winfo_height() or self.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        x, y = int((sw - w)/2), int((sh - h)/2)
        self.geometry(f"+{x}+{y}")
        self.focus()

    def _on_guardar(self):
        registrante = self.var_registrante.get().strip()
        calle_full = self.var_calle_disp.get().strip()
        display = display_desde_completo(calle_full)
        numero = _to_str_exact(self.var_numero.get())
        telefono = self.var_telefono.get().strip()
        chip = self.var_chip.get().strip()
        marca = self.var_marca.get().strip()
        modelo = self.var_modelo.get().strip()
        placas = self.var_placas.get().strip()
        color = self.var_color.get().strip()
        vialidad = self.var_vialidad.get().strip()
        nro = self.var_numero_reg.get().strip()

        if not registrante or not calle_full or not numero or not telefono or not chip or not vialidad or not nro:
            messagebox.showwarning("Validación", "Completa todos los campos obligatorios.", parent=self); return
        try:
            d = int(self.var_dia.get())
            m = self.var_mes.get().strip().lower()
            a = int(self.var_anio.get())
            if not (1 <= d <= 31): raise ValueError()
            if m not in MESES_POR_NOMBRE: raise ValueError()
            if not (1900 <= a <= 2100): raise ValueError()
            fecha_txt = construir_fecha_texto(f"{d:02d}", m, f"{a}")
        except:
            messagebox.showwarning("Validación", "Fecha de registro inválida.", parent=self); return

        codigo = construir_codigo(display, nro)
        if self.existente:
            valor_activo = self.existente.get("activo", "Desactivado")
        else:
            df_pagos = getattr(self._controller, "df_pagos", pd.DataFrame())
            al_dia, _ = pago_al_dia_para(calle_full, numero, df_pagos)
            valor_activo = "Activo" if (al_dia or date.today().day <= 10) else "Desactivado"

        data = {
            "numero_registro": nro, "codigo": codigo, "registrante": registrante,
            "calle": calle_full, "numero": numero, "telefono": telefono,
            "fecha_registro": fecha_txt, "chip": chip, "marca": marca,
            "modelo": modelo, "placas": placas, "color": color, "vialidad": vialidad,
            "activo": valor_activo
        }
        self.on_save(data)
        self.destroy()

# ===============================
# ADMIN USUARIOS (solo Admin)
# ===============================

class UsuariosFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent); self.controller = controller
        top = ttk.Frame(self, padding=8); top.pack(side="top", fill="x")
        ttk.Button(top, text="Agregar usuario", command=self._add_user).pack(side="left", padx=4)
        ttk.Button(top, text="Resetear contraseña", command=self._reset_pass).pack(side="left", padx=4)
        ttk.Button(top, text="Activar", command=lambda: self._set_activo(True)).pack(side="left", padx=4)
        ttk.Button(top, text="Desactivar", command=lambda: self._set_activo(False)).pack(side="left", padx=4)
        ttk.Button(top, text="Guardar", command=self._guardar).pack(side="left", padx=4)
        ttk.Button(top, text="Recargar", command=self._recargar).pack(side="left", padx=4)
        ttk.Button(top, text="Menú", command=lambda: controller.show_frame("MainMenuFrame")).pack(side="right", padx=4)

        table = ttk.Frame(self, padding=8); table.pack(side="top", fill="both", expand=True)
        xscroll = ttk.Scrollbar(table, orient="horizontal")
        yscroll = ttk.Scrollbar(table, orient="vertical")
        self.cols = ["usuario","nombre_completo","rol","activo","creado","actualizado"]
        headers = {"usuario":"Usuario","nombre_completo":"Nombre completo","rol":"Rol","activo":"Activo","creado":"Creado","actualizado":"Actualizado"}
        self.tree = ttk.Treeview(table, columns=self.cols, show="headings",
                                 xscrollcommand=xscroll.set, yscrollcommand=yscroll.set, selectmode="browse")
        widths = {"usuario":160,"nombre_completo":220,"rol":120,"activo":80,"creado":160,"actualizado":160}
        for c in self.cols:
            self.tree.heading(c, text=headers[c])
            self.tree.column(c, width=widths.get(c, 120), anchor="w", stretch=True)
        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.config(command=self.tree.yview); yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.config(command=self.tree.xview); xscroll.grid(row=1, column=0, sticky="ew")
        table.rowconfigure(0, weight=1); table.columnconfigure(0, weight=1)

        self.status = ttk.Label(self, text="Listo.", anchor="w", padding=(8,4))
        self.status.pack(side="bottom", fill="x")
        self._recargar()

    def on_show(self):
        if self.controller.current_role != "Admin":
            messagebox.showerror("Permisos", "Solo Admin puede administrar usuarios.")
            self.controller.show_frame("MainMenuFrame")
        else:
            self.controller.log_event("Usuarios", "ver_vista", {"vista": "Usuarios"})

    def _recargar(self):
        self.df_usuarios = cargar_df_usuarios(self.controller.master_path)
        self._refrescar()

    def _refrescar(self):
        for it in self.tree.get_children():
            self.tree.delete(it)
        if self.df_usuarios is None or self.df_usuarios.empty:
            return
        for _, r in self.df_usuarios.iterrows():
            vals = [r.get(c,"") for c in self.cols]
            self.tree.insert("", "end", values=vals)

    def _sel(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Selección", "Selecciona un usuario.")
            return None
        return sel[0]

    def _add_user(self):
        if self.controller.current_role != "Admin": return
        dlg = tk.Toplevel(self); dlg.title("Nuevo usuario"); dlg.resizable(False,False); dlg.transient(self); dlg.grab_set()
        f = ttk.Frame(dlg, padding=10); f.grid(row=0, column=0)
        ttk.Label(f, text="Nombre completo:").grid(row=0, column=0, sticky="e")
        ttk.Label(f, text="Usuario:").grid(row=1, column=0, sticky="e")
        ttk.Label(f, text="Contraseña:").grid(row=2, column=0, sticky="e")
        ttk.Label(f, text="Rol:").grid(row=3, column=0, sticky="e")
        v_n = tk.StringVar(); v_u = tk.StringVar(); v_p = tk.StringVar(); v_r = tk.StringVar(value="Editor")
        ttk.Entry(f, textvariable=v_n, width=32).grid(row=0, column=1, pady=3)
        ttk.Entry(f, textvariable=v_u, width=32).grid(row=1, column=1, pady=3)
        ttk.Entry(f, textvariable=v_p, width=32, show="•").grid(row=2, column=1, pady=3)
        ttk.Combobox(f, textvariable=v_r, values=list(ROLES_PERMITIDOS), state="readonly", width=18).grid(row=3, column=1, pady=3)

        def ok():
            n = (v_n.get() or "").strip()
            u = (v_u.get() or "").strip().lower()
            p = (v_p.get() or "")
            r = (v_r.get() or "").strip().title()
            if not n or not u or not p or r not in ROLES_PERMITIDOS:
                messagebox.showwarning("Validación", "Completa nombre, usuario, contraseña y rol válido."); return
            if u == "admin":
                messagebox.showwarning("Validación", "Ya existe 'admin'. Usa otro usuario."); return
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            row = {
                "usuario": u, "nombre_completo": n, "password_hash": hash_password(p),
                "rol": r, "activo": "Sí", "creado": now, "actualizado": now
            }
            if self.df_usuarios is None or self.df_usuarios.empty:
                self.df_usuarios = pd.DataFrame(columns=USUARIOS_COLS)
            if (self.df_usuarios["usuario"].astype(str).str.lower() == u).any():
                messagebox.showwarning("Duplicado", "Ese usuario ya existe."); return
            self.df_usuarios = pd.concat([self.df_usuarios, pd.DataFrame([row])], ignore_index=True)
            self._refrescar(); dlg.destroy()
            # Autoguardado
            guardar_df_usuarios(self.df_usuarios, self.controller.master_path)
            self.status.configure(text="Usuario agregado y guardado.")
            self.controller.log_event("Usuarios", "crear", {"usuario": u, "nombre": n, "rol": r})

        ttk.Button(f, text="Cancelar", command=dlg.destroy).grid(row=4, column=0, pady=(8,0), padx=6)
        ttk.Button(f, text="Agregar", command=ok).grid(row=4, column=1, pady=(8,0))

        dlg.wait_visibility(); dlg.update_idletasks()
        w = dlg.winfo_width() or dlg.winfo_reqwidth(); h = dlg.winfo_height() or dlg.winfo_reqheight()
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        x, y = int((sw - w)/2), int((sh - h)/2)
        dlg.geometry(f"+{x}+{y}")

    def _reset_pass(self):
        it = self._sel()
        if not it: return
        u = self.tree.set(it, "usuario")
        if u == "admin":
            if not messagebox.askyesno("Confirmar", "¿Resetear la contraseña de admin?", parent=self): return
        dlg = tk.Toplevel(self); dlg.title(f"Resetear contraseña: {u}"); dlg.resizable(False,False); dlg.transient(self); dlg.grab_set()
        f = ttk.Frame(dlg, padding=10); f.grid(row=0, column=0)
        ttk.Label(f, text="Nueva contraseña:").grid(row=0, column=0, sticky="e")
        v_p = tk.StringVar(); ttk.Entry(f, textvariable=v_p, width=28, show="•").grid(row=0, column=1, pady=3)

        def ok():
            p = v_p.get()
            if not p:
                messagebox.showwarning("Validación","Captura una contraseña."); return
            mask = (self.df_usuarios["usuario"].astype(str).str.lower() == u.lower())
            if mask.any():
                self.df_usuarios.loc[mask, "password_hash"] = hash_password(p)
                self.df_usuarios.loc[mask, "actualizado"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                self._refrescar(); dlg.destroy()
                # Autoguardado
                guardar_df_usuarios(self.df_usuarios, self.controller.master_path)
                self.status.configure(text="Contraseña actualizada y guardada.")
                self.controller.log_event("Usuarios", "reset_password", {"usuario": u})

        ttk.Button(f, text="Cancelar", command=dlg.destroy).grid(row=1, column=0, pady=(8,0), padx=6)
        ttk.Button(f, text="Guardar", command=ok).grid(row=1, column=1, pady=(8,0))
        dlg.wait_visibility(); dlg.update_idletasks()
        w = dlg.winfo_width() or dlg.winfo_reqwidth(); h = dlg.winfo_height() or dlg.winfo_reqheight()
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        x, y = int((sw - w)/2), int((sh - h)/2)
        dlg.geometry(f"+{x}+{y}")

    def _set_activo(self, activar=True):
        it = self._sel();
        if not it: return
        u = self.tree.set(it, "usuario")
        mask = (self.df_usuarios["usuario"].astype(str).str.lower() == u.lower())
        self.df_usuarios.loc[mask, "activo"] = "Sí" if activar else "No"
        self.df_usuarios.loc[mask, "actualizado"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._refrescar()
        # Autoguardado
        guardar_df_usuarios(self.df_usuarios, self.controller.master_path)
        self.status.configure(text=("Usuario activado" if activar else "Usuario desactivado") + " y guardado.")
        self.controller.log_event("Usuarios", "activar" if activar else "desactivar", {"usuario": u})

    def _guardar(self):
        guardar_df_usuarios(self.df_usuarios, self.controller.master_path)
        self.status.configure(text="Usuarios guardados.")
        self.controller.log_event("Usuarios", "guardar", {"registros": len(self.df_usuarios)})

# ===============================
# PANTALLAS PRINCIPALES
# ===============================

class MainMenuFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent); self.controller = controller
        root = ttk.Frame(self, padding=20); root.pack(fill="both", expand=True)
        center = ttk.Frame(root); center.pack(expand=True)
        self.lbl_welcome = ttk.Label(center, text="", font=("Segoe UI", 12))
        self.lbl_welcome.pack(pady=(0,10))

        ttk.Label(center, text="Menú principal", font=("Segoe UI", 16, "bold")).pack(pady=(0, 16))
        self.btn_pagos = ttk.Button(center, text="Registrar Pagos", width=28, command=lambda: controller.show_frame("PagosFrame"))
        self.btn_chips = ttk.Button(center, text="Consulta de Chips", width=28, command=lambda: controller.show_frame("ChipsFrame"))
        self.btn_chips_act = ttk.Button(center, text="Chips Activos", width=28, command=lambda: controller.show_frame("ChipsActivosFrame"))
        self.btn_admin_users = ttk.Button(center, text="Administrar Usuarios (Admin)", width=28, command=lambda: controller.show_frame("UsuariosFrame"))
        self.btn_seguimiento = ttk.Button(center, text="Seguimiento de usuarios (Admin)", width=28, command=lambda: controller.show_frame("SeguimientoFrame"))
        self.btn_opciones = ttk.Button(center, text="Opciones", width=28, command=self._open_settings)

        self.btn_pagos.pack(pady=6)
        self.btn_chips.pack(pady=6)
        self.btn_chips_act.pack(pady=6)
        self.btn_opciones.pack(pady=(16,6))
        ttk.Button(center, text="Cambiar Excel…", width=28, command=self._cambiar_excel).pack(pady=(0,6))
        ttk.Button(center, text="Salir", width=28, command=controller.destroy).pack(pady=(4, 0))
        self._admin_packed = False

    def on_show(self):
        rol = self.controller.current_role or "?"
        usr = self.controller.current_user or "?"
        name = self.controller.current_fullname or usr
        self.lbl_welcome.config(text=f"Bienvenido: {name}  •  Usuario: {usr}  •  Rol: {rol}")
        if rol == "Admin":
            if not self._admin_packed:
                self.btn_admin_users.pack(pady=6)
                self.btn_seguimiento.pack(pady=6)
                self._admin_packed = True
        else:
            if self._admin_packed:
                self.btn_admin_users.pack_forget()
                self.btn_seguimiento.pack_forget()
                self._admin_packed = False
        self.controller.log_event("Menu", "ver_vista", {"vista": "Menu principal"})

    def _cambiar_excel(self):
        path = filedialog.askopenfilename(title="Selecciona el Excel maestro", filetypes=[("Excel","*.xlsx")])
        if not path:
            return
        self.controller.master_path = path
        cfg = load_config();
        cfg["excel_master_path"] = path
        cfg["strict_folio"] = bool(self.controller.strict_folio)
        cfg["auto_report_pagos"] = bool(self.controller.auto_report_pagos)
        cfg["audit_secure"] = bool(self.controller.audit_secure)
        cfg["audit_to_excel"] = bool(self.controller.audit_to_excel)
        save_config(cfg)
        ensure_admin_user(self.controller.master_path)
        messagebox.showinfo("Excel maestro", f"Se cambió la base de datos a:\n{path}")
        self.controller.log_event("Sistema", "cambiar_excel", {"path": path})

    def _open_settings(self):
        dlg = tk.Toplevel(self); dlg.title("Opciones"); dlg.resizable(False, False); dlg.transient(self); dlg.grab_set()
        f = ttk.Frame(dlg, padding=12); f.grid(row=0, column=0)
        var_strict = tk.BooleanVar(value=bool(self.controller.strict_folio))
        var_auto = tk.BooleanVar(value=bool(self.controller.auto_report_pagos))
        var_audit_secure = tk.BooleanVar(value=bool(self.controller.audit_secure))
        var_audit_excel = tk.BooleanVar(value=bool(self.controller.audit_to_excel))
        ttk.Checkbutton(f, text="Validación estricta de folio (bloquear duplicados)", variable=var_strict).grid(row=0, column=0, sticky="w", pady=4)
        ttk.Checkbutton(f, text="Generar reporte mensual automático al guardar pagos", variable=var_auto).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Checkbutton(f, text="Usar auditoría segura (fuera de Excel, carpeta oculta)", variable=var_audit_secure).grid(row=2, column=0, sticky="w", pady=4)
        ttk.Checkbutton(f, text="(Opcional) También guardar seguimiento en Excel", variable=var_audit_excel).grid(row=3, column=0, sticky="w", pady=4)

        def save_opts():
            self.controller.strict_folio = bool(var_strict.get())
            self.controller.auto_report_pagos = bool(var_auto.get())
            self.controller.audit_secure = bool(var_audit_secure.get())
            self.controller.audit_to_excel = bool(var_audit_excel.get())
            cfg = load_config()
            cfg["strict_folio"] = self.controller.strict_folio
            cfg["auto_report_pagos"] = self.controller.auto_report_pagos
            cfg["audit_secure"] = self.controller.audit_secure
            cfg["audit_to_excel"] = self.controller.audit_to_excel
            save_config(cfg)
            self.controller.log_event("Sistema", "actualizar_opciones", cfg)
            dlg.destroy()

        ttk.Button(f, text="Cancelar", command=dlg.destroy).grid(row=4, column=0, sticky="w", pady=(12,0))
        ttk.Button(f, text="Guardar", command=save_opts).grid(row=4, column=0, sticky="e", pady=(12,0))
        dlg.wait_visibility(); dlg.update_idletasks()
        w = dlg.winfo_width() or dlg.winfo_reqwidth(); h = dlg.winfo_height() or dlg.winfo_reqheight()
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        x, y = int((sw - w)/2), int((sh - h)/2)
        dlg.geometry(f"+{x}+{y}")


class PagosFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent); self.controller = controller
        top = ttk.Frame(self, padding=8); top.pack(side="top", fill="x")
        self.lbl_path = ttk.Label(top, text="Archivo: (no seleccionado)", anchor="w")
        self.lbl_path.pack(side="left", fill="x", expand=True)
        self.lbl_periodo = ttk.Label(top, text="", anchor="e"); self.lbl_periodo.pack(side="right")
        ttk.Button(top, text="Cambiar archivo...", command=self._cambiar_archivo).pack(side="right", padx=(6,0))
        ttk.Button(top, text="Menú", command=lambda: controller.show_frame("MainMenuFrame")).pack(side="right", padx=(6,0))

        actions = ttk.Frame(self, padding=(8, 0, 8, 8)); actions.pack(side="top", fill="x")
        self.btn_reg = ttk.Button(actions, text="Registrar pago", command=self._registrar)
        self.btn_edit = ttk.Button(actions, text="Editar seleccionado", command=self._editar_sel)
        self.btn_del = ttk.Button(actions, text="Eliminar seleccionado", command=self._eliminar_sel)
        self.btn_save = ttk.Button(actions, text="Guardar ahora", command=self._guardar)
        self.btn_reload = ttk.Button(actions, text="Recargar", command=self._recargar)
        self.btn_report = ttk.Button(actions, text="Generar reporte mensual", command=self._generar_reporte_manual)
        for b in (self.btn_reg, self.btn_edit, self.btn_del, self.btn_save, self.btn_reload, self.btn_report):
            b.pack(side="left", padx=4)

        table = ttk.Frame(self, padding=8); table.pack(side="top", fill="both", expand=True)
        xscroll = ttk.Scrollbar(table, orient="horizontal")
        yscroll = ttk.Scrollbar(table, orient="vertical")
        self.tree = ttk.Treeview(table, columns=PAGOS_COLS, show="headings",
                                 xscrollcommand=xscroll.set, yscrollcommand=yscroll.set, selectmode="browse")
        widths = {
            "calle":260, "numero":140, "folio_pago":120, "monto_mensual":130, "monto_pagado":150,
            "monto_efectivo":150, "monto_transferencia":170, "metodo_pago":140, "fecha":140, "hora":90
        }
        for c in PAGOS_COLS:
            self.tree.heading(c, text=HEADERS_BONITOS_PAGOS[c])
            self.tree.column(c, width=widths.get(c, 120), anchor="w", stretch=True)
        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.config(command=self.tree.yview); yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.config(command=self.tree.xview); xscroll.grid(row=1, column=0, sticky="ew")
        table.rowconfigure(0, weight=1); table.columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self._abrir_detalle)

        self.status = ttk.Label(self, text="Listo.", anchor="w", padding=(8,4))
        self.status.pack(side="bottom", fill="x")

    def _permitido(self, accion: str) -> bool:
        role = self.controller.current_role or "Lector"
        return bool(PERMISOS.get(role, {}).get(accion, False))

    def on_show(self):
        rol = self.controller.current_role
        editable = (rol in ("Admin","Editor"))
        # Habilitar según permisos finos
        if self._permitido("registrar"): self.btn_reg.state(["!disabled"]) 
        else: self.btn_reg.state(["disabled"]) 
        if self._permitido("editar"): self.btn_edit.state(["!disabled"]) 
        else: self.btn_edit.state(["disabled"]) 
        if self._permitido("eliminar"): self.btn_del.state(["!disabled"]) 
        else: self.btn_del.state(["disabled"]) 
        self.btn_save.state(["!disabled"] if editable else ["disabled"]) 
        self.btn_reload.state(["!disabled"]) 
        self.btn_report.state(["!disabled"]) 

        if not self.controller.master_path or not os.path.exists(self.controller.master_path):
            self._cambiar_archivo()
        if not self.controller.master_path: return
        info = _periodo_actual_info()
        self.controller.pagos_sheet = info["sheet"]
        df_ch = cargar_df_chips(self.controller.master_path)
        _crear_hoja_periodo_si_falta(self.controller.master_path, self.controller.pagos_sheet, df_ch)
        self._recargar()
        self.controller.log_event("Pagos", "ver_vista", {"vista": "Pagos", "hoja": self.controller.pagos_sheet})

    def _cambiar_archivo(self):
        path = filedialog.askopenfilename(title="Selecciona el Excel maestro", filetypes=[("Excel","*.xlsx")])
        if path:
            self.controller.master_path = path
            cfg = load_config(); cfg["excel_master_path"] = path; save_config(cfg)
            ensure_admin_user(self.controller.master_path)
            self.controller.log_event("Sistema", "cambiar_excel", {"path": path})

    def _validar_folio_duplicado(self, folio: str, domicilio: Tuple[str,str], existente: Optional[Tuple[str,str]]=None) -> bool:
        """True si es válido; False si debe bloquearse"""
        folio = (folio or "").strip()
        if not folio:
            return True
        df = self.controller.df_pagos.copy()
        if df is None or df.empty:
            return True
        mask = df["folio_pago"].astype(str).str.strip() == folio
        if existente:
            # permitir el mismo registro al editar
            mask &= ~((df["calle"].astype(str)==existente[0]) & (df["numero"].astype(str)==existente[1]))
        dup = df.loc[mask]
        if dup.empty:
            return True
        # Hay duplicados
        if self.controller.strict_folio:
            messagebox.showerror("Folio duplicado", f"El folio '{folio}' ya existe en el periodo. Opción estricta activa.")
            return False
        else:
            return messagebox.askyesno("Folio duplicado", f"El folio '{folio}' ya existe. ¿Deseas continuar de todos modos?")

    def _registrar(self):
        if not self._permitido("registrar"):
            messagebox.showerror("Permisos", "Tu rol no permite registrar pagos."); return
        folio_sugerido = sugerir_siguiente_folio(self.controller.df_pagos)

        def on_save(data):
            if not self._validar_folio_duplicado(data.get("folio_pago",""), (data["calle"], str(data["numero"]))):
                return
            data["numero"] = _to_str_exact(data["numero"])
            df = self.controller.df_pagos.copy()
            mask = (df["calle"].astype(str) == data["calle"]) & (df["numero"].astype(str) == data["numero"])
            if mask.any():
                for k, v in data.items():
                    df.loc[mask, k] = v
            else:
                df = pd.concat([df, pd.DataFrame([data])], ignore_index=True)
            self.controller.df_pagos = df
            self._refrescar_tabla()
            self._guardar(silent=True)
            self.controller.log_event("Pagos", "registrar", {"calle": data["calle"], "numero": data["numero"], "folio": data["folio_pago"],
                                                               "metodo": data["metodo_pago"], "monto": data["monto_pagado"],
                                                               "fecha": data["fecha"], "hora": data["hora"]})
            self.controller.sync_chip_for(data["calle"], data["numero"]) 

        RegistroPagoDialog(self, on_save=on_save, folio_sugerido=folio_sugerido, calles_display=CALLES_COMPLETAS)

    def _editar_sel(self):
        if not self._permitido("editar"):
            messagebox.showerror("Permisos", "Tu rol no permite editar pagos."); return
        item = self._sel_item()
        if not item: return
        existente = {c: self.tree.set(item, c) for c in PAGOS_COLS}

        def on_save(data):
            if not self._validar_folio_duplicado(data.get("folio_pago",""), (data["calle"], str(data["numero"])), existente=(existente["calle"], _to_str_exact(existente["numero"]))):
                return
            data["numero"] = _to_str_exact(data["numero"])
            df = self.controller.df_pagos.copy()
            mask = (df["calle"].astype(str) == existente["calle"]) & (df["numero"].astype(str) == _to_str_exact(existente["numero"]))
            if mask.any():
                for k, v in data.items():
                    df.loc[mask, k] = v
            self.controller.df_pagos = df
            self._refrescar_tabla()
            self._guardar(silent=True)
            self.controller.log_event("Pagos", "editar", {"calle": data["calle"], "numero": data["numero"], "folio": data["folio_pago"]})
            self.controller.sync_chip_for(data["calle"], data["numero"]) 

        RegistroPagoDialog(self, on_save=on_save, existente=existente, calles_display=CALLES_COMPLETAS)

    def _eliminar_sel(self):
        if not self._permitido("eliminar"):
            messagebox.showerror("Permisos", "Tu rol no permite eliminar pagos."); return
        item = self._sel_item()
        if not item: return
        calle = self.tree.set(item, "calle")
        numero = _to_str_exact(self.tree.set(item, "numero"))
        if messagebox.askyesno("Confirmar", f"¿Eliminar el registro de {calle} #{numero} del periodo?"):
            mask = (self.controller.df_pagos["calle"].astype(str) == calle) & (self.controller.df_pagos["numero"].astype(str) == numero)
            self.controller.df_pagos = self.controller.df_pagos.loc[~mask].reset_index(drop=True)
            self._refrescar_tabla()
            self._guardar(silent=True)
            self.controller.log_event("Pagos", "eliminar", {"calle": calle, "numero": numero})
            self.controller.sync_chip_for(calle, numero)

    def _guardar(self, silent=False):
        try:
            out = self.controller.df_pagos.copy()
            for c in PAGOS_COLS:
                if c not in out.columns: out[c] = ""
            out["numero"] = out["numero"].apply(_to_str_exact)
            out["monto_mensual"] = MONTO_MENSUAL_FIJO
            for c in ["monto_mensual","monto_pagado","monto_efectivo","monto_transferencia"]:
                out[c] = pd.to_numeric(out[c], errors="coerce")
            out["fecha"] = out["fecha"].apply(formatear_fecha_si_posible)
            out = migrar_calles_a_canon(out, "calle")
            out["monto_pagado"] = (out["monto_efectivo"].fillna(0).astype(float) + out["monto_transferencia"].fillna(0).astype(float))\
                                    .where(out["metodo_pago"].astype(str).str.lower()=="ambos", out["monto_pagado"])
            guardar_df_pagos(out, self.controller.master_path, self.controller.pagos_sheet)
            self.lbl_path.config(text=f"Archivo: {self.controller.master_path}")
            info = _periodo_actual_info()
            self.lbl_periodo.config(text=f"Periodo: {info['inicio'].strftime('%d-%b-%Y')} → {info['fin'].strftime('%d-%b-%Y')}  •  Hoja: {self.controller.pagos_sheet}")
            self.controller.sync_all_chips()
            if not silent:
                messagebox.showinfo("Guardado", f"Pagos guardados y chips sincronizados.\nHoja: {self.controller.pagos_sheet}")
            self._set_status("Pagos guardados y chips sincronizados.")
            self.controller.log_event("Pagos", "guardar", {"registros": len(out)})
            if self.controller.auto_report_pagos:
                try:
                    pdf_path, xlsx_path = self.controller.generar_reporte_pagos_actual(out)
                    self.controller.log_event("Reportes", "generar_auto", {"pdf": pdf_path, "xlsx": xlsx_path})
                except Exception as e:
                    messagebox.showwarning("Reporte", f"No se pudo generar el reporte: {e}")
        except PermissionError:
            messagebox.showerror("Error","No se pudo guardar. Cierra el archivo Excel si está abierto.")
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e))

    def _generar_reporte_manual(self):
        try:
            out = self.controller.df_pagos.copy()
            pdf_path, xlsx_path = self.controller.generar_reporte_pagos_actual(out)
            messagebox.showinfo("Reporte", f"Reporte generado:\n{pdf_path}\n{xlsx_path}")
            self.controller.log_event("Reportes", "generar_manual", {"pdf": pdf_path, "xlsx": xlsx_path})
        except Exception as e:
            messagebox.showerror("Reporte", str(e))

    def _recargar(self):
        try:
            info = _periodo_actual_info()
            self.controller.pagos_sheet = info["sheet"]
            self.controller.df_pagos = cargar_df_pagos(self.controller.master_path, self.controller.pagos_sheet)
            if not self.controller.df_pagos.empty:
                self.controller.df_pagos["monto_mensual"] = MONTO_MENSUAL_FIJO
            self._refrescar_tabla()
            self._set_status(f"Cargado {len(self.controller.df_pagos)} registros ({self.controller.pagos_sheet}).")
            self.lbl_path.config(text=f"Archivo: {self.controller.master_path}")
            self.lbl_periodo.config(text=f"Periodo: {info['inicio'].strftime('%d-%b-%Y')} → {info['fin'].strftime('%d-%b-%Y')}  •  Hoja: {self.controller.pagos_sheet}")
            self.controller.log_event("Pagos", "recargar", {"registros": len(self.controller.df_pagos)})
        except Exception as e:
            messagebox.showerror("Error al cargar", str(e))

    def _refrescar_tabla(self):
        for it in self.tree.get_children():
            self.tree.delete(it)
        if self.controller.df_pagos is None or self.controller.df_pagos.empty: return
        for _, r in self.controller.df_pagos.iterrows():
            vals = [r.get(c, "") for c in PAGOS_COLS]
            vals = [("" if (isinstance(v, float) and pd.isna(v)) else v) for v in vals]
            self.tree.insert("", "end", values=vals)

    def _sel_item(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Selecciona","Selecciona una fila de la tabla."); return None
        return sel[0]

    def _abrir_detalle(self, _evt=None):
        item = self._sel_item()
        if not item: return
        vals = {c: self.tree.set(item, c) for c in PAGOS_COLS}
        campos = [(HEADERS_BONITOS_PAGOS[c], vals.get(c, "")) for c in PAGOS_COLS]
        DetalleDialog(self, "Detalle del pago", campos)
        self.controller.log_event("Pagos", "ver_detalle", {"calle": vals.get("calle"), "numero": vals.get("numero"), "folio": vals.get("folio_pago")})

    def _set_status(self, text: str): self.status.configure(text=text)


class ChipsFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent); self.controller = controller; self._filtro_activo = None
        top = ttk.Frame(self, padding=8); top.pack(side="top", fill="x")
        self.lbl_path = ttk.Label(top, text="Archivo: (no seleccionado)", anchor="w")
        self.lbl_path.pack(side="left", fill="x", expand=True)
        ttk.Button(top, text="Cambiar archivo...", command=self._cambiar_archivo).pack(side="right", padx=(6,0))
        ttk.Button(top, text="Menú", command=lambda: controller.show_frame("MainMenuFrame")).pack(side="right", padx=(6,0))

        actions = ttk.Frame(self, padding=(8, 0, 8, 0)); actions.pack(side="top", fill="x")
        self.btn_reg = ttk.Button(actions, text="Registrar chip", command=self._registrar_chip)
        self.btn_edit = ttk.Button(actions, text="Editar seleccionado", command=self._editar_sel)
        self.btn_del = ttk.Button(actions, text="Eliminar seleccionado", command=self._eliminar_sel)
        self.btn_save = ttk.Button(actions, text="Guardar ahora", command=self._guardar)
        self.btn_reload = ttk.Button(actions, text="Recargar", command=self._recargar)
        self.btn_act = ttk.Button(actions, text="Activar", command=self._activar_sel)
        self.btn_des = ttk.Button(actions, text="Desactivar", command=self._desactivar_sel)
        self.btn_sync = ttk.Button(actions, text="Sincronizar con pagos", command=self._sincronizar_con_pagos)
        for b in (self.btn_reg, self.btn_edit, self.btn_del, self.btn_save, self.btn_reload, self.btn_act, self.btn_des, self.btn_sync):
            b.pack(side="left", padx=4)

        search = ttk.LabelFrame(self, text="Buscar chip por domicilio", padding=8); search.pack(side="top", fill="x", padx=8, pady=8)
        ttk.Label(search, text="Calle:").grid(row=0, column=0, sticky="w", pady=3)
        self.var_busq_calle = tk.StringVar(value=CALLES_COMPLETAS[0] if CALLES_COMPLETAS else "")
        ttk.Combobox(search, textvariable=self.var_busq_calle, values=CALLES_COMPLETAS, state="readonly", width=60)\
            .grid(row=0, column=1, sticky="w", padx=(6,10), pady=3)
        ttk.Label(search, text="Número (como en Excel):").grid(row=0, column=2, sticky="w", pady=3)
        self.var_busq_num = tk.StringVar()
        ttk.Entry(search, textvariable=self.var_busq_num, width=18).grid(row=0, column=3, sticky="w", padx=(6,10), pady=3)
        ttk.Button(search, text="Buscar", command=self._buscar).grid(row=0, column=4, padx=4)
        ttk.Button(search, text="Limpiar", command=self._limpiar_busqueda).grid(row=0, column=5, padx=4)

        table = ttk.Frame(self, padding=8); table.pack(side="top", fill="both", expand=True)
        xscroll = ttk.Scrollbar(table, orient="horizontal")
        yscroll = ttk.Scrollbar(table, orient="vertical")
        self.columns_display = CHIPS_COLS + ["pago_al_dia"]
        self.tree = ttk.Treeview(table, columns=self.columns_display, show="headings",
                                 xscrollcommand=xscroll.set, yscrollcommand=yscroll.set, selectmode="browse")
        widths = {
            "numero_registro":150, "codigo":110, "registrante":220, "calle":320, "numero":160,
            "telefono":140, "fecha_registro":150, "chip":150, "marca":130, "modelo":130,
            "placas":120, "color":110, "vialidad":260, "activo":110, "pago_al_dia":150
        }
        headers_extra = {"pago_al_dia": "Pago de mantenimiento"}
        for c in self.columns_display:
            header = HEADERS_BONITOS_CHIPS.get(c, headers_extra.get(c, c))
            self.tree.heading(c, text=header)
            self.tree.column(c, width=widths.get(c, 120), anchor="w", stretch=True)
        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.config(command=self.tree.yview); yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.config(command=self.tree.xview); xscroll.grid(row=1, column=0, sticky="ew")
        table.rowconfigure(0, weight=1); table.columnconfigure(0, weight=1)

        self.tree.tag_configure("deuda", foreground="#b00020")
        self.tree.tag_configure("desactivado", foreground="#6b6b6b")
        self.tree.bind("<Double-1>", self._abrir_detalle)

        self.status = ttk.Label(self, text="Listo.", anchor="w", padding=(8,4))
        self.status.pack(side="bottom", fill="x")

    def _permitido(self, accion: str) -> bool:
        role = self.controller.current_role or "Lector"
        return bool(PERMISOS.get(role, {}).get(accion, False))

    def on_show(self):
        rol = self.controller.current_role
        if self._permitido("registrar"): self.btn_reg.state(["!disabled"]) 
        else: self.btn_reg.state(["disabled"]) 
        if self._permitido("editar"): self.btn_edit.state(["!disabled"]) 
        else: self.btn_edit.state(["disabled"]) 
        if self._permitido("eliminar"): self.btn_del.state(["!disabled"]) 
        else: self.btn_del.state(["disabled"]) 
        if rol in ("Admin","Editor"): self.btn_save.state(["!disabled"]); self.btn_act.state(["!disabled"]); self.btn_des.state(["!disabled"]); self.btn_sync.state(["!disabled"]) 
        else: self.btn_save.state(["disabled"]); self.btn_act.state(["disabled"]); self.btn_des.state(["disabled"]); self.btn_sync.state(["disabled"]) 
        self.btn_reload.state(["!disabled"]) 

        if not self.controller.master_path or not os.path.exists(self.controller.master_path):
            self._cambiar_archivo()
        if not self.controller.master_path: return
        info = _periodo_actual_info()
        self.controller.pagos_sheet = info["sheet"]
        df_ch = cargar_df_chips(self.controller.master_path)
        _crear_hoja_periodo_si_falta(self.controller.master_path, self.controller.pagos_sheet, df_ch)
        self._recargar()
        self._sincronizar_con_pagos(silent=True)
        self.controller.log_event("Chips", "ver_vista", {"vista": "Chips"})

    def _cambiar_archivo(self):
        path = filedialog.askopenfilename(title="Selecciona el Excel maestro", filetypes=[("Excel","*.xlsx")])
        if path:
            self.controller.master_path = path
            cfg = load_config(); cfg["excel_master_path"] = path; save_config(cfg)
            ensure_admin_user(self.controller.master_path)
            self.controller.log_event("Sistema", "cambiar_excel", {"path": path})

    def _registrar_chip(self):
        if not self._permitido("registrar"):
            messagebox.showerror("Permisos", "Tu rol no permite registrar chips."); return
        nro_sugerido = siguiente_numero_registro(self.controller.df_chips)

        def on_save(data):
            data["numero"] = _to_str_exact(data["numero"])
            if not self.controller.df_chips.empty and str(data["numero_registro"]) in set(self.controller.df_chips["numero_registro"].astype(str)):
                messagebox.showwarning("Duplicado", "Ese número de registro ya existe."); return
            data["activo"] = "Activo" if str(data.get("activo","" )).strip().lower()=="activo" else \
                "Desactivado" if str(data.get("activo","" )).strip().lower()=="desactivado" else data.get("activo","Desactivado")
            if "calle" in data:
                data["calle"] = migrar_calles_a_canon(pd.DataFrame([data]), "calle").iloc[0]["calle"]
            self.controller.df_chips = pd.concat([self.controller.df_chips, pd.DataFrame([data])], ignore_index=True)
            self._refrescar_tabla()
            self._guardar(silent=True)
            self._set_status(f"Chip registrado ({data['numero_registro']}).")
            self.controller.log_event("Chips", "registrar", {"numero_registro": data["numero_registro"], "calle": data["calle"], "numero": data["numero"]})

        RegistroChipDialog(self, on_save=on_save, numero_sugerido=nro_sugerido, calles_display=CALLES_COMPLETAS)

    def _editar_sel(self):
        if not self._permitido("editar"):
            messagebox.showerror("Permisos", "Tu rol no permite editar chips."); return
        item = self._sel_item()
        if not item: return
        existente = {c: self.tree.set(item, c) for c in CHIPS_COLS}
        nro_const = existente["numero_registro"]

        def on_save(data):
            data["numero"] = _to_str_exact(data["numero"])
            tmp = pd.DataFrame([data]); tmp = migrar_calles_a_canon(tmp, "calle")
            data["calle"] = tmp.iloc[0]["calle"]
            disp = FULL2DISP.get(data["calle"], display_desde_completo(data["calle"]))
            data["codigo"] = construir_codigo(disp, nro_const)
            data["numero_registro"] = nro_const
            if "activo" not in data: data["activo"] = existente.get("activo", "Desactivado")
            mask = self.controller.df_chips["numero_registro"].astype(str) == str(nro_const)
            if mask.any():
                for k, v in data.items():
                    self.controller.df_chips.loc[mask, k] = v
            self._refrescar_tabla(); self._guardar(silent=True)
            self._set_status(f"Registro {nro_const} editado.")
            self.controller.log_event("Chips", "editar", {"numero_registro": nro_const})

        RegistroChipDialog(self, on_save=on_save, existente=existente, calles_display=CALLES_COMPLETAS)

    def _activar_sel(self):
        role = self.controller.current_role
        if role not in ("Admin","Editor"):
            messagebox.showerror("Permisos", "Tu rol no permite activar chips."); return
        item = self._sel_item()
        if not item: return
        nro = self.tree.set(item, "numero_registro")
        mask = self.controller.df_chips["numero_registro"].astype(str) == str(nro)
        if mask.any():
            self.controller.df_chips.loc[mask, "activo"] = "Activo"
        self._refrescar_tabla(); self._guardar(silent=True)
        self._set_status(f"Chip {nro} ACTIVADO manualmente.")
        self.controller.log_event("Chips", "activar", {"numero_registro": nro})

    def _desactivar_sel(self):
        role = self.controller.current_role
        if role not in ("Admin","Editor"):
            messagebox.showerror("Permisos", "Tu rol no permite desactivar chips."); return
        item = self._sel_item()
        if not item: return
        nro = self.tree.set(item, "numero_registro")
        mask = self.controller.df_chips["numero_registro"].astype(str) == str(nro)
        if mask.any():
            self.controller.df_chips.loc[mask, "activo"] = "Desactivado"
        self._refrescar_tabla(); self._guardar(silent=True)
        self._set_status(f"Chip {nro} DESACTIVADO manualmente.")
        self.controller.log_event("Chips", "desactivar", {"numero_registro": nro})

    def _eliminar_sel(self):
        if not self._permitido("eliminar"):
            messagebox.showerror("Permisos", "Tu rol no permite eliminar chips."); return
        item = self._sel_item()
        if not item: return
        nro = self.tree.set(item, "numero_registro")
        if not nro: return
        if messagebox.askyesno("Confirmar", f"¿Eliminar el registro {nro}?"):
            mask = self.controller.df_chips["numero_registro"].astype(str) == str(nro)
            self.controller.df_chips = self.controller.df_chips.loc[~mask].reset_index(drop=True)
            self._refrescar_tabla(); self._guardar(silent=True)
            self._set_status(f"Registro {nro} eliminado.")
            self.controller.log_event("Chips", "eliminar", {"numero_registro": nro})

    def _buscar(self):
        calle_full = self.var_busq_calle.get().strip()
        numero = _to_str_exact(self.var_busq_num.get())
        if not calle_full or not numero:
            messagebox.showinfo("Búsqueda", "Selecciona la calle y captura el número exactamente como está en el Excel."); return
        df = self.controller.df_chips
        if df is None or df.empty:
            self._set_status("No hay registros de chips."); return
        mask = (df["calle"].astype(str) == calle_full) & (df["numero"].astype(str) == numero)
        filtrado = df.loc[mask].copy()
        self._filtro_activo = (calle_full, numero)
        self._refrescar_tabla(filtrado)
        self._set_status(f"Mostrando {len(filtrado)} registro(s) para {calle_full} #{numero}.")
        self.controller.log_event("Chips", "buscar", {"calle": calle_full, "numero": numero, "resultados": len(filtrado)})

    def _limpiar_busqueda(self):
        self._filtro_activo = None
        self._refrescar_tabla(self.controller.df_chips)
        self._set_status(f"Mostrando {len(self.controller.df_chips)} registro(s).")

    def _sincronizar_con_pagos(self, silent=False):
        df_ch = self.controller.df_chips
        df_pg = self.controller.df_pagos
        if df_ch is None or df_ch.empty:
            if not silent: self._set_status("No hay chips por sincronizar.")
            return
        cambios = 0
        for idx, r in df_ch.iterrows():
            calle_full = str(r.get("calle",""))
            numero = _to_str_exact(r.get("numero",""))
            al_dia, _ = pago_al_dia_para(calle_full, numero, df_pg)
            estado_calc = ("Activo" if (al_dia or date.today().day <= 10) else "Desactivado")
            if str(r.get("activo","" )).strip() != estado_calc:
                self.controller.df_chips.at[idx, "activo"] = estado_calc
                cambios += 1
        if cambios: self._guardar(silent=True)
        self._refrescar_tabla()
        if not silent: self._set_status(f"Sincronización completa. {cambios} cambio(s) aplicado(s).")
        self.controller.log_event("Chips", "sincronizar", {"cambios": cambios})

    def sync_for_domicilio(self, calle_full: str, numero_raw: str, save=True):
        if self.controller.df_chips is None or self.controller.df_chips.empty: return
        df_pg = self.controller.df_pagos
        numero_raw = _to_str_exact(numero_raw)
        al_dia, _ = pago_al_dia_para(calle_full, numero_raw, df_pg)
        estado = ("Activo" if (al_dia or date.today().day <= 10) else "Desactivado")
        df = self.controller.df_chips
        mask = (df["calle"].astype(str) == calle_full) & (df["numero"].astype(str) == numero_raw)
        if mask.any():
            self.controller.df_chips.loc[mask, "activo"] = estado
        if save: self._guardar(silent=True)
        self._refrescar_tabla()

    def _guardar(self, silent=False):
        try:
            out = self.controller.df_chips.copy()
            for c in CHIPS_COLS:
                if c not in out.columns: out[c] = ""
            out["fecha_registro"] = out["fecha_registro"].apply(formatear_fecha_si_posible)
            out["numero"] = out["numero"].apply(_to_str_exact)
            out["activo"] = out["activo"].apply(lambda v: "Activo" if str(v).strip().lower()=="activo" else "Desactivado")
            out = migrar_calles_a_canon(out, "calle")
            guardar_df_chips(out, self.controller.master_path)
            if not silent:
                messagebox.showinfo("Guardado", f"Guardado en:\n{self.controller.master_path}\n(hoja: {HOJA_CHIPS})")
            self.lbl_path.config(text=f"Archivo: {self.controller.master_path}")
            self.controller.log_event("Chips", "guardar", {"registros": len(out)})
        except PermissionError:
            messagebox.showerror("Error", "No se pudo guardar. Cierra el archivo Excel si está abierto.")
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e))

    def _recargar(self):
        try:
            info = _periodo_actual_info(); self.controller.pagos_sheet = info["sheet"]
            df_ch = cargar_df_chips(self.controller.master_path)
            self.controller.df_chips = df_ch
            self.controller.df_pagos = cargar_df_pagos(self.controller.master_path, self.controller.pagos_sheet)
            self._filtro_activo = None
            self._refrescar_tabla(self.controller.df_chips)
            self._set_status(f"Cargado {len(self.controller.df_chips)} Chips y {len(self.controller.df_pagos)} Pagos ({self.controller.pagos_sheet}).")
            self.lbl_path.config(text=f"Archivo: {self.controller.master_path}")
            self.controller.log_event("Chips", "recargar", {"chips": len(self.controller.df_chips), "pagos": len(self.controller.df_pagos)})
        except Exception as e:
            messagebox.showerror("Error al cargar", str(e))

    def _refrescar_tabla(self, df=None):
        df = self.controller.df_chips if df is None else df
        for it in self.tree.get_children(): self.tree.delete(it)
        if df is None or df.empty: return
        df_pagos = self.controller.df_pagos
        for _, r in df.iterrows():
            al_dia, _ultima = pago_al_dia_para(str(r.get("calle","")), _to_str_exact(r.get("numero","")), df_pagos)
            pago_txt = "Al día" if al_dia else "Con deuda"
            vals_base = {c: r.get(c, "") for c in CHIPS_COLS}
            vals_base["pago_al_dia"] = pago_txt
            vals = [vals_base.get(c, "") for c in self.columns_display]
            tags = []
            if str(vals_base.get("activo","" )).strip() != "Activo": tags.append("desactivado")
            if not al_dia: tags.append("deuda")
            self.tree.insert("", "end", values=vals, tags=tuple(tags))

    def _sel_item(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Seleccion", "Selecciona una fila de la tabla."); return None
        return sel[0]

    def _abrir_detalle(self, _evt=None):
        item = self._sel_item()
        if not item: return
        vals = {c: self.tree.set(item, c) for c in self.columns_display}
        campos = [(HEADERS_BONITOS_CHIPS.get(c, c), vals.get(c, "")) for c in CHIPS_COLS]
        campos.append(("Pago de mantenimiento", vals.get("pago_al_dia","")))
        DetalleDialog(self, "Detalle del chip", campos)
        self.controller.log_event("Chips", "ver_detalle", {"numero_registro": vals.get("numero_registro")})

    def _set_status(self, text: str): self.status.configure(text=text)


class ChipsActivosFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent); self.controller = controller
        top = ttk.Frame(self, padding=8); top.pack(side="top", fill="x")
        ttk.Button(top, text="Recargar", command=self._recargar).pack(side="left")
        ttk.Button(top, text="Sincronizar ahora", command=self._sync).pack(side="left", padx=6)
        ttk.Button(top, text="Menú", command=lambda: controller.show_frame("MainMenuFrame")).pack(side="right")
        self.lbl_info = ttk.Label(top, text="", anchor="w"); self.lbl_info.pack(side="left", padx=12)

        nb = ttk.Notebook(self); nb.pack(fill="both", expand=True, padx=8, pady=8)
        self.tree_deuda = self._make_tree(nb, "Con deuda (falta de pago)")
        self.tree_al_dia = self._make_tree(nb, "Al día")
        nb.select(self.tree_deuda.master)

        self.status = ttk.Label(self, text="Listo.", anchor="w", padding=(8,4))
        self.status.pack(side="bottom", fill="x")

    def _make_tree(self, nb, title):
        frame = ttk.Frame(nb); nb.add(frame, text=title)
        cols = ["calle", "numero", "registrante", "telefono", "chip", "activo"]
        headers = {"calle":"Calle","numero":"Número","registrante":"Registrante","telefono":"Teléfono","chip":"Chip","activo":"Estado"}
        xscroll = ttk.Scrollbar(frame, orient="horizontal")
        yscroll = ttk.Scrollbar(frame, orient="vertical")
        tree = ttk.Treeview(frame, columns=cols, show="headings",
                            xscrollcommand=xscroll.set, yscrollcommand=yscroll.set, selectmode="browse")
        widths = {"calle":320,"numero":120,"registrante":220,"telefono":140,"chip":140,"activo":100}
        for c in cols:
            tree.heading(c, text=headers[c]); tree.column(c, width=widths.get(c,120), anchor="w", stretch=True)
        tree.grid(row=0, column=0, sticky="nsew")
        yscroll.config(command=tree.yview); yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.config(command=tree.xview); xscroll.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1); frame.columnconfigure(0, weight=1)
        tree.tag_configure("deuda", foreground="#b00020"); tree.tag_configure("activo", foreground="#0d6efd")
        return tree

    def on_show(self):
        self._recargar()
        self.controller.log_event("Chips Activos", "ver_vista", {"vista": "ChipsActivos"})

    def _recargar(self):
        info = _periodo_actual_info(); self.controller.pagos_sheet = info["sheet"]
        df_ch = cargar_df_chips(self.controller.master_path)
        self.controller.df_chips = df_ch
        self.controller.df_pagos = cargar_df_pagos(self.controller.master_path, self.controller.pagos_sheet)
        self._llenar_listas()
        self.lbl_info.config(text=f"Periodo: {info['inicio'].strftime('%d-%b-%Y')} → {info['fin'].strftime('%d-%b-%Y')}  •  Hoja: {self.controller.pagos_sheet}")
        self._set_status("Datos recargados.")

    def _sync(self):
        cf = self.controller.get_frame("ChipsFrame")
        if cf: cf._sincronizar_con_pagos(silent=True)
        self._llenar_listas(); self._set_status("Sincronización aplicada.")
        self.controller.log_event("Chips Activos", "sincronizar", {})

    def _llenar_listas(self):
        for t in (self.tree_deuda, self.tree_al_dia):
            for it in t.get_children(): t.delete(it)
        df_ch = self.controller.df_chips; df_pg = self.controller.df_pagos
        if df_ch is None or df_ch.empty: return
        con_deuda, al_dia = [], []
        for _, r in df_ch.iterrows():
            calle = str(r.get("calle","")); numero = _to_str_exact(r.get("numero",""))
            pagado, _ = pago_al_dia_para(calle, numero, df_pg)
            row = {"calle": calle, "numero": numero, "registrante": r.get("registrante",""),
                   "telefono": r.get("telefono",""), "chip": r.get("chip",""), "activo": r.get("activo","")}
            (al_dia if pagado else con_deuda).append(row)
        for row in con_deuda:
            self.tree_deuda.insert("", "end", values=[row[c] for c in ["calle","numero","registrante","telefono","chip","activo"]], tags=("deuda",))
        for row in al_dia:
            self.tree_al_dia.insert("", "end", values=[row[c] for c in ["calle","numero","registrante","telefono","chip","activo"]], tags=("activo",))
        self._set_status(f"Con deuda: {len(con_deuda)}  •  Al día: {len(al_dia)}")

    def _set_status(self, text): self.status.configure(text=text)


class SeguimientoFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent); self.controller = controller
        top = ttk.Frame(self, padding=8); top.pack(side="top", fill="x")
        ttk.Button(top, text="Recargar", command=self._recargar).pack(side="left")
        ttk.Button(top, text="Exportar CSV", command=self._exportar_csv).pack(side="left", padx=6)
        ttk.Button(top, text="Menú", command=lambda: controller.show_frame("MainMenuFrame")).pack(side="right")

        table = ttk.Frame(self, padding=8); table.pack(side="top", fill="both", expand=True)
        xscroll = ttk.Scrollbar(table, orient="horizontal")
        yscroll = ttk.Scrollbar(table, orient="vertical")
        self.cols = SEGUIMIENTO_COLS
        headers = {
            "timestamp": "Fecha y hora", "usuario": "Usuario", "nombre": "Nombre completo",
            "rol": "Rol", "accion": "Acción", "modulo": "Módulo", "detalle": "Detalle"
        }
        self.tree = ttk.Treeview(table, columns=self.cols, show="headings",
                                 xscrollcommand=xscroll.set, yscrollcommand=yscroll.set, selectmode="browse")
        widths = {"timestamp":170,"usuario":120,"nombre":220,"rol":100,"accion":140,"modulo":140,"detalle":600}
        for c in self.cols:
            self.tree.heading(c, text=headers[c])
            self.tree.column(c, width=widths.get(c, 120), anchor="w", stretch=True)
        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.config(command=self.tree.yview); yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.config(command=self.tree.xview); xscroll.grid(row=1, column=0, sticky="ew")
        table.rowconfigure(0, weight=1); table.columnconfigure(0, weight=1)

        self.status = ttk.Label(self, text="Listo.", anchor="w", padding=(8,4))
        self.status.pack(side="bottom", fill="x")

    def on_show(self):
        if self.controller.current_role != "Admin":
            messagebox.showerror("Permisos", "Solo Admin puede ver el Seguimiento.")
            self.controller.show_frame("MainMenuFrame")
        else:
            self._recargar()
            self.controller.log_event("Seguimiento", "ver_vista", {"vista": "Seguimiento"})

    def _recargar(self):
        # Cargar SIEMPRE desde auditoría segura persistente
        self.df_seguimiento = _secure_audit_load(self.controller.master_path)
        self._refrescar()

    def _refrescar(self):
        for it in self.tree.get_children(): self.tree.delete(it)
        df = self.df_seguimiento
        if df is None or df.empty: return
        for _, r in df.iterrows():
            vals = [r.get(c, "") for c in self.cols]
            self.tree.insert("", "end", values=vals)
        self.status.configure(text=f"Eventos: {len(df)}")

    def _exportar_csv(self):
        if self.df_seguimiento is None or self.df_seguimiento.empty:
            messagebox.showinfo("Exportar", "No hay datos para exportar."); return
        path = filedialog.asksaveasfilename(title="Guardar CSV", defaultextension=".csv", filetypes=[("CSV","*.csv")])
        if not path: return
        try:
            self.df_seguimiento.to_csv(path, index=False, encoding="utf-8-sig")
            messagebox.showinfo("Exportar", f"CSV exportado en:\n{path}")
            self.controller.log_event("Seguimiento", "exportar_csv", {"path": path, "filas": len(self.df_seguimiento)})
        except Exception as e:
            messagebox.showerror("Exportar", str(e))

# ===============================
# APP PRINCIPAL
# ===============================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.df_pagos = pd.DataFrame(columns=PAGOS_COLS)
        self.df_chips = pd.DataFrame(columns=CHIPS_COLS)
        self.df_seguimiento = pd.DataFrame(columns=SEGUIMIENTO_COLS)
        self.master_path = None
        self.pagos_sheet = None
        self.current_user = None
        self.current_role = None
        self.current_fullname = None
        # Flags configurables
        cfg = load_config()
        self.strict_folio = bool(cfg.get("strict_folio", True))
        self.auto_report_pagos = bool(cfg.get("auto_report_pagos", True))
        self.audit_secure = bool(cfg.get("audit_secure", True))
        self.audit_to_excel = bool(cfg.get("audit_to_excel", False))

        self.minsize(1024, 600)
        container = ttk.Frame(self); container.pack(fill="both", expand=True)
        container.rowconfigure(0, weight=1); container.columnconfigure(0, weight=1)
        self.frames = {}
        for F in (LoginFrame, MainMenuFrame, PagosFrame, ChipsFrame, ChipsActivosFrame, UsuariosFrame, SeguimientoFrame):
            frame = F(container, self); self.frames[F.__name__] = frame
            frame.grid(row=0, column=0, sticky="nsew")

        self._is_fullscreen = False
        self._apply_start_mode()
        self.bind("<F11>", self._toggle_fullscreen)
        self.bind("<Escape>", self._exit_fullscreen)
        self.show_frame("LoginFrame")

    def get_frame(self, name: str):
        return self.frames.get(name)

    def can(self, accion: str) -> bool:
        role = self.current_role or "Lector"
        return bool(PERMISOS.get(role, {}).get(accion, False))

    def sync_chip_for(self, calle_full: str, numero_raw: str):
        cf = self.get_frame("ChipsFrame")
        if cf: cf.sync_for_domicilio(calle_full, _to_str_exact(numero_raw), save=True)

    def sync_all_chips(self):
        cf = self.get_frame("ChipsFrame")
        if cf: cf._sincronizar_con_pagos(silent=True)

    def set_window_size(self, w: int, h: int):
        try:
            self.geometry(f"{w}x{h}"); self.update_idletasks()
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            x = int((sw - w) / 2); y = int((sh - h) / 2)
            self.geometry(f"+{x}+{y}")
        except: pass

    def _apply_start_mode(self):
        mode = (START_MODE or "maximized").lower()
        if mode == "fullscreen":
            self._is_fullscreen = True; self.attributes("-fullscreen", True)
        else:
            try: self.state('zoomed')
            except:
                self.update_idletasks()
                sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
                self.geometry(f"{sw}x{sh}+0+0")

    def _toggle_fullscreen(self, event=None):
        self._is_fullscreen = not self._is_fullscreen
        self.attributes("-fullscreen", self._is_fullscreen)

    def _exit_fullscreen(self, event=None):
        if self._is_fullscreen:
            self._is_fullscreen = False
            self.attributes("-fullscreen", False)

    def show_frame(self, name: str):
        if name != "LoginFrame" and not self.current_user:
            name = "LoginFrame"
        frame = self.frames[name]
        self.title(APP_TITLE)
        if hasattr(frame, "on_show"):
            frame.on_show()
        frame.tkraise()

    def log_event(self, modulo: str, accion: str, detalle: Dict):
        try:
            ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            row = {
                "timestamp": ts,
                "usuario": self.current_user or "(sistema)",
                "nombre": self.current_fullname or "(sistema)",
                "rol": self.current_role or "",
                "accion": accion,
                "modulo": modulo,
                "detalle": json.dumps(detalle, ensure_ascii=False)
            }
            # En memoria para la vista (no persistente)
            if self.df_seguimiento is None or self.df_seguimiento.empty:
                self.df_seguimiento = pd.DataFrame(columns=SEGUIMIENTO_COLS)
            self.df_seguimiento = pd.concat([self.df_seguimiento, pd.DataFrame([row])], ignore_index=True)
            # Auditoría segura persistente fuera de Excel
            if self.audit_secure and self.master_path:
                _secure_audit_append(self.master_path, row)
            # Opcional: también guardar en Excel
            if self.audit_to_excel and self.master_path:
                guardar_df_seguimiento(self.df_seguimiento, self.master_path)
        except Exception:
            pass

    # ========= Reportes =========
    def _ruta_reportes(self, label: str) -> Tuple[str, str]:
        base_dir = os.path.dirname(self.master_path) if self.master_path else os.getcwd()
        pdf = os.path.join(base_dir, f"Reporte_Pagos_{label}.pdf")
        xlsx = os.path.join(base_dir, f"Reporte_Pagos_{label}.xlsx")
        return pdf, xlsx

    def generar_reporte_pagos_actual(self, df_pagos: pd.DataFrame) -> Tuple[str, str]:
        info = _periodo_actual_info()
        label = info["label"]
        # Preparar datos
        df = df_pagos.copy() if df_pagos is not None else pd.DataFrame(columns=PAGOS_COLS)
        for c in ["monto_pagado","monto_efectivo","monto_transferencia","monto_mensual"]:
            if c in df.columns:
                df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
        total_cobrado = float(df.get("monto_pagado", pd.Series(dtype=float)).sum()) if not df.empty else 0.0
        esperado = float(MONTO_MENSUAL_FIJO) * (len(df) if not df.empty else 0)
        por_metodo = df.groupby(df["metodo_pago"].astype(str)).agg(
            registros=("metodo_pago","count"),
            efectivo=("monto_efectivo","sum"),
            transferencia=("monto_transferencia","sum"),
            total=("monto_pagado","sum")
        ).reset_index() if not df.empty else pd.DataFrame(columns=["metodo_pago","registros","efectivo","transferencia","total"])
        df["al_dia"] = (df["monto_pagado"] >= MONTO_MENSUAL_FIJO * PAGO_UMBRAL)
        por_calle = df.groupby("calle").agg(
            registros=("calle","count"),
            al_dia=("al_dia","sum"),
            total=("monto_pagado","sum")
        ).reset_index() if not df.empty else pd.DataFrame(columns=["calle","registros","al_dia","total"])
        # Folios duplicados
        dups = df[df["folio_pago"].astype(str).str.strip() != ""].groupby(df["folio_pago"].astype(str).str.strip()).size()
        dups = dups[dups>1]

        # Excel resumen
        pdf_path, xlsx_path = self._ruta_reportes(label)
        with pd.ExcelWriter(xlsx_path, engine="openpyxl", mode="w") as w:
            resumen = pd.DataFrame({
                "Concepto": ["Esperado", "Cobrado", "Diferencia"],
                "Monto": [esperado, total_cobrado, total_cobrado-esperado]
            })
            resumen.to_excel(w, sheet_name="Resumen", index=False)
            if not por_metodo.empty:
                por_metodo.to_excel(w, sheet_name="Por método", index=False)
            if not por_calle.empty:
                por_calle.to_excel(w, sheet_name="Por calle", index=False)
            df.to_excel(w, sheet_name="Detalle", index=False)
            if not dups.empty:
                dups.to_frame("repeticiones").reset_index().rename(columns={"index":"folio_pago"}).to_excel(w, sheet_name="Folios duplicados", index=False)

        # PDF simple
        c = canvas.Canvas(pdf_path, pagesize=A4)
        W, H = A4
        y = H - 2*cm
        c.setFont("Helvetica-Bold", 14)
        c.drawString(2*cm, y, f"Reporte mensual de pagos — {label}")
        y -= 1.0*cm
        c.setFont("Helvetica", 11)
        c.drawString(2*cm, y, f"Fecha de generación: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        y -= 0.7*cm
        c.drawString(2*cm, y, f"Total esperado: ${esperado:,.2f}")
        y -= 0.6*cm
        c.drawString(2*cm, y, f"Total cobrado:  ${total_cobrado:,.2f}")
        y -= 0.6*cm
        c.drawString(2*cm, y, f"Diferencia:     ${total_cobrado-esperado:,.2f}")
        y -= 1.0*cm
        c.setFont("Helvetica-Bold", 12)
        c.drawString(2*cm, y, "Por método de pago")
        y -= 0.7*cm
        c.setFont("Helvetica", 10)
        if por_metodo.empty:
            c.drawString(2*cm, y, "(Sin registros)")
            y -= 0.6*cm
        else:
            for _, r in por_metodo.iterrows():
                line = f"{r['metodo_pago']}: registros={int(r['registros'])}  efectivo=${r['efectivo']:,.2f}  transferencia=${r['transferencia']:,.2f}  total=${r['total']:,.2f}"
                c.drawString(2*cm, y, line)
                y -= 0.5*cm
                if y < 3*cm: c.showPage(); y = H - 2*cm; c.setFont("Helvetica", 10)
        y -= 0.3*cm
        c.setFont("Helvetica-Bold", 12)
        c.drawString(2*cm, y, "Top calles por recaudación")
        y -= 0.7*cm
        c.setFont("Helvetica", 10)
        if por_calle.empty:
            c.drawString(2*cm, y, "(Sin registros)")
            y -= 0.6*cm
        else:
            top = por_calle.sort_values("total", ascending=False).head(20)
            for _, r in top.iterrows():
                line = f"{display_desde_completo(r['calle'])}: al día={int(r['al_dia'])}/{int(r['registros'])}  total=${r['total']:,.2f}"
                c.drawString(2*cm, y, line)
                y -= 0.5*cm
                if y < 3*cm: c.showPage(); y = H - 2*cm; c.setFont("Helvetica", 10)
        if not dups.empty:
            y -= 0.3*cm
            c.setFont("Helvetica-Bold", 12)
            c.drawString(2*cm, y, "Folios duplicados detectados")
            y -= 0.7*cm
            c.setFont("Helvetica", 10)
            for folio, rep in dups.items():
                c.drawString(2*cm, y, f"Folio {folio}: {int(rep)} repeticiones")
                y -= 0.5*cm
                if y < 3*cm: c.showPage(); y = H - 2*cm; c.setFont("Helvetica", 10)
        c.showPage(); c.save()
        return pdf_path, xlsx_path

if __name__ == "__main__":
    app = App()
    app.mainloop()
