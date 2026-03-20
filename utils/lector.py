"""
Carga archivos Excel con detección automática de estructura y normalización de columnas.

Tipos de archivo detectados:
  Tipo 1  — <Programa> ok.xlsx       : base completa con folio_seguimiento
  Tipo 2A — <Partner>_Inactivos      : nombre separado (Oracle-style)
  Tipo 2B — <Partner>_Inactivos      : nombre completo + métricas (Meta/IBM-style)
  Tipo 3  — Concentrado *.xlsx       : columna BASE y Certificadoras
  Legacy  — *.xls con estatus        : export directo con estatus_actividad

Columnas canónicas resultantes:
  nombre_completo, correo_1/2/3, telefono_1/2/3,
  certificadora, curso_asignado, base, folio_seguimiento,
  estatus, _archivo, _hoja
"""
import os
from typing import Optional
import pandas as pd

from .normalizador import normalizar_email, normalizar_nombre, normalizar_telefono

# ---------------------------------------------------------------------------
# Mapeo: nombre de columna (lowercase, strip) -> nombre canónico
# ---------------------------------------------------------------------------
COLUMN_MAP: dict[str, str] = {
    # Nombre completo
    "nombre completo":      "nombre_completo",
    "nombre_completo":      "nombre_completo",
    # Partes del nombre (se unen en _construir_nombre_completo)
    "nombre":               "nombre",
    "apellido_paterno":     "apellido_paterno",
    "apellido_materno":     "apellido_materno",
    # Emails
    "correo":               "correo_1",
    "correo2":              "correo_2",
    "correo_alt":           "correo_2",
    "correo 2":             "correo_2",
    "correo 3":             "correo_3",
    "correo_asignado":      "correo_1",
    # Teléfonos
    "telefono":             "telefono_1",
    "telefono2":            "telefono_2",
    "telefono3":            "telefono_3",
    # Curso / certificadora
    "curso_asignado":       "curso_asignado",
    "curso":                "curso_asignado",
    "certificadora":        "certificadora",
    "certificadoras":       "certificadora",
    "base":                 "base",
    "area_conocimiento_curso": "area_conocimiento",
    # Trazabilidad
    "folio_seguimiento":    "folio_seguimiento",
    # Estado
    "estatus":              "estatus",
    "estatus_actividad":    "estatus_actividad",
    # Métricas de inactivos
    "género":               "genero",
    "genero":               "genero",
    "riesgo":               "riesgo",
    "con progreso":         "con_progreso",
    "%asistencia":          "pct_asistencia",
    "% asist":              "pct_asistencia",
    "total":                "total",
    "día de clases":        "dia_clases",
    "grupo":                "grupo",
}

# Palabras en el nombre de hoja que indican que no es datos de alumnos
_SKIP_SHEET_KEYWORDS = ("tabla dinámica", "pivot", "dinámica", "tabla dinamica")


def _es_hoja_datos(sheet_name: str, df_muestra: pd.DataFrame) -> bool:
    """Descarta hojas de tablas dinámicas o vacías."""
    if any(kw in sheet_name.lower() for kw in _SKIP_SHEET_KEYWORDS):
        return False
    if df_muestra.shape[0] < 2:
        return False
    return True


def _canonicalize_cols(df: pd.DataFrame) -> pd.DataFrame:
    """Renombra columnas al nombre canónico. Maneja duplicados agregando sufijo numérico."""
    rename: dict[str, str] = {}
    seen: dict[str, int] = {}
    for col in df.columns:
        key = str(col).strip().lower()
        canonical = COLUMN_MAP.get(key)
        if canonical:
            if canonical in seen:
                seen[canonical] += 1
                rename[col] = f"{canonical}_{seen[canonical]}"
            else:
                seen[canonical] = 1
                rename[col] = canonical
    return df.rename(columns=rename)


def _construir_nombre_completo(df: pd.DataFrame) -> pd.DataFrame:
    """Si no hay nombre_completo pero sí nombre/apellidos, los concatena."""
    if "nombre_completo" not in df.columns:
        partes = [c for c in ("nombre", "apellido_paterno", "apellido_materno") if c in df.columns]
        if partes:
            def _join(row):
                tokens = [str(row[c]).strip() for c in partes]
                return " ".join(t for t in tokens if t and t.lower() not in ("nan", "none", ""))
            df["nombre_completo"] = df.apply(_join, axis=1)
    return df


def _normalizar_contacto(df: pd.DataFrame) -> pd.DataFrame:
    """Aplica normalización a todas las columnas de contacto canónicas."""
    for col in df.columns:
        if col.startswith("telefono_"):
            df[col] = df[col].apply(normalizar_telefono)
        elif col.startswith("correo_"):
            df[col] = df[col].apply(normalizar_email)
    if "nombre_completo" in df.columns:
        df["nombre_completo"] = df["nombre_completo"].apply(normalizar_nombre)
    return df


# ---------------------------------------------------------------------------
# API pública
# ---------------------------------------------------------------------------

def cargar_hoja(path: str, sheet_name) -> pd.DataFrame:
    """
    Carga una hoja específica y devuelve un DataFrame normalizado.
    Agrega columnas de metadatos: _archivo, _hoja.
    """
    ext = os.path.splitext(path)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    df = pd.read_excel(path, sheet_name=sheet_name, engine=engine, dtype=str)
    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = [str(c) for c in df.columns]
    df = _canonicalize_cols(df)
    df = _construir_nombre_completo(df)
    df = _normalizar_contacto(df)
    df["_archivo"] = os.path.basename(path)
    df["_hoja"] = str(sheet_name)
    return df


def cargar_archivo(path: str, solo_datos: bool = True) -> dict[str, pd.DataFrame]:
    """
    Carga todas las hojas útiles de un archivo Excel.

    Args:
        path:        Ruta al archivo .xlsx o .xls
        solo_datos:  Si True, omite hojas de tablas dinámicas

    Returns:
        Dict {nombre_hoja: DataFrame normalizado}
    """
    ext = os.path.splitext(path)[1].lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    resultado: dict[str, pd.DataFrame] = {}
    try:
        xl = pd.ExcelFile(path, engine=engine)
        for sheet in xl.sheet_names:
            muestra = pd.read_excel(path, sheet_name=sheet, engine=engine, dtype=str, nrows=3)
            if solo_datos and not _es_hoja_datos(str(sheet), muestra):
                continue
            df = cargar_hoja(path, sheet)
            if not df.empty:
                resultado[str(sheet)] = df
    except Exception as exc:
        print(f"[WARN] {os.path.basename(path)}: {exc}")
    return resultado


def cargar_directorio(
    directorio: str,
    excluir: Optional[list] = None,
    solo_datos: bool = True,
) -> pd.DataFrame:
    """
    Carga todos los archivos Excel de un directorio en un solo DataFrame.

    Args:
        directorio:  Ruta al directorio con los archivos
        excluir:     Lista de nombres de archivo a omitir
        solo_datos:  Si True, omite hojas de tablas dinámicas

    Returns:
        DataFrame concatenado con columnas _archivo y _hoja para trazabilidad
    """
    excluir_set = set(excluir or [])
    frames: list[pd.DataFrame] = []
    for fname in sorted(os.listdir(directorio)):
        if not fname.lower().endswith((".xlsx", ".xls")):
            continue
        if fname in excluir_set:
            continue
        path = os.path.join(directorio, fname)
        for df in cargar_archivo(path, solo_datos=solo_datos).values():
            if not df.empty:
                frames.append(df)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)
