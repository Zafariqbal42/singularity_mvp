import re
import pandas as pd
from sqlalchemy import Engine, text
import io

# ---------- Limpieza de columnas ----------

def sanitize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normaliza nombres de columnas:
    - minúsculas
    - espacios y caracteres raros -> _
    - colapsa múltiples '_' y los recorta al inicio/fin
    """
    df = df.copy()
    new_cols = []
    for col in df.columns:
        c = str(col)
        c = c.strip().lower()
        c = re.sub(r"[^0-9a-zA-Z_]+", "_", c)
        c = re.sub(r"_+", "_", c)
        c = c.strip("_")
        new_cols.append(c)
    df.columns = new_cols
    return df

# ---------- Carga de datasets ----------

def load_dataset(file_content: bytes, filename: str) -> pd.DataFrame:
    """
    Carga un dataset desde bytes (memoria).
    Detecta formato por extensión del filename.
    """
    ext = filename.split('.')[-1].lower() if '.' in filename else ''
    buffer = io.BytesIO(file_content)

    if ext == "csv":
        # Intentar varios encodings
        for enc in ["utf-8", "latin1", "ISO-8859-1"]:
            try:
                buffer.seek(0)
                return pd.read_csv(buffer, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError("No se pudo decodificar el CSV con utf-8, latin1 o ISO-8859-1")
    
    elif ext in ["xls", "xlsx"]:
        # Por defecto lee la primera hoja
        return pd.read_excel(buffer)
    
    elif ext == "parquet":
        return pd.read_parquet(buffer)
    
    elif ext == "json":
        return pd.read_json(buffer)
        
    else:
        # Fallback a CSV
        buffer.seek(0)
        try:
            return pd.read_csv(buffer)
        except:
            raise ValueError(f"Formato no soportado o archivo corrupto: {ext}")

def load_excel_sheet_names(file_content: bytes) -> list[str]:
    """Devuelve la lista de hojas de un Excel sin cargar todos los datos."""
    buffer = io.BytesIO(file_content)
    xls = pd.ExcelFile(buffer)
    return xls.sheet_names

def load_excel_specific_sheet(file_content: bytes, sheet_name: str) -> pd.DataFrame:
    """Carga una hoja específica de un Excel."""
    buffer = io.BytesIO(file_content)
    return pd.read_excel(buffer, sheet_name=sheet_name)

# ---------- Guardado en BD ----------

def save_to_db(
    df: pd.DataFrame,
    engine: Engine,
    table_name: str,
    source_name: str = "api_upload",
    sheet_name: str = None,
    clean_duplicates_after: bool = False
) -> dict:
    """
    Guarda el DF en la base de datos.
    Retorna estadísticas de la operación.
    """
    if df.empty:
        return {"status": "skipped", "reason": "empty_dataframe"}

    df_to_save = sanitize_columns(df)

    # Metadata
    df_to_save["source_name"] = source_name
    if sheet_name:
        df_to_save["sheet_name"] = sheet_name

    # Drop duplicates en memoria (solo del batch actual)
    cols_to_check = [c for c in df_to_save.columns if c not in ("source_name", "sheet_name")]
    df_to_save = df_to_save.drop_duplicates(subset=cols_to_check, keep="first")
    
    rows_to_insert = len(df_to_save)

    # Insertar (append)
    df_to_save.to_sql(
        table_name,
        engine,
        if_exists="append",
        index=False
    )
    
    duplicates_removed_total = 0
    
    # Limpieza de duplicados en toda la tabla (si se solicita)
    if clean_duplicates_after:
        # NOTA: Esto es costoso en tablas grandes. 
        # En Postgres idealmente se hace con SQL directo (CTEs), pero mantenemos lógica pandas por ahora
        # para compatibilidad rápida, aunque lo ideal es migrar a SQL.
        
        # Leemos todo (CUIDADO con memoria en prod) -> Mejorar esto para SQL nativo luego
        with engine.connect() as conn:
             # Versión optimizada SQL para Postgres/SQLite
             # Borra duplicados manteniendo el rowid/ctid más bajo (o alto)
             pass 
             # Por simplicidad en MVP, usamos el método pandas del script original
             # pero SOLO si la tabla no es gigante.
             
        df_db = pd.read_sql(f"SELECT * FROM {table_name}", engine)
        cols_for_dups = [c for c in df_db.columns if c not in ("source_name", "sheet_name")]
        before = len(df_db)
        df_db = df_db.drop_duplicates(subset=cols_for_dups, keep="first")
        after = len(df_db)
        
        if before != after:
            df_db.to_sql(table_name, engine, if_exists="replace", index=False)
            duplicates_removed_total = before - after

    return {
        "status": "success",
        "rows_inserted": rows_to_insert,
        "duplicates_removed_from_db": duplicates_removed_total,
        "table": table_name
    }
