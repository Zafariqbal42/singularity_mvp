import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd
import openpyxl
from sqlalchemy import create_engine

# display amigable tanto en notebook como en script
try:
    from IPython.display import display
except ImportError:
    def display(obj):
        print(obj)


# ---------- Helpers de configuración de BD ----------

def pedir_nombre_bd_y_crear_engine(default_name: str = "singularity_mvp"):
    """
    Pide al usuario el nombre de la base de datos (sin .db),
    crea un engine de SQLite con ese nombre y lo devuelve.

    Devuelve:
        db_name (str), engine
    """
    nombre = input(
        f"Nombre de la base de datos (sin .db, Enter para '{default_name}'): "
    ).strip()

    if not nombre:
        nombre = default_name

    db_filename = f"{nombre}.db"
    engine = create_engine(f"sqlite:///{db_filename}", echo=False)

    print(f"Usando base de datos local: {db_filename}")
    return nombre, engine


def pedir_nombre_tabla(default_table: str = "staging_data") -> str:
    """
    Pide el nombre de la tabla donde se guardarán los datos.
    Si el usuario no escribe nada, usa staging_data.
    """
    nombre = input(
        f"Nombre de la tabla donde guardar los datos (Enter para '{default_table}'): "
    ).strip()
    if not nombre:
        nombre = default_table
    print(f"Usando tabla: {nombre}")
    return nombre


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


# ---------- Carga de datasets (CSV / txt / parquet / etc.) ----------

def load_csv_file(file_path: str) -> pd.DataFrame | None:
    """
    Intenta leer un archivo como DataFrame.
    Soporta: CSV, TXT, TSV, Parquet, JSON y Feather.
    Si hay errores de codificación UTF-8, intenta 'latin1' y luego 'ISO-8859-1'.
    """
    ext = os.path.splitext(file_path)[1].lower()

    def try_read_csv(path, **kwargs):
        # Intenta diferentes encodings si hay error
        encodings = [kwargs.pop("encoding", "utf-8"), "latin1", "ISO-8859-1"]
        last_err = None
        for enc in encodings:
            try:
                return pd.read_csv(path, encoding=enc, **kwargs), enc
            except UnicodeDecodeError as e:
                last_err = e
                continue
        # Si llega aquí, relanza último error
        raise last_err if last_err is not None else Exception("No se pudo leer el CSV.")

    try:
        if ext == ".csv":
            df, used_encoding = try_read_csv(file_path)
            tipo = f"CSV (encoding: {used_encoding})"
        elif ext == ".txt":
            df, used_encoding = try_read_csv(file_path, sep=None, engine="python")
            tipo = f"TXT (encoding: {used_encoding})"
        elif ext == ".tsv":
            df, used_encoding = try_read_csv(file_path, sep="\t")
            tipo = f"TSV (encoding: {used_encoding})"
        elif ext == ".parquet":
            df = pd.read_parquet(file_path)
            tipo = "Parquet"
        elif ext == ".json":
            try:
                df = pd.read_json(file_path, encoding="utf-8")
            except UnicodeDecodeError:
                df = pd.read_json(file_path, encoding="latin1")
            tipo = "JSON"
        elif ext == ".feather":
            df = pd.read_feather(file_path)
            tipo = "Feather"
        else:
            df, used_encoding = try_read_csv(file_path)
            tipo = f"archivo con extensión desconocida: {ext} (leído como CSV, encoding: {used_encoding})"

        print(f"\nArchivo {tipo} cargado: {file_path}\n")
        display(df.head())
        return df

    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el dataset:\n{e}")
        return None


# ---------- Carga de Excel con selector de sheet ----------

def load_excel_with_sheet_picker(file_path: str) -> tuple[pd.DataFrame | None, dict[str, pd.DataFrame] | None]:
    """
    Lee un archivo de Excel, carga todas las sheets a un diccionario,
    muestra una ventana con botones (uno por sheet) y permite elegir
    cuál usar como DataFrame principal.

    Devuelve:
        - df_selected: DataFrame de la sheet elegida
        - sheets_dict: dict {nombre_sheet: DataFrame}
    """
    try:
        xls = pd.ExcelFile(file_path, engine="openpyxl")
    except Exception as e:
        print(f"No se pudo abrir el archivo Excel:\n{e}")
        return None, None

    sheet_names = xls.sheet_names

    if not sheet_names:
        print("El archivo no tiene sheets.")
        return None, None

    # Cargar TODAS las sheets en un dict
    sheets_dict = {name: xls.parse(sheet_name=name) for name in sheet_names}

    # --- UI para elegir sheet ---
    root = tk.Tk()
    root.withdraw()  # ocultar ventana base

    selected = {"name": None}

    def select_sheet(name: str):
        selected["name"] = name
        selector.destroy()

    selector = tk.Toplevel(root)
    selector.title("Selecciona una hoja (sheet)")

    tk.Label(
        selector,
        text="Selecciona la hoja de Excel que quieres usar:"
    ).pack(padx=15, pady=(15, 10))

    # Crear un botón por cada sheet
    for name in sheet_names:
        btn = tk.Button(
            selector,
            text=name,
            width=30,
            command=lambda n=name: select_sheet(n)
        )
        btn.pack(padx=10, pady=3)

    # Esperar hasta que se cierre la ventana
    root.wait_window(selector)

    # Si cerró sin elegir nada
    if selected["name"] is None:
        print("Selección de hoja cancelada por el usuario.")
        root.destroy()
        return None, sheets_dict

    sheet_name = selected["name"]
    df_selected = sheets_dict[sheet_name]

    print(f"\nUsando sheet: {sheet_name}")
    display(df_selected.head())

    root.destroy()
    return df_selected, sheets_dict


# ---------- Selector de tipo de archivo (Excel / CSV & otros) ----------

def choose_file_type_and_load() -> tuple[pd.DataFrame | None, dict[str, pd.DataFrame] | None] | None:
    """
    Flujo completo:
    1. Popup con botones para elegir 'Excel' o 'CSV/otros'.
    2. Abre popup para seleccionar archivo.
    3. Si es Excel: lee todas las sheets y te deja escoger una.
       Si es CSV/otros: lo lee directamente a DataFrame.

    Devuelve:
        - (df_selected, sheets_dict) si es Excel
        - (df, None) si es CSV/otros
        - None si el usuario cancela o hay error
    """
    # Crear root oculto
    root = tk.Tk()
    root.withdraw()

    file_type = None  # se llenará con "Excel" o "CSV"

    def set_file_type(selection: str):
        nonlocal file_type
        file_type = selection
        selector_window.destroy()

    # Ventana para elegir tipo de archivo
    selector_window = tk.Toplevel(root)
    selector_window.title("Selecciona tipo de archivo")

    tk.Label(
        selector_window,
        text="Selecciona el tipo de archivo a cargar:"
    ).pack(padx=15, pady=(15, 5))

    btn_excel = tk.Button(
        selector_window,
        text="Excel",
        width=15,
        command=lambda: set_file_type("Excel")
    )
    btn_excel.pack(padx=10, pady=5)

    btn_csv = tk.Button(
        selector_window,
        text="CSV / Otros",
        width=15,
        command=lambda: set_file_type("CSV")
    )
    btn_csv.pack(padx=10, pady=(0, 15))

    # Esperar a que se cierre la ventana
    root.wait_window(selector_window)

    # Si cerró la ventana sin elegir nada
    if file_type is None:
        print("Carga cancelada por el usuario.")
        root.destroy()
        return None

    file_type = file_type.strip().lower()

    if file_type not in ("excel", "csv"):
        print("Opción no válida. Por favor selecciona 'Excel' o 'CSV'.")
        root.destroy()
        return None

    # Selección de archivo según el tipo
    if file_type == "excel":
        file_path = filedialog.askopenfilename(
            title="Selecciona un archivo de Excel",
            filetypes=[("Archivos de Excel", "*.xlsx *.xls")]
        )

        if not file_path:
            print("No se seleccionó ningún archivo.")
            root.destroy()
            return None

        try:
            df_selected, sheets_dict = load_excel_with_sheet_picker(file_path)
            root.destroy()
            return df_selected, sheets_dict
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo procesar el Excel:\n{e}")
            root.destroy()
            return None

    else:  # csv / otros formatos de texto
        file_path = filedialog.askopenfilename(
            title="Selecciona un archivo de datos",
            filetypes=[
                ("Archivos de texto y datos", "*.csv *.txt *.tsv *.parquet *.json *.feather"),
                ("Todos los archivos", "*.*")
            ]
        )

        if not file_path:
            print("No se seleccionó ningún archivo.")
            root.destroy()
            return None

        try:
            df = load_csv_file(file_path)
            root.destroy()
            return df, None
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el archivo:\n{e}")
            root.destroy()
            return None


# ---------- Guardar en staging (SQLite) con manejo de duplicados ----------

def save_to_staging(
    df: pd.DataFrame,
    engine,
    table_name: str = "staging_data",
    source_name: str | None = None,
    sheet_name: str | None = None
):
    """
    Guarda un DataFrame en una tabla de staging en la BD local.
    - Limpia nombres de columnas.
    - Opcional: agrega columnas source_name y sheet_name.
    - Antes de guardar, dropea duplicados sin considerar sheet_name y source_name.
    - if_exists="append" para ir acumulando cargas.
    - Popup para quitar duplicados de la base (tabla completa) después de guardar.
    """
    if df is None or df.empty:
        print("DataFrame vacío, no se guarda nada.")
        return

    df_to_save = sanitize_columns(df)

    # Metadata opcional
    if source_name is not None:
        df_to_save["source_name"] = source_name
    if sheet_name is not None:
        df_to_save["sheet_name"] = sheet_name

    # Antes de guardar, drop duplicates sin considerar source_name y sheet_name
    cols_to_check = [c for c in df_to_save.columns if c not in ("source_name", "sheet_name")]
    df_to_save = df_to_save.drop_duplicates(subset=cols_to_check, keep="first")

    # Preguntar si se quieren quitar duplicados de la tabla completa
    root = tk.Tk()
    root.withdraw()  # No mostrar ventana principal
    remove_dups = messagebox.askyesno(
        "Quitar Duplicados",
        "¿Quieres quitar duplicados en la base de datos después de guardar esta carga?"
    )
    root.destroy()

    # 1. Guardar nuevos datos (append)
    df_to_save.to_sql(
        table_name,
        engine,
        if_exists="append",
        index=False
    )

    # 2. Si usuario quiere quitar duplicados de la tabla completa:
    if remove_dups:
        df_db = pd.read_sql(f"SELECT * FROM {table_name}", engine)
        cols_for_dups = [c for c in df_db.columns if c not in ("source_name", "sheet_name")]
        before = len(df_db)
        df_db = df_db.drop_duplicates(subset=cols_for_dups, keep="first")
        after = len(df_db)

        df_db.to_sql(
            table_name,
            engine,
            if_exists="replace",
            index=False
        )
        print(f"Se han eliminado {before - after} duplicados en la tabla '{table_name}'.")
    else:
        print("No se quitaron duplicados de la base.")

    print(f"Se guardaron {len(df_to_save)} filas en la tabla '{table_name}'.")


# ---------- Pipeline completo ----------

def run_ingestion_pipeline():
    """
    Pipeline completo:
    1. Pide nombre de base de datos y crea engine (SQLite).
    2. Pide nombre de tabla.
    3. Abre UI para elegir tipo de archivo (Excel / CSV & otros).
    4. Si es Excel, UI para elegir sheet.
    5. Guarda DataFrame en la tabla indicada (con sanitización y manejo de duplicados).
    """
    # 1. Base de datos
    db_name, engine = pedir_nombre_bd_y_crear_engine()

    # 2. Tabla
    table_name = pedir_nombre_tabla(default_table="staging_data")

    # 3. Flujo de selección de archivo
    res = choose_file_type_and_load()

    if res is None:
        print("No se cargó ningún archivo. Fin del pipeline.")
        return

    df_main, sheets_dict = res

    # 4. Pide un nombre lógico para esta carga (para metadata)
    source_name = input(
        "Nombre para identificar esta carga (ej. 'ventas_oct_2025'): "
    ).strip()
    if not source_name:
        source_name = "unknown_source"

    # 5. Detectar sheet_name si vino de Excel
    sheet_name = None
    if sheets_dict is not None:
        for name, df_sheet in sheets_dict.items():
            if df_sheet.equals(df_main):
                sheet_name = name
                break

    # 6. Guardar en BD
    save_to_staging(
        df=df_main,
        engine=engine,
        table_name=table_name,
        source_name=source_name,
        sheet_name=sheet_name
    )

    print("\n✅ Pipeline de ingestión completado.\n")



