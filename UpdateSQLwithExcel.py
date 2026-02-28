import os
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from sqlalchemy import create_engine, text

# Creado por:
# Luis Fernando Monjaraz Briseño

""" Nota: Replaza o continua con la tabla correcta """
""" Originalmente se llamaba "Actualizador de demanda" """

# ===========================
# CONFIGURACIÓN DE CONEXIÓN
# ===========================



SERVER = ""
DATABASE = ""
UID = ""
PWD = ""
DRIVER = "ODBC Driver 17 for SQL Server"

CONNECTION_STRING = f"mssql+pyodbc:///?odbc_connect=DRIVER={{{DRIVER}}};SERVER={SERVER};DATABASE={DATABASE};UID={UID};PWD={PWD}"

# ===========================
# COLUMNAS
# ===========================
REQUIRED_COLS = ["Part", "Part_Description", "Quantity", "Start_Date", "Part_Type", "Part_Planner_Code"]
DATE_COLS = ["UpdateDate1", "UpdateDate2", "UpdateDate3", "UpdateDate4"]

# ===========================
# FUNCIONES AUXILIARES
# ===========================
def seleccionar_excel():
    root = tk.Tk()
    root.withdraw()
    file_path = filedialog.askopenfilename(
        title="Selecciona el archivo Excel",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    print(f"[DEBUG] Archivo seleccionado: {file_path}")
    return file_path

def normalizar_columnas(df):
    print("[DEBUG] Normalizando columnas del Excel...")
    df.columns = [col.strip().replace(" ", "_") for col in df.columns]
    mapping = {f"Column{i}": f"UpdateDate{i-4}" for i in range(5, 9) if f"Column{i}" in df.columns}
    df = df.rename(columns=mapping)
    for d in DATE_COLS:
        if d not in df.columns:
            df[d] = pd.NaT
    print(f"[DEBUG] Columnas finales: {list(df.columns)}")
    return df

def validar_columnas(df):
    faltantes = [c for c in REQUIRED_COLS if c not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas obligatorias: {faltantes}")
    print("[DEBUG] Todas las columnas requeridas están presentes.")
    return df

def normalizar_fechas(df):
    print("[DEBUG] Normalizando formatos de fecha...")
    df["Start_Date"] = pd.to_datetime(df["Start_Date"], errors="coerce").dt.date
    for c in DATE_COLS:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce").dt.date
        else:
            df[c] = pd.NaT
    return df

def leer_tabla_sql(engine):
    print("[DEBUG] Leyendo datos desde SQL...")
    query = """
        SELECT Part, Part_Description, Quantity, Start_Date,
               UpdateDate1, UpdateDate2, UpdateDate3, UpdateDate4,
               Part_Type, Part_Planner_Code
        FROM ...
    """
    df = pd.read_sql_query(query, engine)
    print(f"[DEBUG] Registros obtenidos desde SQL: {len(df)}")
    return normalizar_fechas(df)

# ===========================
# PROCESO PRINCIPAL
# ===========================
def main():
    print("[DEBUG] Iniciando proceso principal...")
    engine = create_engine(CONNECTION_STRING)
    excel_path = seleccionar_excel()
    if not excel_path:
        print("[ERROR] No seleccionaste un archivo Excel.")
        return

    print("[DEBUG] Cargando Excel...")
    df_excel = pd.read_excel(excel_path, engine="openpyxl")
    print(f"[DEBUG] Registros leídos desde Excel: {len(df_excel)}")

    df_excel = normalizar_columnas(df_excel)
    df_excel = validar_columnas(df_excel)
    df_excel = normalizar_fechas(df_excel)

    df_sql = leer_tabla_sql(engine)

    # --------------------------
    # Merge Excel + SQL
    # --------------------------
    print("[DEBUG] Realizando merge entre Excel y SQL...")
    df_merged = df_excel.merge(df_sql, on=["Part", "Start_Date"], how="outer", suffixes=("_new", "_old"))
    print(f"[DEBUG] Total filas tras merge: {len(df_merged)}")

    # Fecha actual con tipo datetime
    today = pd.to_datetime(datetime.now().date())

    # --------------------------
    # Detectar nuevas filas
    # --------------------------
    df_merged["is_new"] = df_merged["Quantity_old"].isna()
    print(f"[DEBUG] Nuevos registros detectados: {df_merged['is_new'].sum()}")

    # --------------------------
    # Detectar modificaciones reales
    # --------------------------
    print("[DEBUG] Comparando registros modificados...")
    cols_to_check = ["Quantity", "Part_Description", "Part_Type", "Part_Planner_Code"]
    df_merged["is_modified"] = False
    mask_existing = ~df_merged["is_new"]
    for col in cols_to_check:
        col_new = f"{col}_new"
        col_old = f"{col}_old"
        cambios = (df_merged.loc[mask_existing, col_new] != df_merged.loc[mask_existing, col_old]).sum()
        print(f"[DEBUG] Cambios detectados en {col}: {cambios}")
        df_merged.loc[mask_existing, "is_modified"] |= (
            df_merged.loc[mask_existing, col_new] != df_merged.loc[mask_existing, col_old]
        )

    total_modificados = df_merged["is_modified"].sum()
    print(f"[DEBUG] Total registros modificados: {total_modificados}")

    # --------------------------
    # Inicializar UpdateDate en NaT
    # --------------------------
    for i in range(1, 5):
        df_merged[f"UpdateDate{i}"] = pd.NaT

    # --------------------------
    # Solo actualizar UpdateDate si hay cambios reales
    # --------------------------
    print("[DEBUG] Asignando fechas de actualización...")
    df_merged.loc[df_merged["is_new"], "UpdateDate1"] = today
    df_merged.loc[df_merged["is_modified"], "UpdateDate1"] = today
    df_merged.loc[df_merged["is_modified"], "UpdateDate2"] = df_merged.loc[df_merged["is_modified"], "UpdateDate1_old"]
    df_merged.loc[df_merged["is_modified"], "UpdateDate3"] = df_merged.loc[df_merged["is_modified"], "UpdateDate2_old"]
    df_merged.loc[df_merged["is_modified"], "UpdateDate4"] = df_merged.loc[df_merged["is_modified"], "UpdateDate3_old"]

    # --------------------------
    # Llenar columnas finales
    # --------------------------
    print("[DEBUG] Combinando columnas finales...")
    df_merged["Quantity"] = df_merged.apply(
        lambda row: row["Quantity_new"] if pd.notna(row["Quantity_new"]) else row["Quantity_old"], axis=1
    )
    for col in ["Part_Description", "Part_Type", "Part_Planner_Code"]:
        df_merged[col] = df_merged.apply(
            lambda row: row[f"{col}_new"] if pd.notna(row[f"{col}_new"]) else row[f"{col}_old"], axis=1
        )

    df_sql_final = df_merged[[
        "Part", "Part_Description", "Quantity", "Start_Date",
        "UpdateDate1", "UpdateDate2", "UpdateDate3", "UpdateDate4",
        "Part_Type", "Part_Planner_Code"
    ]].copy()

    # --------------------------
    # Guardar evidencia solo de cambios
    # --------------------------
    df_changes = df_merged[df_merged["is_new"] | df_merged["is_modified"]]
    if not df_changes.empty:
        file_evid = f"Evidencia_Modificaciones_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        df_changes.to_excel(file_evid, index=False)
        print(f"[DEBUG] Evidencia guardada en: {file_evid}")
    else:
        print("[DEBUG] No se detectaron cambios para guardar evidencia.")

    # --------------------------
    # TRUNCATE + INSERT
    # --------------------------
    print("[DEBUG] Actualizando base de datos...")
    with engine.begin() as conn:
        conn.execute(text("TRUNCATE TABLE ..."))
        df_sql_final.to_sql("...", conn, if_exists="append", index=False)
    print("[DEBUG] Proceso completado correctamente ")

if __name__ == "__main__":
    main()
