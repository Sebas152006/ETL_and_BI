# ======================================================
# INTELLIGENT ANALYSIS OF PUBLIC DATA - ADAPTIVE SCRIPT
# (Diseñado para osb_enferaccidymortlaboral.csv y datasets similares)
# ======================================================
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime
from docx import Document
from docx.shared import Inches
import os

# ---------------------------
# Config
# ---------------------------
INPUT = 'osb_enferaccidymortlaboral.csv'   # <-- ajusta si tu archivo tiene otro nombre
OUT_DIR = 'output'
FIG_DIR = os.path.join(OUT_DIR, 'graficos')
os.makedirs(FIG_DIR, exist_ok=True)

# ---------------------------
# 1) EXTRACCIÓN
# ---------------------------
print("🔁 Leyendo archivo...")
try:
    df = pd.read_csv(INPUT, sep=';', encoding='latin1')
    print("✅ Archivo cargado:", INPUT)
except FileNotFoundError:
    raise SystemExit("❌ No se encontró el archivo. Coloca el CSV en la misma carpeta o ajusta INPUT.")

# ---------------------------
# 2) TRANSFORMACIÓN (limpieza & detección)
# ---------------------------
def norm(col): 
    c = str(col).strip().lower()
    c = c.replace(' ', '_').replace('-', '_')
    for a,b in [('á','a'),('é','e'),('í','i'),('ó','o'),('ú','u'),('ñ','n')]:
        c = c.replace(a,b)
    return c

df.columns = [norm(c) for c in df.columns]
print("📋 Columnas detectadas:", list(df.columns))

# Detectar columna temporal preferida: fecha o año
fecha_col = None
for c in df.columns:
    if 'fecha' in c:
        fecha_col = c
        break
if fecha_col is None:
    for c in df.columns:
        if c in ('anio','año','ano','periodo','year'):
            fecha_col = c
            break

if fecha_col:
    if 'a' in fecha_col and ('anio' in fecha_col or fecha_col in ('año','ano','anio')):
        df['anio'] = pd.to_numeric(df[fecha_col], errors='coerce').astype('Int64')
        df['fecha'] = pd.to_datetime(df['anio'].astype(str) + '-01-01', errors='coerce')
    else:
        df['fecha'] = pd.to_datetime(df[fecha_col], errors='coerce')
else:
    df['fecha'] = pd.NaT
    print("⚠️ No detecté columna de fecha/año. Se omitirá análisis temporal mensual.")

df = df.drop_duplicates()

def try_numeric(s):
    s = s.astype(str).str.replace('.', '', regex=False)
    s = s.str.replace(',', '.', regex=False)
    s = s.str.replace(r'\s+', '', regex=True)
    return pd.to_numeric(s, errors='coerce')

maybe_numeric = []
for c in df.columns:
    sample = df[c].astype(str).head(8).tolist()
    score = sum(1 for v in sample if any(ch.isdigit() for ch in v))
    if score >= 1:
        conv = try_numeric(df[c])
        if conv.notna().sum() > 0:
            df[c] = conv
            maybe_numeric.append(c)

print("🔢 Columnas convertidas a numéricas (detectadas):", maybe_numeric)

def find_column(keywords):
    for c in df.columns:
        for k in keywords:
            if k in c:
                return c
    return None

col_heridos = find_column(['herid','heridos','personas_heridas'])
col_muertes = find_column(['muert','fallec','deces'])
col_accidentes = find_column(['accident','accidente','accidentalidad','accidentales'])
col_tipo = find_column(['tipo_accid','tipo','clase_accid','clase'])
col_localidad = find_column(['localidad','barrio','municipio','distrito'])
col_sector = find_column(['sector'])

print("🔎 Columnas clave detectadas:")
print(" - año/fecha:", fecha_col if fecha_col else 'NO')
print(" - sector:", col_sector)
print(" - tipo:", col_tipo)
print(" - localidad:", col_localidad)
print(" - accidentes:", col_accidentes)
print(" - heridos:", col_heridos)
print(" - muertes:", col_muertes)

for c in [col_accidentes, col_heridos, col_muertes]:
    if c and c in df.columns:
        df[c] = df[c].fillna(0)

if 'fecha' in df.columns and df['fecha'].notna().any():
    df['mes'] = df['fecha'].dt.month
    df['dia_semana'] = df['fecha'].dt.day_name(locale='es_ES' if 'es_ES' in plt.rcParams.get('axes.titlesize', '') else None)
    if 'anio' not in df.columns:
        df['anio'] = df['fecha'].dt.year
else:
    if 'anio' not in df.columns:
        df['anio'] = pd.NA
    df['mes'] = 1
    df['dia_semana'] = 'No disponible'

irrelevantes = [c for c in df.columns if ('id' in c and len(c) <= 5) or c.startswith('codigo_')]
df = df.drop(columns=irrelevantes, errors='ignore')

# ======================================================
# Exportar dataset limpio en dos versiones (coma y punto y coma)
# ======================================================
os.makedirs(OUT_DIR, exist_ok=True)
clean_path_coma = os.path.join(OUT_DIR, 'dataset_limpio_coma.csv')
clean_path_puntoycoma = os.path.join(OUT_DIR, 'dataset_limpio_puntoycoma.csv')

df.to_csv(clean_path_coma, index=False, sep=',', encoding='utf-8-sig')
df.to_csv(clean_path_puntoycoma, index=False, sep=';', encoding='utf-8-sig')

print("✅ Dataset limpio guardado en dos versiones:")
print(" -", clean_path_coma)
print(" -", clean_path_puntoycoma)

# ======================================================
# 3) LOAD & ANALYSIS
# ======================================================
print("📊 Generando estadísticas descriptivas...")
desc_all = df.describe(include='all').transpose()
desc_num = df.describe().transpose()
desc_all.to_csv(os.path.join(OUT_DIR, 'descripcion_general.csv'))
desc_num.to_csv(os.path.join(OUT_DIR, 'descripcion_numerica.csv'))

# Agrupaciones útiles
groupings = {}
if col_localidad and col_localidad in df.columns:
    g_loc = df.groupby(col_localidad).agg(total_registros=('fecha','count'))
    g_loc = g_loc.sort_values('total_registros', ascending=False)
    g_loc.to_csv(os.path.join(OUT_DIR, 'top_localidades.csv'))
    groupings['localidad'] = g_loc

if col_tipo and col_tipo in df.columns:
    g_tipo = df[col_tipo].value_counts().rename('conteo').reset_index().rename(columns={'index':col_tipo})
    g_tipo.to_csv(os.path.join(OUT_DIR, 'top_tipos.csv'), index=False)
    groupings['tipo'] = g_tipo

if col_sector and col_sector in df.columns:
    g_sector = df.groupby(col_sector).agg(total_registros=('fecha','count')).sort_values('total_registros', ascending=False)
    g_sector.to_csv(os.path.join(OUT_DIR, 'top_sectores.csv'))
    groupings['sector'] = g_sector

if df['anio'].notna().any():
    num_cols = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and c != 'anio' and c != 'mes']
    resumen_anual = df.groupby('anio')[num_cols].agg(['sum','mean'])
    resumen_anual.columns = ['_'.join(map(str, col)).strip() for col in resumen_anual.columns.values]
    resumen_anual = resumen_anual.reset_index()
    resumen_anual.to_csv(os.path.join(OUT_DIR, 'resumen_anual.csv'), index=False)
else:
    resumen_anual = pd.DataFrame()
    print("⚠️ No hay columna 'anio' válida para resumen anual.")

# ======================================================
# 4) VISUALIZACIONES
# ======================================================
print("📈 Generando gráficos...")

# A) Top 10 tipos o sectores
if col_tipo and col_tipo in df.columns and not df[col_tipo].isna().all():
    top10 = df[col_tipo].value_counts().head(10)
    plt.figure(figsize=(10,6))
    sns.barplot(x=top10.values, y=top10.index)
    plt.title('Top 10 - Tipos de accidente')
    plt.xlabel('Conteo')
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, 'top10_tipos_accidente.png'))
    plt.close()
elif 'sector_economico' in df.columns:
    top10 = df['sector_economico'].value_counts().head(10)
    plt.figure(figsize=(10,6))
    sns.barplot(x=top10.values, y=top10.index)
    plt.title('Top 10 - Sectores con más registros')
    plt.xlabel('Conteo')
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, 'top10_sectores.png'))
    plt.close()

# B) Evolución temporal
if 'fecha' in df.columns and df['fecha'].notna().any() and df['fecha'].dt.month.nunique() > 1:
    evo_mes = df.groupby(df['fecha'].dt.to_period('M')).size().reset_index(name='total')
    evo_mes['periodo'] = evo_mes['fecha'].dt.to_timestamp()
    plt.figure(figsize=(10,6))
    plt.plot(evo_mes['periodo'], evo_mes['total'], marker='o')
    plt.title('Evolución mensual de registros')
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, 'evolucion_mensual.png'))
    plt.close()
elif not resumen_anual.empty:
    plt.figure(figsize=(10,6))
    cols_sum = [c for c in resumen_anual.columns if c.endswith('_sum')]
    if not cols_sum:
        annual_count = df.groupby('anio').size()
        plt.plot(annual_count.index, annual_count.values, marker='o')
        plt.title('Evolución anual - Conteo de registros')
    else:
        for c in cols_sum[:3]:
            plt.plot(resumen_anual['anio'], resumen_anual[c], marker='o', label=c.replace('_sum',''))
        plt.legend()
        plt.title('Evolución anual de indicadores (sumatorias)')
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, 'evolucion_anual.png'))
    plt.close()

# C) Heatmap
num_cols = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and df[c].notna().sum() > 0]
if len(num_cols) > 1:
    plt.figure(figsize=(10,8))
    sns.heatmap(df[num_cols].corr(), annot=True, cmap='coolwarm', fmt='.2f')
    plt.title('Heatmap de correlaciones')
    plt.tight_layout()
    plt.savefig(os.path.join(FIG_DIR, 'heatmap_correlacion.png'))
    plt.close()

print("✅ Gráficos guardados en:", FIG_DIR)

# ======================================================
# 5) INFORME AUTOMÁTICO
# ======================================================
def generar_informe_word():
    doc = Document()
    doc.add_heading('Informe: Análisis ETL - Accidentabilidad / Salud Laboral', 0)
    doc.add_paragraph(f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    doc.add_paragraph("Resumen del proceso ETL y hallazgos principales.")

    doc.add_heading('1. Columnas detectadas', level=1)
    for c in df.columns:
        doc.add_paragraph(f" - {c}", style='List Bullet')

    doc.add_heading('2. Visualizaciones', level=1)
    for fname in sorted(os.listdir(FIG_DIR)):
        ruta = os.path.join(FIG_DIR, fname)
        doc.add_paragraph(fname.replace('_',' ').replace('.png','').capitalize())
        try:
            doc.add_picture(ruta, width=Inches(5.5))
        except Exception:
            doc.add_paragraph("(No se pudo insertar la imagen)")

    out_docx = os.path.join(OUT_DIR, 'informe_accidentalidad.docx')
    doc.save(out_docx)
    print("📄 Informe Word generado en:", out_docx)

generar_informe_word()

# ======================================================
# FINAL
# ======================================================
print("\n=== ARCHIVOS GENERADOS ===")
for f in sorted(os.listdir(OUT_DIR)):
    print("-", os.path.join(OUT_DIR, f))
print("\n✅ Proceso ETL y análisis finalizado.")
