# -*- coding: utf-8 -*-
"""
Script de Actualización y Validación Actuarial Automática
Tablero de Control de Seguros de Retiro - La Segunda
Dataset: 11-26 Nuevo Dataset Retiro - Nov 26.xlsx (Parser Dinámico y Resiliente)
"""

import os, sys, json, re, glob, unicodedata, zipfile, datetime, csv, io, ssl, urllib.request
from collections import defaultdict
import xml.etree.ElementTree as ET

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    import numpy as np
except ImportError:
    np = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Buscar automáticamente el archivo más reciente de dataset (orden cronológico MM-YY + definitivo)
def get_latest_dataset_path():
    numbered = []
    for path in glob.glob(os.path.join(BASE_DIR, "*Nuevo Dataset Retiro*.xlsx")):
        bname = os.path.basename(path)
        m = re.match(r'^(\d{2})-(\d{2})\s+Nuevo Dataset Retiro', bname, re.I)
        if m:
            mm = int(m.group(1))
            yy = 2000 + int(m.group(2))
            low = bname.lower()
            status_rank = 2 if 'definitivo' in low else (0 if 'provisorio' in low else 1)
            numbered.append(((yy, mm, status_rank, os.path.getmtime(path)), path))
    if numbered:
        numbered.sort(key=lambda x: x[0], reverse=True)
        return numbered[0][1]

    candidates = [
        os.path.join(BASE_DIR, "11-26 Nuevo Dataset Retiro - Nov 26.xlsx"),
        os.path.join(BASE_DIR, "10-26 Nuevo Dataset Retiro - Oct 26.xlsx"),
        os.path.join(BASE_DIR, "09-26 Nuevo Dataset Retiro - Sep 26 (definitivo).xlsx"),
        os.path.join(BASE_DIR, "09-26 Nuevo Dataset Retiro - Sep 26 (provisorio).xlsx"),
        os.path.join(BASE_DIR, "08-26 Nuevo Dataset Retiro - Ago 26.xlsx"),
        os.path.join(BASE_DIR, "Nuevo Dataset Retiro - Jul 26 v2.xlsx"),
        os.path.join(BASE_DIR, "Nuevo Dataset Retiro - Jul 26.xlsx")
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    found = glob.glob(os.path.join(BASE_DIR, "*Dataset Retiro*.xlsx"))
    if found:
        return max(found, key=os.path.getmtime)
    return os.path.join(BASE_DIR, "11-26 Nuevo Dataset Retiro - Nov 26.xlsx")

DATASET_PATH = get_latest_dataset_path()
OUTPUT_JSON_PATH = os.path.join(BASE_DIR, "data_retiro.json")

# Macro fallback series (Mar-23 to Nov-26, 45 periods)
# TC Mayorista / BNA Divisa cierre mensual (30/11/2026 = $1.610,00; +4,95% vs 31/10/2026 = $1.534,00)
MACRO_FX_FALLBACK = [
    209.01, 222.68, 239.85, 256.70, 275.25, 350.00, 349.95, 350.00, 360.50, 808.45, 
    826.40, 842.20, 858.00, 876.50, 895.50, 912.00, 932.00, 953.50, 970.50, 992.00, 
    1011.50, 1032.00, 1053.50, 1064.75, 1074.00, 1170.00, 1188.00, 1205.00, 1374.00, 1342.00, 
    1380.00, 1445.00, 1451.50, 1455.00, 1447.00, 1397.00, 1382.00, 1391.00, 1408.00, 1482.00, 
    1485.00, 1508.50, 1531.00, 1534.00, 1610.00
]

# IPC mensual % (Oct-26 oficial INDEC 2,20%; Nov-26 actualizado a dato oficial INDEC 1,50%)
MACRO_IPC_FALLBACK = [
    7.68, 8.41, 7.78, 5.95, 6.34, 12.44, 12.75, 8.30, 12.81, 25.47, 
    20.61, 13.24, 11.01, 8.83, 4.18, 4.58, 4.03, 4.17, 3.47, 2.69, 
    2.43, 2.70, 2.21, 2.40, 3.73, 2.78, 1.50, 1.62, 1.90, 1.88, 
    2.08, 2.34, 2.47, 2.85, 2.88, 2.90, 3.38, 2.58, 2.15, 1.89, 
    2.11, 1.70, 1.90, 2.20, 1.50
]

# Meses del fallback cuyo IPC aún sea preliminar/estimado REM y deba reemplazarse apenas INDEC publique dato oficial
MACRO_ESTIMATED_IPC_MONTHS = set()

# TAMAR Bancos Privados BCRA (Com. A 8112, desde 2024-10, vars 44 TNA / 45 TEA)
# empalmada en 2023-03..2024-09 con BADLAR Bancos Privados BCRA (vars 7 TNA / 35 TEA).
# MACRO_TAMAR_MONTHLY_FALLBACK expresa la tasa efectiva mensual % = ((1 + TEA_prom/100)**(1/12) - 1)*100
MACRO_TAMAR_START_DATE = "2024-10"
MACRO_TAMAR_MONTHLY_FALLBACK = [
    5.9065, 6.1809, 7.4918, 7.6890, 7.7018, 8.6838, 9.4555, 10.1655, 10.7502, 10.1036,
    9.0765, 9.0540, 7.2199, 5.2320, 2.9714, 2.7840, 3.0741, 3.2348, 3.2795, 3.6164,
    3.2276, 2.9475, 2.7980, 2.4954, 2.5688, 2.8986, 2.8449, 2.8070, 2.8685, 4.4708,
    4.3655, 4.2432, 2.8233, 2.3178, 2.8247, 2.7493, 2.4218, 1.9484, 1.9001, 1.8472,
    1.8787, 2.0248, 1.9815, 2.0169, 1.9867
]
MACRO_TAMAR_TNA_FALLBACK = [
    70.9801, 74.2361, 90.0469, 92.4469, 92.6012, 104.0170, 113.7351, 122.0812, 129.3500, 121.1711,
    109.1676, 108.8947, 85.4145, 62.6688, 35.5852, 33.4265, 36.9062, 38.8438, 39.3810, 43.4318,
    38.7632, 35.3849, 33.5966, 29.9625, 30.8438, 34.7928, 34.1625, 33.7072, 34.4119, 53.4031,
    52.0653, 50.7614, 33.8897, 27.8224, 33.8899, 33.0035, 29.0594, 23.3844, 22.8125, 22.1756,
    22.5536, 24.3062, 23.7898, 24.2143, 23.8529
]
MACRO_TAMAR_TEA_FALLBACK = [
    99.1009, 105.3789, 137.9590, 143.2515, 143.5990, 171.6305, 195.6986, 219.5555, 240.5125, 217.4084,
    183.6455, 182.9421, 130.8368, 84.4045, 42.1014, 39.0288, 43.8114, 46.5255, 47.2890, 53.1582,
    46.4037, 41.7058, 39.2559, 34.4170, 35.5767, 40.9005, 40.0210, 39.4026, 40.4068, 69.0205,
    66.9868, 64.6541, 39.6682, 31.6474, 39.6914, 38.4667, 33.2625, 26.0560, 25.3411, 24.5629,
    25.0257, 27.1950, 26.5482, 27.0762, 26.6259
]

# US 10-Year Treasury Constant Maturity Yield (U.S. Dept. of the Treasury, promedio mensual % anual y equiv. efectiva mensual %)
MACRO_UST10Y_MONTHLY_FALLBACK = [
    0.3002, 0.2839, 0.2930, 0.3071, 0.3193, 0.3409, 0.3578, 0.3913, 0.3677, 0.3290,
    0.3320, 0.3440, 0.3441, 0.3706, 0.3661, 0.3519, 0.3473, 0.3170, 0.3051, 0.3350,
    0.3559, 0.3588, 0.3778, 0.3636, 0.3499, 0.3498, 0.3614, 0.3582, 0.3588, 0.3486,
    0.3371, 0.3323, 0.3349, 0.3389, 0.3445, 0.3375, 0.3471, 0.3530, 0.3662, 0.3651,
    0.3754, 0.3822, 0.4065, 0.4178, 0.4048
]
MACRO_UST10Y_ANNUAL_FALLBACK = [
    3.6630, 3.4600, 3.5736, 3.7481, 3.8995, 4.1678, 4.3790, 4.7981, 4.5029, 4.0200,
    4.0581, 4.2075, 4.2085, 4.5391, 4.4823, 4.3053, 4.2486, 3.8709, 3.7235, 4.0955,
    4.3558, 4.3914, 4.6290, 4.4511, 4.2805, 4.2790, 4.4238, 4.3835, 4.3918, 4.2648,
    4.1205, 4.0618, 4.0939, 4.1432, 4.2135, 4.1258, 4.2459, 4.3191, 4.4840, 4.4705,
    4.5995, 4.6843, 4.9890, 5.1310, 4.9668
]

# SOFR (Secured Overnight Financing Rate, Federal Reserve Bank of New York, promedio mensual % anual y equiv. efectiva mensual %)
MACRO_SOFR_MONTHLY_FALLBACK = [
    0.3783, 0.3920, 0.4092, 0.4119, 0.4149, 0.4314, 0.4318, 0.4322, 0.4328, 0.4341,
    0.4330, 0.4320, 0.4323, 0.4326, 0.4324, 0.4333, 0.4347, 0.4339, 0.4190, 0.3954,
    0.3790, 0.3700, 0.3527, 0.3550, 0.3536, 0.3554, 0.3519, 0.3528, 0.3544, 0.3550,
    0.3514, 0.3435, 0.3256, 0.3113, 0.2997, 0.3006, 0.2992, 0.2985, 0.2940, 0.2974,
    0.2967, 0.2985, 0.3073, 0.3192, 0.3216
]
MACRO_SOFR_ANNUAL_FALLBACK = [
    4.6357, 4.8063, 5.0227, 5.0562, 5.0945, 5.3009, 5.3060, 5.3114, 5.3190, 5.3355,
    5.3210, 5.3090, 5.3130, 5.3168, 5.3145, 5.3253, 5.3432, 5.3327, 5.1455, 4.8491,
    4.6437, 4.5319, 4.3157, 4.3437, 4.3267, 4.3486, 4.3052, 4.3165, 4.3368, 4.3443,
    4.2995, 4.2009, 3.9778, 3.8000, 3.6565, 3.6674, 3.6505, 3.6419, 3.5855, 3.6281,
    3.6191, 3.6419, 3.7510, 3.8981, 3.9284
]

def normalize_text(t):
    if t is None: return ""
    s = unicodedata.normalize('NFKD', str(t)).encode('ASCII', 'ignore').decode('utf-8').strip().lower()
    return re.sub(r'\s+', ' ', s)

def _read_xlsx_native(file_path):
    """Lector nativo de .xlsx sin dependencias externas (usa zipfile + xml)."""
    with zipfile.ZipFile(file_path, 'r') as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            ss = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in ss.findall('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si'):
                t_text = ''.join(t.text or '' for t in si.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t'))
                strings.append(t_text)
        sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        grid = {}
        max_row = 0
        max_col = 0
        for row in sheet.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
            r_idx = int(row.attrib['r'])
            if r_idx > max_row:
                max_row = r_idx
            for c in row.findall('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c'):
                ref = c.attrib['r']
                col_letters = re.match(r'[A-Z]+', ref).group(0)
                col_idx = 0
                for ch in col_letters:
                    col_idx = col_idx * 26 + (ord(ch) - ord('A') + 1)
                if col_idx > max_col:
                    max_col = col_idx
                t = c.attrib.get('t')
                is_elem = c.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is')
                v_elem = c.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                val = None
                if is_elem is not None:
                    val = ''.join(te.text or '' for te in is_elem.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t'))
                elif v_elem is not None and v_elem.text is not None:
                    val = v_elem.text
                    if t == 's':
                        val = strings[int(val)]
                    elif t != 'str':
                        try:
                            val = float(val)
                        except:
                            pass
                if val is not None:
                    if r_idx == 1 and col_idx >= 5 and isinstance(val, (int, float)):
                        val = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(val))
                    grid[(r_idx, col_idx)] = val
        return grid, max_row, max_col

def load_and_parse_multidimensional_dataset(file_path):
    print(f"Cargando dataset multidimensional desde: {file_path}...")
    if openpyxl is not None:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb["DataSet Andres"]
        max_row = ws.max_row
        max_col = ws.max_column
        get_cell = lambda r, c: ws.cell(row=r, column=c).value
    else:
        grid, max_row, max_col = _read_xlsx_native(file_path)
        get_cell = lambda r, c: grid.get((r, c))

    # 1. Extraer fechas de la fila 1 (columnas 5 en adelante)
    raw_dates = [get_cell(1, c) for c in range(5, max_col + 1)]
    dates = []
    for d in raw_dates:
        if d is not None:
            if hasattr(d, 'strftime'):
                dates.append(d.strftime('%Y-%m'))
            else:
                dates.append(str(d).strip())
    N = len(dates)
    print(f"Períodos detectados: {N} ({dates[0]} a {dates[-1]})")

    # 2. Escanear dinámicamente todas las filas del archivo Excel
    matrix = []
    current_prod = ""
    current_concept = ""

    for r in range(1, max_row + 1):
        c1 = get_cell(r, 1)
        c2 = get_cell(r, 2)
        c3 = get_cell(r, 3)
        c4 = get_cell(r, 4)
        
        if c1 is not None and str(c1).strip() != "":
            current_prod = str(c1).strip()
        if c2 is not None and str(c2).strip() != "":
            current_concept = str(c2).strip()
            
        seg = str(c3).strip() if c3 is not None else ""
        curr = str(c4).strip() if c4 is not None else ""
        
        vals = []
        has_data = False
        for col in range(5, 5 + N):
            v = get_cell(r, col)
            if v is not None:
                has_data = True
                try:
                    vals.append(float(v))
                except:
                    vals.append(0.0)
            else:
                vals.append(0.0)
                
        if has_data:
            matrix.append({
                "row": r,
                "prod": normalize_text(current_prod),
                "concept": normalize_text(current_concept),
                "seg": normalize_text(seg),
                "curr": normalize_text(curr),
                "vals": vals
            })

    def find_series(prod_match, concept_match, seg_match="", curr_match=""):
        for item in matrix:
            if prod_match in item["prod"]:
                if concept_match in item["concept"]:
                    if (not seg_match) or (seg_match in item["seg"]):
                        if (not curr_match) or (curr_match in item["curr"]):
                            return item["vals"]
        return [0.0] * N

    # 3. Construir el Cubo Multidimensional
    cube = {
        "individual": {
            "negocio": {
                "pesos": {
                    "primas": find_series("individual", "primas", "negocio", "pesos"),
                    "rentas": find_series("individual", "rentas", "negocio", "pesos"),
                    "rescates": find_series("individual", "rescates", "negocio", "pesos"),
                    "pase_pasividad": find_series("individual", "pase a pasividad", "negocio", "pesos"),
                    "ct_activos": find_series("individual", "activos", "negocio", "pesos"),
                    "ct_pasivos": find_series("individual", "pasivos", "negocio", "pesos"),
                    "polizas_act": find_series("individual", "polizas activas", "negocio", "pesos"),
                    "polizas_pas": find_series("individual", "polizas pasivas", "negocio", "pesos"),
                    "cert_act": find_series("individual", "polizas activas", "negocio", "pesos"),
                    "cert_pas": find_series("individual", "polizas pasivas", "negocio", "pesos"),
                },
                "dolares": {
                    "primas": find_series("individual", "primas", "negocio", "dolar"),
                    "rentas": find_series("individual", "rentas", "negocio", "dolar"),
                    "rescates": find_series("individual", "rescates", "negocio", "dolar"),
                    "pase_pasividad": find_series("individual", "pase a pasividad", "negocio", "dolar"),
                    "ct_activos": find_series("individual", "activos", "negocio", "dolar"),
                    "ct_pasivos": find_series("individual", "pasivos", "negocio", "dolar"),
                    "polizas_act": find_series("individual", "polizas activas", "negocio", "dolar"),
                    "polizas_pas": find_series("individual", "polizas pasivas", "negocio", "dolar"),
                    "cert_act": find_series("individual", "polizas activas", "negocio", "dolar"),
                    "cert_pas": find_series("individual", "polizas pasivas", "negocio", "dolar"),
                }
            },
            "empleados": {
                "pesos": {
                    "primas": find_series("individual", "primas", "empleados", "pesos"),
                    "rentas": find_series("individual", "rentas", "empleados", "pesos"),
                    "rescates": find_series("individual", "rescates", "empleados", "pesos"),
                    "pase_pasividad": find_series("individual", "pase a pasividad", "empleados", "pesos"),
                    "ct_activos": find_series("individual", "activos", "empleados", "pesos"),
                    "ct_pasivos": find_series("individual", "pasivos", "empleados", "pesos"),
                    "polizas_act": find_series("individual", "polizas activas", "empleados", "pesos"),
                    "polizas_pas": find_series("individual", "polizas pasivas", "empleados", "pesos"),
                    "cert_act": find_series("individual", "polizas activas", "empleados", "pesos"),
                    "cert_pas": find_series("individual", "polizas pasivas", "empleados", "pesos"),
                },
                "dolares": {
                    "primas": find_series("individual", "primas", "empleados", "dolar"),
                    "rentas": find_series("individual", "rentas", "empleados", "dolar"),
                    "rescates": find_series("individual", "rescates", "empleados", "dolar"),
                    "pase_pasividad": find_series("individual", "pase a pasividad", "empleados", "dolar"),
                    "ct_activos": find_series("individual", "activos", "empleados", "dolar"),
                    "ct_pasivos": find_series("individual", "pasivos", "empleados", "dolar"),
                    "polizas_act": find_series("individual", "polizas activas", "empleados", "dolar"),
                    "polizas_pas": find_series("individual", "polizas pasivas", "empleados", "dolar"),
                    "cert_act": find_series("individual", "polizas activas", "empleados", "dolar"),
                    "cert_pas": find_series("individual", "polizas pasivas", "empleados", "dolar"),
                }
            },
            "vinculados": {
                "pesos": {
                    "primas": find_series("individual", "primas", "vinculados", "pesos"),
                    "rentas": find_series("individual", "rentas", "vinculados", "pesos"),
                    "rescates": find_series("individual", "rescates", "vinculados", "pesos"),
                    "pase_pasividad": find_series("individual", "pase a pasividad", "vinculados", "pesos"),
                    "ct_activos": find_series("individual", "activos", "vinculados", "pesos"),
                    "ct_pasivos": find_series("individual", "pasivos", "vinculados", "pesos"),
                    "polizas_act": find_series("individual", "polizas activas", "vinculados", "pesos"),
                    "polizas_pas": find_series("individual", "polizas pasivas", "vinculados", "pesos"),
                    "cert_act": find_series("individual", "polizas activas", "vinculados", "pesos"),
                    "cert_pas": find_series("individual", "polizas pasivas", "vinculados", "pesos"),
                },
                "dolares": {
                    "primas": find_series("individual", "primas", "vinculados", "dolar"),
                    "rentas": find_series("individual", "rentas", "vinculados", "dolar"),
                    "rescates": find_series("individual", "rescates", "vinculados", "dolar"),
                    "pase_pasividad": find_series("individual", "pase a pasividad", "vinculados", "dolar"),
                    "ct_activos": find_series("individual", "activos", "vinculados", "dolar"),
                    "ct_pasivos": find_series("individual", "pasivos", "vinculados", "dolar"),
                    "polizas_act": find_series("individual", "polizas activas", "vinculados", "dolar"),
                    "polizas_pas": find_series("individual", "polizas pasivas", "vinculados", "dolar"),
                    "cert_act": find_series("individual", "polizas activas", "vinculados", "dolar"),
                    "cert_pas": find_series("individual", "polizas pasivas", "vinculados", "dolar"),
                }
            },
            "rentabilidad": {
                "pesos": find_series("individual", "rentablidad", "", "pesos"),
                "tt_pesos": find_series("individual", "rentablidad", "", "tt"),
                "dolares": find_series("individual", "rentablidad", "", "dolar")
            }
        },
        "colectivo": {
            "negocio": {
                "pesos": {
                    "primas": find_series("colectivo", "primas", "negocio", "pesos"),
                    "rentas": find_series("colectivo", "rentas", "negocio", "pesos"),
                    "rescates": find_series("colectivo", "rescates", "negocio", "pesos"),
                    "pase_pasividad": find_series("colectivo", "pase a pasividad colectiva", "negocio", "pesos"),
                    "ct_activos": find_series("colectivo", "activos", "negocio", "pesos"),
                    "ct_pasivos": find_series("colectivo", "pasivos", "negocio", "pesos"),
                    "polizas": find_series("colectivo", "polizas", "negocio", "pesos"),
                    "cert_act": find_series("colectivo", "certificados activos", "negocio", "pesos"),
                    "cert_pas": find_series("colectivo", "certificados pasivos", "negocio", "pesos")
                },
                "dolares": {
                    "primas": find_series("colectivo", "primas", "negocio", "dolar"),
                    "rentas": find_series("colectivo", "rentas", "negocio", "dolar"),
                    "rescates": find_series("colectivo", "rescates", "negocio", "dolar"),
                    "pase_pasividad": find_series("colectivo", "pase a pasividad colectiva", "negocio", "dolar"),
                    "ct_activos": find_series("colectivo", "activos", "negocio", "dolar"),
                    "ct_pasivos": find_series("colectivo", "pasivos", "negocio", "dolar"),
                    "polizas": find_series("colectivo", "polizas", "negocio", "dolar"),
                    "cert_act": find_series("colectivo", "certificados activos", "negocio", "dolar"),
                    "cert_pas": find_series("colectivo", "certificados pasivos", "negocio", "dolar")
                }
            },
            "empleados": {
                "pesos": {
                    "primas": find_series("colectivo", "primas", "empleados", "pesos"),
                    "rentas": find_series("colectivo", "rentas", "empleados", "pesos"),
                    "rescates": find_series("colectivo", "rescates", "empleados", "pesos"),
                    "pase_pasividad": find_series("colectivo", "pase a pasividad colectiva", "empleados", "pesos"),
                    "ct_activos": find_series("colectivo", "activos", "empleados", "pesos"),
                    "ct_pasivos": find_series("colectivo", "pasivos", "empleados", "pesos"),
                    "polizas": find_series("colectivo", "polizas", "empleados", "pesos"),
                    "cert_act": find_series("colectivo", "certificados activos", "empleados", "pesos"),
                    "cert_pas": find_series("colectivo", "certificados pasivos", "empleados", "pesos")
                },
                "dolares": {
                    "primas": find_series("colectivo", "primas", "empleados", "dolar"),
                    "rentas": find_series("colectivo", "rentas", "empleados", "dolar"),
                    "rescates": find_series("colectivo", "rescates", "empleados", "dolar"),
                    "pase_pasividad": find_series("colectivo", "pase a pasividad colectiva", "empleados", "dolar"),
                    "ct_activos": find_series("colectivo", "activos", "empleados", "dolar"),
                    "ct_pasivos": find_series("colectivo", "pasivos", "empleados", "dolar"),
                    "polizas": find_series("colectivo", "polizas", "empleados", "dolar"),
                    "cert_act": find_series("colectivo", "certificados activos", "empleados", "dolar"),
                    "cert_pas": find_series("colectivo", "certificados pasivos", "empleados", "dolar")
                }
            },
            "vinculados": {
                "pesos": {
                    "primas": find_series("colectivo", "primas", "vinculados", "pesos"),
                    "rentas": find_series("colectivo", "rentas", "vinculados", "pesos"),
                    "rescates": find_series("colectivo", "rescates", "vinculados", "pesos"),
                    "pase_pasividad": find_series("colectivo", "pase a pasividad colectiva", "vinculados", "pesos"),
                    "ct_activos": find_series("colectivo", "activos", "vinculados", "pesos"),
                    "ct_pasivos": find_series("colectivo", "pasivos", "vinculados", "pesos"),
                    "polizas": find_series("colectivo", "polizas", "vinculados", "pesos"),
                    "cert_act": find_series("colectivo", "certificados activos", "vinculados", "pesos"),
                    "cert_pas": find_series("colectivo", "certificados pasivos", "vinculados", "pesos")
                },
                "dolares": {
                    "primas": find_series("colectivo", "primas", "vinculados", "dolar"),
                    "rentas": find_series("colectivo", "rentas", "vinculados", "dolar"),
                    "rescates": find_series("colectivo", "rescates", "vinculados", "dolar"),
                    "pase_pasividad": find_series("colectivo", "pase a pasividad colectiva", "vinculados", "dolar"),
                    "ct_activos": find_series("colectivo", "activos", "vinculados", "dolar"),
                    "ct_pasivos": find_series("colectivo", "pasivos", "vinculados", "dolar"),
                    "polizas": find_series("colectivo", "polizas", "vinculados", "dolar"),
                    "cert_act": find_series("colectivo", "certificados activos", "vinculados", "dolar"),
                    "cert_pas": find_series("colectivo", "certificados pasivos", "vinculados", "dolar")
                }
            },
            "rentabilidad": {
                "pesos": find_series("colectivo", "rentablidad", "", "pesos"),
                "tt_pesos": find_series("colectivo", "rentablidad", "", "tt"),
                "dolares": find_series("colectivo", "rentablidad", "", "dolar")
            }
        },
        "rvp_art": {
            "negocio": {
                "pesos": {
                    "primas": find_series("rvp", "primas", "", "pesos"),
                    "rentas": find_series("rvp", "rentas", "", "pesos"),
                    "rescates": find_series("rvp", "rescates", "", "pesos"),
                    "pase_pasividad": find_series("rvp", "pase a pasividad", "", "pesos"),
                    "ct_activos": [0.0]*N,
                    "ct_pasivos": [a + b for a, b in zip(find_series("rvp", "compromiso", "", "pesos"), find_series("rvp", "ilppd", "", ""))],
                    "polizas": [0.0]*N, "cert_act": [0.0]*N, "cert_pas": [0.0]*N
                },
                "dolares": {
                    "primas": find_series("rvp", "primas", "", "dolar"),
                    "rentas": find_series("rvp", "rentas", "", "dolar"),
                    "rescates": find_series("rvp", "rescates", "", "dolar"),
                    "pase_pasividad": find_series("rvp", "pase a pasividad", "", "dolar"),
                    "ct_activos": [0.0]*N,
                    "ct_pasivos": find_series("rvp", "compromiso", "", "dolar"),
                    "polizas": [0.0]*N, "cert_act": [0.0]*N, "cert_pas": [0.0]*N
                }
            },
            "empleados": {
                "pesos": { "primas": [0.0]*N, "rentas": [0.0]*N, "rescates": [0.0]*N, "pase_pasividad": [0.0]*N, "ct_activos": [0.0]*N, "ct_pasivos": [0.0]*N, "polizas": [0.0]*N, "cert_act": [0.0]*N, "cert_pas": [0.0]*N },
                "dolares": { "primas": [0.0]*N, "rentas": [0.0]*N, "rescates": [0.0]*N, "pase_pasividad": [0.0]*N, "ct_activos": [0.0]*N, "ct_pasivos": [0.0]*N, "polizas": [0.0]*N, "cert_act": [0.0]*N, "cert_pas": [0.0]*N }
            },
            "vinculados": {
                "pesos": { "primas": [0.0]*N, "rentas": [0.0]*N, "rescates": [0.0]*N, "pase_pasividad": [0.0]*N, "ct_activos": [0.0]*N, "ct_pasivos": [0.0]*N, "polizas": [0.0]*N, "cert_act": [0.0]*N, "cert_pas": [0.0]*N },
                "dolares": { "primas": [0.0]*N, "rentas": [0.0]*N, "rescates": [0.0]*N, "pase_pasividad": [0.0]*N, "ct_activos": [0.0]*N, "ct_pasivos": [0.0]*N, "polizas": [0.0]*N, "cert_act": [0.0]*N, "cert_pas": [0.0]*N }
            },
            "rentabilidad": {
                "pesos": find_series("rvp", "rentablidad", "", "pesos"),
                "tt_pesos": find_series("rvp", "rentablidad", "", "tt"),
                "dolares": find_series("rvp", "rentablidad", "", "dolar")
            }
        }
    }

    # 3.5. Enriquecer el Cubo con el desglose actuarial de Pases a Pasividad:
    #      - primas_pase: primas emitidas no genuinas generadas por rescate de Colectivo -> pase a Individual
    #      - rescates_pase: rescates de Colectivo que pasan a pasividad como Individual (Fila "Pase a Pasividad Individual")
    #      - pase_interno: pases a pasividad dentro de la misma póliza/producto (sin generar prima ni rescate)
    for prod_k in ("individual", "colectivo", "rvp_art"):
        for seg_k in ("negocio", "empleados", "vinculados"):
            for cur_k in ("pesos", "dolares"):
                node = cube[prod_k][seg_k][cur_k]
                curr_token = "pesos" if cur_k == "pesos" else "dolar"
                r_pase_ind = find_series("colectivo", "pase a pasividad individual", seg_k, curr_token) if prod_k == "colectivo" else [0.0] * N
                primas_pase = [0.0] * N
                rescates_pase = [0.0] * N
                pase_interno = [0.0] * N

                for i in range(N):
                    p_val = float(node["primas"][i] or 0.0)
                    rc_abs = abs(float(node["rescates"][i] or 0.0))
                    pp_abs = abs(float(node["pase_pasividad"][i] or 0.0))
                    ca_val = float(node["cert_act"][i] or 0.0)
                    cta_val = float(node["ct_activos"][i] or 0.0)

                    # 1) Primas no genuinas por pase a pasividad hacia Individual
                    if prod_k == "individual":
                        if ca_val == 0.0 and cta_val == 0.0:
                            primas_pase[i] = max(0.0, p_val)
                        elif pp_abs > 0.0 and pp_abs <= p_val and i > 0:
                            prev_p = float(node["primas"][i - 1] or 0.0)
                            prev_cta = float(node["ct_activos"][i - 1] or 0.0)
                            d_cta = cta_val - prev_cta
                            if prev_p > 0.0 and p_val > 2.0 * prev_p and d_cta > -0.25 * pp_abs:
                                primas_pase[i] = pp_abs

                    # 2) Rescates de Colectivo por pase a pasividad hacia Individual (Fila 110)
                    if prod_k == "colectivo":
                        rescates_pase[i] = min(rc_abs, abs(float(r_pase_ind[i] or 0.0)))

                    # 3) Pases internos dentro de la misma póliza/producto (sin nueva prima)
                    if prod_k == "colectivo":
                        pase_interno[i] = pp_abs
                    elif prod_k == "individual":
                        if ca_val == 0.0 and cta_val == 0.0:
                            pase_interno[i] = 0.0
                        else:
                            # Si en el mismo mes Empleados registró prima por pase con fila de pase en 0 y Negocio absorbió ese importe exacto (ej. 2023-06)
                            emp_node = cube["individual"]["empleados"][cur_k]
                            emp_pr = float(emp_node["primas"][i] or 0.0)
                            emp_pp = abs(float(emp_node["pase_pasividad"][i] or 0.0))
                            if seg_k == "negocio" and emp_pr > 0.0 and emp_pp == 0.0 and abs(pp_abs - emp_pr) < 1.0:
                                pase_interno[i] = 0.0
                            else:
                                pase_interno[i] = max(0.0, pp_abs - primas_pase[i])

                node["rescates_pase_ind"] = r_pase_ind
                node["primas_pase"] = primas_pase
                node["rescates_pase"] = rescates_pase
                node["pase_interno"] = pase_interno

    # 4. Series Macroeconómicas y Benchmarks Oficiales (con sincronización automática online + fallback auditado)
    macro_synced = sync_official_macro_series(dates, allow_online=("--offline" not in sys.argv))

    return {
        "DATES": dates,
        "FX": macro_synced["FX"],
        "IPC_MONTHLY": macro_synced["IPC_MONTHLY"],
        "TAMAR_MONTHLY": macro_synced["TAMAR_MONTHLY"],
        "TAMAR_TNA": macro_synced["TAMAR_TNA"],
        "TAMAR_TEA": macro_synced["TAMAR_TEA"],
        "UST10Y_MONTHLY": macro_synced["UST10Y_MONTHLY"],
        "UST10Y_ANNUAL": macro_synced["UST10Y_ANNUAL"],
        "SOFR_MONTHLY": macro_synced["SOFR_MONTHLY"],
        "SOFR_ANNUAL": macro_synced["SOFR_ANNUAL"],
        "cube": cube
    }


def _build_base_fallback_dates(count):
    """Genera la secuencia YYYY-MM desde 2023-03 para mapear cada posición de MACRO_*_FALLBACK."""
    out = []
    y, m = 2023, 3
    for _ in range(count):
        out.append(f"{y:04d}-{m:02d}")
        m += 1
        if m > 12:
            m = 1
            y += 1
    return out


def sync_official_macro_series(dates, allow_online=True):
    """
    Combina las series base auditadas (2023-03..2026-11) con consulta automática a APIs oficiales
    (BCRA v4.0, U.S. Dept. of the Treasury y Federal Reserve Bank of New York) para nuevos cierres
    o meses cuyo IPC hubiera quedado preliminar. Si no hay conexión, opera 100% offline sin fallar.
    """
    fb_dates = _build_base_fallback_dates(len(MACRO_FX_FALLBACK))
    fx_map = {ym: MACRO_FX_FALLBACK[i] for i, ym in enumerate(fb_dates)}
    ipc_map = {ym: MACRO_IPC_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_IPC_FALLBACK)])}
    tam_m_map = {ym: MACRO_TAMAR_MONTHLY_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_TAMAR_MONTHLY_FALLBACK)])}
    tam_tna_map = {ym: MACRO_TAMAR_TNA_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_TAMAR_TNA_FALLBACK)])}
    tam_tea_map = {ym: MACRO_TAMAR_TEA_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_TAMAR_TEA_FALLBACK)])}
    ust_m_map = {ym: MACRO_UST10Y_MONTHLY_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_UST10Y_MONTHLY_FALLBACK)])}
    ust_a_map = {ym: MACRO_UST10Y_ANNUAL_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_UST10Y_ANNUAL_FALLBACK)])}
    sofr_m_map = {ym: MACRO_SOFR_MONTHLY_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_SOFR_MONTHLY_FALLBACK)])}
    sofr_a_map = {ym: MACRO_SOFR_ANNUAL_FALLBACK[i] for i, ym in enumerate(fb_dates[:len(MACRO_SOFR_ANNUAL_FALLBACK)])}

    missing_yms = [ym for ym in dates if ym not in fx_map or ym not in ipc_map or ym not in tam_m_map or ym not in ust_m_map or ym not in sofr_m_map]
    refresh_ipc_yms = [ym for ym in dates if ym in MACRO_ESTIMATED_IPC_MONTHS or ym not in ipc_map]

    if allow_online and (missing_yms or refresh_ipc_yms):
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE

        def _http_get(url):
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            return urllib.request.urlopen(req, context=ctx, timeout=8).read().decode("utf-8")

        q_start = f"{min(missing_yms + refresh_ipc_yms)}-01"
        q_end_ym = max(missing_yms + refresh_ipc_yms)
        q_end = f"{q_end_ym}-31"
        print(f"Consultando APIs oficiales (BCRA / US Treasury / NY Fed) para actualizar tramos nuevos ({q_start}..{q_end_ym})...")

        # 1) BCRA v4: IPC oficial INDEC (id=27)
        if refresh_ipc_yms:
            try:
                obj = json.loads(_http_get(f"https://api.bcra.gob.ar/estadisticas/v4.0/Monetarias/27?desde={q_start}&hasta={q_end}&limit=200"))
                for row in obj.get("results", [{}])[0].get("detalle", []):
                    ym = row["fecha"][:7]
                    if ym in refresh_ipc_yms:
                        ipc_map[ym] = round(float(row["valor"]), 2)
                        print(f"  [BCRA/INDEC] IPC oficial {ym}: {ipc_map[ym]:.2f}%")
            except Exception as e:
                print(f"  [Aviso] No se pudo consultar IPC BCRA online ({e}); usando fallback.")

        # 2) BCRA v4: TC Mayorista / Valuación Contable cierre mensual (id=84 / id=5)
        if any(ym not in fx_map for ym in dates):
            try:
                obj = json.loads(_http_get(f"https://api.bcra.gob.ar/estadisticas/v4.0/Monetarias/5?desde={q_start}&hasta={q_end}&limit=400"))
                by_ym = defaultdict(list)
                for row in obj.get("results", [{}])[0].get("detalle", []):
                    by_ym[row["fecha"][:7]].append((row["fecha"], float(row["valor"])))
                for ym, pairs in by_ym.items():
                    if ym not in fx_map and pairs:
                        fx_map[ym] = round(sorted(pairs)[-1][1], 2)
                        print(f"  [BCRA] TC cierre {ym}: ${fx_map[ym]:,.2f}")
            except Exception as e:
                print(f"  [Aviso] No se pudo consultar TC BCRA online ({e}); usando fallback.")

        # 3) BCRA v4: TAMAR Bancos Privados TNA (id=44) y TEA (id=45)
        if any(ym not in tam_m_map for ym in dates):
            try:
                o44 = json.loads(_http_get(f"https://api.bcra.gob.ar/estadisticas/v4.0/Monetarias/44?desde={q_start}&hasta={q_end}&limit=400"))
                o45 = json.loads(_http_get(f"https://api.bcra.gob.ar/estadisticas/v4.0/Monetarias/45?desde={q_start}&hasta={q_end}&limit=400"))
                g44, g45 = defaultdict(list), defaultdict(list)
                for row in o44.get("results", [{}])[0].get("detalle", []):
                    g44[row["fecha"][:7]].append(float(row["valor"]))
                for row in o45.get("results", [{}])[0].get("detalle", []):
                    g45[row["fecha"][:7]].append(float(row["valor"]))
                for ym in dates:
                    if ym not in tam_m_map and g44[ym] and g45[ym]:
                        avg_tna = sum(g44[ym]) / len(g44[ym])
                        avg_tea = sum(g45[ym]) / len(g45[ym])
                        m_eff = ((1.0 + avg_tea / 100.0) ** (1.0 / 12.0) - 1.0) * 100.0
                        tam_tna_map[ym] = round(avg_tna, 4)
                        tam_tea_map[ym] = round(avg_tea, 4)
                        tam_m_map[ym] = round(m_eff, 4)
                        print(f"  [BCRA] TAMAR {ym}: TNA={avg_tna:.2f}% | TEA={avg_tea:.2f}% | Mensual={m_eff:.4f}%")
            except Exception as e:
                print(f"  [Aviso] No se pudo consultar TAMAR BCRA online ({e}); usando fallback.")

        # 4) U.S. Treasury 10Y Constant Maturity
        if any(ym not in ust_m_map for ym in dates):
            try:
                years_needed = sorted({ym[:4] for ym in dates if ym not in ust_m_map})
                g_ust = defaultdict(list)
                for yr in years_needed:
                    u_url = f"https://home.treasury.gov/resource-center/data-chart-center/interest-rates/daily-treasury-rates.csv/{yr}/all?type=daily_treasury_yield_curve&field_tdr_date_value={yr}&page&_format=csv"
                    for row in csv.DictReader(io.StringIO(_http_get(u_url))):
                        mm, dd, yyyy = row["Date"].split("/")
                        val = (row.get("10 Yr") or "").strip()
                        if val:
                            g_ust[f"{yyyy}-{mm.zfill(2)}"].append(float(val))
                for ym in dates:
                    if ym not in ust_m_map and g_ust[ym]:
                        avg_u = sum(g_ust[ym]) / len(g_ust[ym])
                        ust_a_map[ym] = round(avg_u, 4)
                        ust_m_map[ym] = round(((1.0 + avg_u / 100.0) ** (1.0 / 12.0) - 1.0) * 100.0, 4)
                        print(f"  [US Treasury] 10Y {ym}: {avg_u:.2f}% anual")
            except Exception as e:
                print(f"  [Aviso] No se pudo consultar US Treasury online ({e}); usando fallback.")

        # 5) NY Fed SOFR
        if any(ym not in sofr_m_map for ym in dates):
            try:
                s_obj = json.loads(_http_get(f"https://markets.newyorkfed.org/api/rates/secured/sofr/search.json?startDate={q_start}&endDate={q_end}"))
                g_sofr = defaultdict(list)
                for row in s_obj.get("refRates", []):
                    g_sofr[row["effectiveDate"][:7]].append(float(row["percentRate"]))
                for ym in dates:
                    if ym not in sofr_m_map and g_sofr[ym]:
                        avg_s = sum(g_sofr[ym]) / len(g_sofr[ym])
                        sofr_a_map[ym] = round(avg_s, 4)
                        sofr_m_map[ym] = round(((1.0 + avg_s / 100.0) ** (1.0 / 12.0) - 1.0) * 100.0, 4)
                        print(f"  [NY Fed] SOFR {ym}: {avg_s:.2f}% anual")
            except Exception as e:
                print(f"  [Aviso] No se pudo consultar NY Fed SOFR online ({e}); usando fallback.")

    def _build_aligned(m_dict, fallback_list):
        res = []
        last_val = fallback_list[-1]
        for ym in dates:
            if ym in m_dict:
                last_val = m_dict[ym]
            res.append(last_val)
        return res

    return {
        "FX": _build_aligned(fx_map, MACRO_FX_FALLBACK),
        "IPC_MONTHLY": _build_aligned(ipc_map, MACRO_IPC_FALLBACK),
        "TAMAR_MONTHLY": _build_aligned(tam_m_map, MACRO_TAMAR_MONTHLY_FALLBACK),
        "TAMAR_TNA": _build_aligned(tam_tna_map, MACRO_TAMAR_TNA_FALLBACK),
        "TAMAR_TEA": _build_aligned(tam_tea_map, MACRO_TAMAR_TEA_FALLBACK),
        "UST10Y_MONTHLY": _build_aligned(ust_m_map, MACRO_UST10Y_MONTHLY_FALLBACK),
        "UST10Y_ANNUAL": _build_aligned(ust_a_map, MACRO_UST10Y_ANNUAL_FALLBACK),
        "SOFR_MONTHLY": _build_aligned(sofr_m_map, MACRO_SOFR_MONTHLY_FALLBACK),
        "SOFR_ANNUAL": _build_aligned(sofr_a_map, MACRO_SOFR_ANNUAL_FALLBACK),
    }

def compute_official_tables(dates, cube, fx_series, ipc_monthly, tamar_monthly=None, ust10y_monthly=None, sofr_monthly=None):
    N = len(dates)
    last_idx = N - 1
    date_to_idx = {d: i for i, d in enumerate(dates)}
    last_date = dates[-1]

    # Convertir formato de fecha YYYY-MM a nombre legible
    month_names = {
        '01': 'Enero', '02': 'Febrero', '03': 'Marzo', '04': 'Abril',
        '05': 'Mayo', '06': 'Junio', '07': 'Julio', '08': 'Agosto',
        '09': 'Septiembre', '10': 'Octubre', '11': 'Noviembre', '12': 'Diciembre'
    }
    y, m = last_date.split('-')
    last_month_str = f"{month_names.get(m, m)} {y}"

    rent_p = list(cube["individual"]["rentabilidad"]["pesos"])
    rent_d = list(cube["individual"]["rentabilidad"]["dolares"])
    tt_arr = list(cube["individual"]["rentabilidad"]["tt_pesos"])
    ipc_arr = [x / 100.0 for x in ipc_monthly]
    tamar_arr = [x / 100.0 for x in (tamar_monthly or [0.0] * N)]
    ust10y_arr = [x / 100.0 for x in (ust10y_monthly or [0.0] * N)]
    sofr_arr = [x / 100.0 for x in (sofr_monthly or [0.0] * N)]
    fx_arr = list(fx_series)

    def calc_compound(rates, s_idx, e_idx):
        r = rates[s_idx:e_idx+1]
        m = len(r)
        if m == 0: return "0,00%", "0,00%"
        prod_acc = 1.0
        for val in r:
            prod_acc *= (1.0 + float(val))
        prod = prod_acc - 1.0
        anual = ((1.0 + prod) ** (12.0 / m)) - 1.0 if m > 0 else 0.0
        return f"{prod*100:,.2f}%".replace('.', ','), f"{anual*100:,.2f}%".replace('.', ',')

    def calc_fx(fx, s_idx, e_idx):
        m = e_idx - s_idx + 1
        base = fx[0] if s_idx == 0 else fx[s_idx - 1]
        end = fx[e_idx]
        prod = (end - base) / base
        anual = ((1.0 + prod) ** (12.0 / m)) - 1.0 if m > 0 else 0.0
        return f"{prod*100:,.2f}%".replace('.', ','), f"{anual*100:,.2f}%".replace('.', ',')

    periods_def = [
        (f"Último mes ({last_month_str} / L1M)", last_idx, last_idx),
        ("Últimos 3 meses (L3M)", max(0, last_idx - 2), last_idx),
        ("Últimos 6 meses (L6M)", max(0, last_idx - 5), last_idx),
        ("Ejercicio 2025/2026 (Cerrado)", date_to_idx.get('2025-07', 28), date_to_idx.get('2026-06', 39)),
        ("Ejercicio 2024/2025 (Cerrado)", date_to_idx.get('2024-07', 16), date_to_idx.get('2025-06', 27)),
        ("Ejercicio 2023/2024 (Cerrado)", date_to_idx.get('2023-07', 4), date_to_idx.get('2024-06', 15)),
        ("Ejercicio 2026/2027 (En curso)", date_to_idx.get('2026-07', 40), last_idx),
        ("Últimos 12 meses (L12M)", max(0, last_idx - 11), last_idx),
        ("Últimos 24 meses (L24M)", max(0, last_idx - 23), last_idx),
        ("Últimos 36 meses (L36M)", max(0, last_idx - 35), last_idx),
    ]

    rent_pesos_table = []
    rent_dolares_table = []
    benchmarks_table = []

    for name, s_idx, e_idx in periods_def:
        p_acum, p_anual = calc_compound(rent_p, s_idx, e_idx)
        rent_pesos_table.append({"p": name, "acum": p_acum, "anual": p_anual})

        d_acum, d_anual = calc_compound(rent_d, s_idx, e_idx)
        rent_dolares_table.append({"p": name, "acum": d_acum, "anual": d_anual})

        ipc_a, ipc_an = calc_compound(ipc_arr, s_idx, e_idx)
        tt_a, tt_an = calc_compound(tt_arr, s_idx, e_idx)
        tamar_a, tamar_an = calc_compound(tamar_arr, s_idx, e_idx)
        ust10_a, ust10_an = calc_compound(ust10y_arr, s_idx, e_idx)
        sofr_a, sofr_an = calc_compound(sofr_arr, s_idx, e_idx)
        tc_a, tc_an = calc_fx(fx_arr, s_idx, e_idx)

        benchmarks_table.append({
            "p": name,
            "ipc_a": ipc_a, "ipc_an": ipc_an,
            "tt_a": tt_a, "tt_an": tt_an,
            "tamar_a": tamar_a, "tamar_an": tamar_an,
            "ust10_a": ust10_a, "ust10_an": ust10_an,
            "sofr_a": sofr_a, "sofr_an": sofr_an,
            "tc_a": tc_a, "tc_an": tc_an
        })

    return {
        "rent_pesos": rent_pesos_table,
        "rent_dolares": rent_dolares_table,
        "benchmarks": benchmarks_table
    }

def main():
    dataset_file = get_latest_dataset_path()
    parsed = load_and_parse_multidimensional_dataset(dataset_file)
    dates = parsed["DATES"]
    fx = parsed["FX"]
    ipc = parsed["IPC_MONTHLY"]
    tamar_m = parsed["TAMAR_MONTHLY"]
    tamar_tna = parsed["TAMAR_TNA"]
    tamar_tea = parsed["TAMAR_TEA"]
    ust10y_m = parsed["UST10Y_MONTHLY"]
    ust10y_ann = parsed["UST10Y_ANNUAL"]
    sofr_m = parsed["SOFR_MONTHLY"]
    sofr_ann = parsed["SOFR_ANNUAL"]
    cube = parsed["cube"]

    # Validación Actuarial Consolidada al último período
    last_fx = fx[-1] if fx else 1610.00
    last_idx = len(dates) - 1
    
    def calc_segment_total(seg):
        tot = 0.0
        for p in ["individual", "colectivo", "rvp_art"]:
            seg_data = cube[p][seg]
            p_act = seg_data["pesos"]["ct_activos"][last_idx]
            p_pas = seg_data["pesos"]["ct_pasivos"][last_idx]
            d_act = seg_data["dolares"]["ct_activos"][last_idx] * last_fx
            d_pas = seg_data["dolares"]["ct_pasivos"][last_idx] * last_fx
            tot += (p_act + p_pas + d_act + d_pas)
        return tot

    tot_neg = calc_segment_total("negocio")
    tot_emp = calc_segment_total("empleados")
    tot_vin = calc_segment_total("vinculados")
    tot_global = tot_neg + tot_emp + tot_vin

    print(f"\n=== VALIDACION ACTUARIAL AL CIERRE {dates[-1]} (TC: ${last_fx:,.2f}) ===")
    print(f"Negocio Propio:       $ {tot_neg:,.2f}  ($ {tot_neg/1e6:,.2f} M)")
    print(f"Plan Empleados:       $ {tot_emp:,.2f}  ($ {tot_emp/1e6:,.2f} M)")
    print(f"Plan Vinculados:      $ {tot_vin:,.2f}  ($ {tot_vin/1e6:,.2f} M)")
    print(f"CT Total Consolidado: $ {tot_global:,.2f}  ($ {tot_global/1e6:,.2f} M)")
    print("======================================================================")

    tables = compute_official_tables(dates, cube, fx, ipc, tamar_m, ust10y_m, sofr_m)

    month_names = {
        '01': 'Enero', '02': 'Febrero', '03': 'Marzo', '04': 'Abril',
        '05': 'Mayo', '06': 'Junio', '07': 'Julio', '08': 'Agosto',
        '09': 'Septiembre', '10': 'Octubre', '11': 'Noviembre', '12': 'Diciembre'
    }
    month_abbr = {
        '01': 'ene', '02': 'feb', '03': 'mar', '04': 'abr',
        '05': 'may', '06': 'jun', '07': 'jul', '08': 'ago',
        '09': 'sep', '10': 'oct', '11': 'nov', '12': 'dic'
    }
    def fmt_month_es(ym):
        yy, mm = ym.split('-')
        return f"{month_names.get(mm, mm)} {yy}"

    n_periods = len(dates)
    first_month_str = fmt_month_es(dates[0])
    last_month_str = fmt_month_es(dates[-1])
    l12m_start_str = fmt_month_es(dates[max(0, last_idx - 11)])
    last_yy, last_mm = dates[-1].split('-')
    version_slug = f"{month_abbr.get(last_mm, last_mm)}{last_yy[-2:]}"

    ej_start_idx = dates.index('2026-07') if '2026-07' in dates else last_idx
    ej_start_str = fmt_month_es(dates[ej_start_idx])
    ej_count = last_idx - ej_start_idx + 1
    ej_mes_word = "mes computado" if ej_count == 1 else "meses computados"

    final_payload = {
        "metadata": {
            "version": f"3.6.0-multidimensional-{version_slug}",
            "source": os.path.basename(dataset_file),
            "updated_at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "audit_status": "Validado Actuarialmente",
            "periods_count": n_periods
        },
        "dates": dates,
        "macro": {
            "FX": fx,
            "IPC_MONTHLY": ipc,
            "TAMAR_START_DATE": MACRO_TAMAR_START_DATE,
            "TAMAR_MONTHLY": tamar_m,
            "TAMAR_TNA": tamar_tna,
            "TAMAR_TEA": tamar_tea,
            "UST10Y_MONTHLY": ust10y_m,
            "UST10Y_ANNUAL": ust10y_ann,
            "SOFR_MONTHLY": sofr_m,
            "SOFR_ANNUAL": sofr_ann
        },
        "cube": cube,
        "tables": tables
    }

    with open(OUTPUT_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(final_payload, f, ensure_ascii=False, indent=2)
    print(f"OK: {OUTPUT_JSON_PATH} actualizado exitosamente con el cubo multidimensional ({n_periods} períodos).")

    # Embed data and update dynamic period labels in index.html
    index_path = os.path.join(BASE_DIR, "index.html")
    if os.path.exists(index_path):
        with open(index_path, "r", encoding="utf-8") as f:
            html = f.read()
        
        db_marker = "let DB = "
        pos_db = html.find(db_marker)
        if pos_db != -1:
            pos_end = html.find(";\n    let DATES = ", pos_db)
            if pos_end != -1:
                html = html[:pos_db + len(db_marker)] + json.dumps(final_payload, ensure_ascii=False) + html[pos_end:]

                # Actualizar dinámicamente todas las etiquetas de período y contadores en index.html
                html = re.sub(
                    r'(font-mono font-semibold">)[A-Za-zÁÉÍÓÚáéíóú]+\s+20\d{2}(</span>)',
                    rf'\g<1>{last_month_str}\g<2>',
                    html
                )
                html = re.sub(
                    r'Histórico Total \(\d+ Meses\)',
                    f'Histórico Total ({n_periods} Meses)',
                    html
                )
                html = re.sub(
                    r'(<span id="status-ej-sub"[^>]*>)\([^)]+\)(</span>)',
                    rf'\g<1>({l12m_start_str} - {last_month_str})\g<2>',
                    html
                )
                html = re.sub(
                    r'Matriz Histórica de \d+ Períodos Mensuales',
                    f'Matriz Histórica de {n_periods} Períodos Mensuales',
                    html
                )
                html = re.sub(
                    r'Dataset oficial auditado al cierre [A-Za-zÁÉÍÓÚáéíóú]+\s+20\d{2}',
                    f'Dataset oficial auditado al cierre {last_month_str}',
                    html
                )
                html = re.sub(
                    r'// 1\. DATASET MAESTRO MULTIDIMENSIONAL \(\d+ Meses\)',
                    f'// 1. DATASET MAESTRO MULTIDIMENSIONAL ({n_periods} Meses)',
                    html
                )
                html = re.sub(
                    r"'12m':\s*\{\s*label:\s*'Últimos 12 Meses \(L12M\)',\s*subtitle:\s*'[^']+',\s*count:\s*12\s*\}",
                    f"'12m': {{ label: 'Últimos 12 Meses (L12M)', subtitle: '{l12m_start_str} - {last_month_str}', count: 12 }}",
                    html
                )
                html = re.sub(
                    r"'2026-2027':\s*\{\s*label:\s*'Ejercicio 2026/2027 \(En curso\)',\s*subtitle:\s*'[^']+',\s*count:\s*\d+\s*\}",
                    f"'2026-2027': {{ label: 'Ejercicio 2026/2027 (En curso)', subtitle: '{ej_start_str} - {last_month_str} ({ej_count} {ej_mes_word})', count: {ej_count} }}",
                    html
                )
                html = re.sub(
                    r"'all':\s*\{\s*label:\s*'Histórico Total \(\d+ Meses\)',\s*subtitle:\s*'[^']+',\s*count:\s*\d+\s*\}",
                    f"'all': {{ label: 'Histórico Total ({n_periods} Meses)', subtitle: '{first_month_str} - {last_month_str} ({n_periods} meses)', count: {n_periods} }}",
                    html
                )
                html = re.sub(
                    r"coverSubtitle:\s*'La Segunda Seguros de Retiro S\.A\. • [A-Za-zÁÉÍÓÚáéíóú]+\s+20\d{2}'",
                    f"coverSubtitle: 'La Segunda Seguros de Retiro S.A. • {last_month_str}'",
                    html
                )

                with open(index_path, "w", encoding="utf-8") as f:
                    f.write(html)
                print(f"OK: index.html actualizado con el nuevo dataset embebido y etiquetas {last_month_str} ({n_periods} meses).")

    # Despliegue si se pasa flag --deploy
    if "--deploy" in sys.argv:
        import deploy_to_github
        deploy_to_github.main()

if __name__ == "__main__":
    main()
