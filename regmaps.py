import os
import sys
import re
import json
import logging
from typing import Optional

import xlrd
import openpyxl

log = logging.getLogger(__name__)

# Subcarpeta donde viven los mapas de registros de fabricante (.xls/.xlsx).
_DATA_SUBDIR = 'data'


def _data_search_roots(user_dir: str) -> list[str]:
    """Directorios candidatos donde buscar un archivo de datos, en orden de
    prioridad. Incluye tanto la raíz como su subcarpeta ``data/`` para que el
    lookup funcione tras la reorganización del repo y siga aceptando un
    override del usuario junto al .exe / CSV.
    """
    roots: list[str] = []
    if user_dir:
        roots += [user_dir, os.path.join(user_dir, _DATA_SUBDIR)]
    module_dir = os.path.dirname(os.path.abspath(__file__))
    roots += [module_dir, os.path.join(module_dir, _DATA_SUBDIR)]
    if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
        roots += [sys._MEIPASS, os.path.join(sys._MEIPASS, _DATA_SUBDIR)]
    return roots


def _find_data_file(filename: str, user_dir: str) -> str:
    """Busca un archivo de datos en los directorios candidatos (raíz del
    proyecto/CSV, subcarpeta ``data/`` y bundle de PyInstaller). Devuelve la
    primera ruta existente; si no aparece, devuelve la primera candidata
    (fallará después con un error claro).
    """
    candidates = [os.path.join(root, filename) for root in _data_search_roots(user_dir)]
    for path in candidates:
        if os.path.exists(path):
            return path
    log.warning('Archivo de datos no encontrado: %s (buscado en %s)',
                filename, ', '.join(_data_search_roots(user_dir)))
    return candidates[0]

# {register_num: (name, unit, data_type, category[, scale])}
# register_num = PDU_address + 1  (1-indexed, igual que la nomenclatura Schneider/Modicon)
# scale es opcional (por defecto 1): valor = crudo * scale. Lo usan los medidores
# que entregan enteros con resolución fija, como el ABB M4M (0,1 V; 0,01 kWh...).
RegMap = dict[int, tuple]

_DTYPE_MAP = {
    'FLOAT32':  'FLOAT32',
    '4Q_FP_PF': 'FLOAT32',   # factor de potencia 4-cuadrantes — mismo layout que FLOAT32
    'INT16':    'INT16',
    'INT16 ':   'INT16',      # PM2220 tiene espacio al final
    'INT16U':   'UINT16',
    'INT32':    'INT32',
    'INT32U':   'UINT32',
    'UINT16':   'UINT16',
    'UINT32':   'UINT32',
    'INT64':    'INT64',
    'UINT64':   'UINT64',
    'DATETIME': 'DATETIME',
}

# filename → (xls_file, column_index_for_device)
# col_index es la columna que indica 'Y' si ese medidor tiene ese registro
_PM_SCHNEIDER = {
    # PM51xx / PM53xx
    'PM5340': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 8),
    'PM5341': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 8),
    'PM5320': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 7),
    'PM5330': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 6),
    'PM5331': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 6),
    'PM5310': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 5),
    'PM5110': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 4),
    'PM5111': ('PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls', 4),
    # PM2xxx
    'PM2230': ('Public_PM2xxx_PMC Register List_v1001.xls', 8),
    'PM2220': ('Public_PM2xxx_PMC Register List_v1001.xls', 7),
    'PM2130': ('Public_PM2xxx_PMC Register List_v1001.xls', 6),
    'PM2120': ('Public_PM2xxx_PMC Register List_v1001.xls', 5),
}

_M4M_FILE = '9AKK107492A7627_en_F_M4M Modbus map.xlsx'


# ── Índices de columna (0-based) en la hoja 'Register List' de Schneider ──────
_SCH_COL_CAT1   = 1    # Categoría nivel 1
_SCH_COL_CAT2   = 2    # Categoría nivel 2 (más específica)
_SCH_COL_DESC   = 3    # Descripción / nombre del registro
_SCH_COL_REG    = 10   # Número de registro (1-indexed Modicon)
_SCH_COL_UNIT   = 11   # Unidad
_SCH_COL_DTYPE  = 13   # Tipo de dato


def load_schneider_xls(filepath: str, device_col: int) -> RegMap:
    wb = xlrd.open_workbook(filepath)
    ws = wb.sheet_by_name('Register List')
    reg_map: RegMap = {}
    cat1 = ''
    cat2 = ''

    for i in range(1, ws.nrows):
        row = [ws.cell_value(i, j) for j in range(ws.ncols)]

        if row[_SCH_COL_CAT1]:
            cat1 = str(row[_SCH_COL_CAT1]).strip()
        if row[_SCH_COL_CAT2]:
            cat2 = str(row[_SCH_COL_CAT2]).strip()

        description = str(row[_SCH_COL_DESC]).strip() if row[_SCH_COL_DESC] else ''
        applicable = str(row[device_col]).strip() if len(row) > device_col else ''
        reg_raw = row[_SCH_COL_REG]
        unit = str(row[_SCH_COL_UNIT]).strip() if row[_SCH_COL_UNIT] else ''
        dtype_raw = (str(row[_SCH_COL_DTYPE]).strip()
                     if len(row) > _SCH_COL_DTYPE and row[_SCH_COL_DTYPE] else '')

        if applicable not in ('Y', 'R') or not description or not isinstance(reg_raw, float):
            continue
        if dtype_raw not in _DTYPE_MAP:
            continue

        reg_num = int(reg_raw)
        dtype = _DTYPE_MAP[dtype_raw]
        category = cat2 if cat2 else cat1

        reg_map[reg_num] = (description, unit, dtype, category)

    return reg_map


# Columnas (0-based) de la hoja 'Mapping Table' del mapa ABB M4M.
_M4M_COL_PARAM   = 0    # Parameter
_M4M_COL_UNIT    = 1    # Unit
_M4M_COL_DETAILS = 2    # Details ('L1, L2, L3', 'Tariff from 1 to 6', 'L1'...)
_M4M_COL_RES     = 3    # Resolution (0,1 V; 0,01 A; 0,01 kWh...) = escala
_M4M_COL_DTYPE   = 4    # Data Type (Unsigned / Signed / Float)
_M4M_COL_REG     = 7    # Reg (Dec): dirección del CABLE (hex 5000 = 20480)
_M4M_COL_QTY     = 8    # Nr of quantities (por fase, por tarifa...)
_M4M_COL_NREGS   = 10   # Nr of registers (total de la fila)
_M4M_COL_GROUP   = 12   # Functionality group

_M4M_INT_TYPES = {
    ('Unsigned', 1): 'UINT16', ('Unsigned', 2): 'UINT32', ('Unsigned', 4): 'UINT64',
    ('Signed', 1):   'INT16',  ('Signed', 2):   'INT32',  ('Signed', 4):   'INT64',
    ('Float', 2):    'FLOAT32',
}


def _m4m_suffixes(details: str, qty: int) -> list[str]:
    """Sufijo de nombre para cada cantidad de una fila M4M."""
    if qty <= 1:
        return [details]
    parts = [p.strip() for p in details.split(',')] if details else []
    if len(parts) == qty:
        return parts
    if re.match(r'Tariff from 1 to \d+', details or ''):
        return [f'T{n}' for n in range(1, qty + 1)]
    m = re.match(r'(.*?)\s*\(2nd', details or '')
    if m:   # armónicos: 'L1 (2nd,3rd…40th)' → 'L1 H2' … 'L1 H40'
        return [f'{m.group(1)} H{n}'.strip() for n in range(2, qty + 2)]
    if details:
        return [f'{details} #{n}' for n in range(1, qty + 1)]
    return [str(n) for n in range(1, qty + 1)]


def load_m4m_xlsx(filepath: str) -> RegMap:
    """ABB M4M 20/30 desde la planilla oficial (9AKK107492A7627 rev. F).

    - ``Reg (Dec)`` es la dirección del cable (PDU); la clave del mapa es
      PDU + 1, como en el resto de medidores.
    - El tipo sale de Data Type y de los registros por valor
      (Nr of registers / Nr of quantities): las energías son de 64 bits.
    - Las filas con varias cantidades (por fase, por tarifa) se expanden a un
      registro por cantidad.
    - ``Resolution`` se guarda como escala (5.º elemento de la entrada).
    """
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb['Mapping Table']
    reg_map: RegMap = {}
    parameter = unit_block = ''

    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or len(row) <= _M4M_COL_NREGS:
            continue
        # Las filas de continuación dejan Parameter (y a veces Unit) en blanco:
        # heredan los de la última fila con nombre.
        if row[_M4M_COL_PARAM]:
            parameter = str(row[_M4M_COL_PARAM]).strip()
            unit_block = str(row[_M4M_COL_UNIT]).strip() if row[_M4M_COL_UNIT] else ''
        reg_dec = row[_M4M_COL_REG]
        dtype_raw = str(row[_M4M_COL_DTYPE] or '').strip()
        if not parameter or not isinstance(reg_dec, (int, float)):
            continue

        unit = str(row[_M4M_COL_UNIT]).strip() if row[_M4M_COL_UNIT] else unit_block
        details = str(row[_M4M_COL_DETAILS]).strip() if row[_M4M_COL_DETAILS] else ''
        res = row[_M4M_COL_RES]
        scale = float(res) if isinstance(res, (int, float)) and res else 1.0
        qty_raw, nregs_raw = row[_M4M_COL_QTY], row[_M4M_COL_NREGS]
        qty = int(qty_raw) if isinstance(qty_raw, (int, float)) and qty_raw else 1
        nregs = int(nregs_raw) if isinstance(nregs_raw, (int, float)) and nregs_raw else 1
        per_value = max(1, nregs // qty)

        dtype = _M4M_INT_TYPES.get((dtype_raw, per_value))
        if dtype is None:
            continue
        if dtype == 'FLOAT32':
            scale = 1.0
        group = (len(row) > _M4M_COL_GROUP and row[_M4M_COL_GROUP]) or ''
        category = str(group).strip().replace('Data Reading - ', '') or 'Measurement'

        for k, suffix in enumerate(_m4m_suffixes(details, qty)):
            reg_num = int(reg_dec) + k * per_value + 1   # PDU + 1
            if reg_num in reg_map:
                continue   # la planilla repite alguna dirección: vale la primera
            name = parameter
            if suffix and not parameter.endswith(suffix):
                name = f'{parameter} {suffix}'
            entry = (name, unit, dtype, category)
            reg_map[reg_num] = entry + (scale,) if scale != 1.0 else entry

    return reg_map


def load_wm20() -> RegMap:
    """Carlo Gavazzi WM20/WM30/WM40 — variables instantáneas (sección 2.5 del manual).

    Clave = Modicon - 300000 = PDU_address + 1.
    Todos los registros son FLOAT32 big-endian (IEEE 754), longitud 2 words.

    Rango típico de EKI-09 (Gavazzi WM20-96, addr=82, qty=60):
      PDU 82→141, keys 83→141, registros V L2-N .. Asymmetry L-L %.
    """
    # fmt: off
    return {
        81:  ('V L1-N',           'V',    'FLOAT32', 'Instantaneous'),
        83:  ('V L2-N',           'V',    'FLOAT32', 'Instantaneous'),
        85:  ('V L3-N',           'V',    'FLOAT32', 'Instantaneous'),
        87:  ('V L-N avg',        'V',    'FLOAT32', 'Instantaneous'),
        89:  ('V L1-L2',          'V',    'FLOAT32', 'Instantaneous'),
        91:  ('V L2-L3',          'V',    'FLOAT32', 'Instantaneous'),
        93:  ('V L3-L1',          'V',    'FLOAT32', 'Instantaneous'),
        95:  ('V L-L avg',        'V',    'FLOAT32', 'Instantaneous'),
        97:  ('A L1',             'A',    'FLOAT32', 'Instantaneous'),
        99:  ('A L2',             'A',    'FLOAT32', 'Instantaneous'),
        101: ('A L3',             'A',    'FLOAT32', 'Instantaneous'),
        103: ('A N',              'A',    'FLOAT32', 'Instantaneous'),
        105: ('W L1',             'W',    'FLOAT32', 'Instantaneous'),
        107: ('W L2',             'W',    'FLOAT32', 'Instantaneous'),
        109: ('W L3',             'W',    'FLOAT32', 'Instantaneous'),
        111: ('W total',          'W',    'FLOAT32', 'Instantaneous'),
        113: ('VA L1',            'VA',   'FLOAT32', 'Instantaneous'),
        115: ('VA L2',            'VA',   'FLOAT32', 'Instantaneous'),
        117: ('VA L3',            'VA',   'FLOAT32', 'Instantaneous'),
        119: ('VA total',         'VA',   'FLOAT32', 'Instantaneous'),
        121: ('VAR L1',           'var',  'FLOAT32', 'Instantaneous'),
        123: ('VAR L2',           'var',  'FLOAT32', 'Instantaneous'),
        125: ('VAR L3',           'var',  'FLOAT32', 'Instantaneous'),
        127: ('VAR total',        'var',  'FLOAT32', 'Instantaneous'),
        129: ('PF L1',            '-',    'FLOAT32', 'Instantaneous'),
        131: ('PF L2',            '-',    'FLOAT32', 'Instantaneous'),
        133: ('PF L3',            '-',    'FLOAT32', 'Instantaneous'),
        135: ('PF total',         '-',    'FLOAT32', 'Instantaneous'),
        137: ('Hz',               'Hz',   'FLOAT32', 'Instantaneous'),
        139: ('Asymmetry L-N %',  '%',    'FLOAT32', 'Instantaneous'),
        141: ('Asymmetry L-L %',  '%',    'FLOAT32', 'Instantaneous'),
        143: ('Phase sequence',   '-',    'FLOAT32', 'Instantaneous'),
    }
    # fmt: on


def load_siemens_7kt() -> RegMap:
    """Siemens SMART 7KT0310 Multifunction Meter — parámetros de medición continua.

    Clave = PDU_address + 1  (el manual muestra la dirección hex 0-indexed como PDU).
    Todos los registros son FLOAT32 big-endian, longitud 2 words.

    Rango típico de EKI-01 (Siemens 7KT, addr=0, qty=56):
      PDU 0→55, keys 1→55 (impares), registros V L1-N .. Average PF.
    """
    # fmt: off
    return {
        1:  ('Voltage V1N',          'V',    'FLOAT32', 'Voltage'),
        3:  ('Voltage V2N',          'V',    'FLOAT32', 'Voltage'),
        5:  ('Voltage V3N',          'V',    'FLOAT32', 'Voltage'),
        7:  ('Average Voltage LN',   'V',    'FLOAT32', 'Voltage'),
        9:  ('Voltage V12',          'V',    'FLOAT32', 'Voltage'),
        11: ('Voltage V23',          'V',    'FLOAT32', 'Voltage'),
        13: ('Voltage V31',          'V',    'FLOAT32', 'Voltage'),
        15: ('Average Voltage LL',   'V',    'FLOAT32', 'Voltage'),
        17: ('Current I1',           'A',    'FLOAT32', 'Current'),
        19: ('Current I2',           'A',    'FLOAT32', 'Current'),
        21: ('Current I3',           'A',    'FLOAT32', 'Current'),
        23: ('Average Current',      'A',    'FLOAT32', 'Current'),
        25: ('Active Power L1',      'kW',   'FLOAT32', 'Active Power'),
        27: ('Active Power L2',      'kW',   'FLOAT32', 'Active Power'),
        29: ('Active Power L3',      'kW',   'FLOAT32', 'Active Power'),
        31: ('Apparent Power L1',    'kVA',  'FLOAT32', 'Apparent Power'),
        33: ('Apparent Power L2',    'kVA',  'FLOAT32', 'Apparent Power'),
        35: ('Apparent Power L3',    'kVA',  'FLOAT32', 'Apparent Power'),
        37: ('Reactive Power L1',    'kVAr', 'FLOAT32', 'Reactive Power'),
        39: ('Reactive Power L2',    'kVAr', 'FLOAT32', 'Reactive Power'),
        41: ('Reactive Power L3',    'kVAr', 'FLOAT32', 'Reactive Power'),
        43: ('Total Active Power',   'kW',   'FLOAT32', 'Active Power'),
        45: ('Total Apparent Power', 'kVA',  'FLOAT32', 'Apparent Power'),
        47: ('Total Reactive Power', 'kVAr', 'FLOAT32', 'Reactive Power'),
        49: ('Power Factor L1',      '-',    'FLOAT32', 'Power Factor'),
        51: ('Power Factor L2',      '-',    'FLOAT32', 'Power Factor'),
        53: ('Power Factor L3',      '-',    'FLOAT32', 'Power Factor'),
        55: ('Average Power Factor', '-',    'FLOAT32', 'Power Factor'),
    }
    # fmt: on


def load_nsx_lv434000() -> RegMap:
    """Schneider NSX con módulo de comunicación LV434000 (Micrologic 6.3 E).

    Claves = registro 1-indexed (readreg del EKi config es 0-indexed PDU,
    por lo que key = readreg + 1).
    Todos los valores son FLOAT32 big-endian.

    Rangos capturados por EKI-13:
      I:    readreg 32028, qty 8  → 4 floats
      V+Fr: readreg 32056, qty 14 → 7 floats
      P:    readreg 32072, qty 8  → 4 floats
      Avg:  readreg 32132, qty 6  → 3 floats
      FP:   readreg 32206, qty 8  → 4 floats
    """
    # fmt: off
    return {
        # ── Corrientes (readreg 32028) ──────────────────────────────────────
        32029: ('I L1',          'A',   'FLOAT32', 'Current'),
        32031: ('I L2',          'A',   'FLOAT32', 'Current'),
        32033: ('I L3',          'A',   'FLOAT32', 'Current'),
        32035: ('I avg',         'A',   'FLOAT32', 'Current'),
        # ── Tensiones + Frecuencia (readreg 32056) ─────────────────────────
        32057: ('V L1-N',        'V',   'FLOAT32', 'Voltage'),
        32059: ('V L2-N',        'V',   'FLOAT32', 'Voltage'),
        32061: ('V L3-N',        'V',   'FLOAT32', 'Voltage'),
        32063: ('V L1-L2',       'V',   'FLOAT32', 'Voltage'),
        32065: ('V L2-L3',       'V',   'FLOAT32', 'Voltage'),
        32067: ('V L3-L1',       'V',   'FLOAT32', 'Voltage'),
        32069: ('Hz',            'Hz',  'FLOAT32', 'Frequency'),
        # ── Potencias activas (readreg 32072) ──────────────────────────────
        32073: ('W L1',          'W',   'FLOAT32', 'Active Power'),
        32075: ('W L2',          'W',   'FLOAT32', 'Active Power'),
        32077: ('W L3',          'W',   'FLOAT32', 'Active Power'),
        32079: ('W total',       'W',   'FLOAT32', 'Active Power'),
        # ── Promedios (readreg 32132) ──────────────────────────────────────
        32133: ('I avg',         'A',   'FLOAT32', 'Averages'),
        32135: ('V L-N avg',     'V',   'FLOAT32', 'Averages'),
        32137: ('V L-L avg',     'V',   'FLOAT32', 'Averages'),
        # ── Factores de potencia (readreg 32206) ───────────────────────────
        32207: ('PF L1',         '-',   'FLOAT32', 'Power Factor'),
        32209: ('PF L2',         '-',   'FLOAT32', 'Power Factor'),
        32211: ('PF L3',         '-',   'FLOAT32', 'Power Factor'),
        32213: ('PF total',      '-',   'FLOAT32', 'Power Factor'),
    }
    # fmt: on


# ── Canónicos: ids estables usados como clave en regmaps.json ────────────────
CANON_WM20    = 'Gavazzi WM20'
CANON_7KT     = 'Siemens 7KT'
CANON_NSX     = 'NSX LV434000'
CANON_M4M     = 'M4M'

# Todos los medidores soportados (orden estable para la generación del JSON).
SUPPORTED_METERS: list[str] = (
    [CANON_WM20, CANON_7KT, CANON_NSX]
    + list(_PM_SCHNEIDER.keys())
    + [CANON_M4M]
)


def _canonical_meter(meter_type: str) -> Optional[str]:
    """Resuelve cualquier alias/variante de nombre al id canónico del medidor,
    o ``None`` si no está soportado. Es la única lógica de matching de nombres.
    """
    mt_upper = meter_type.strip().upper().replace(' ', '')
    if any(tag in mt_upper for tag in ('WM20', 'WM30', 'WM40', 'GAVAZZI')):
        return CANON_WM20
    if 'SIEMENS' in mt_upper or '7KT' in mt_upper:
        return CANON_7KT
    if 'NSX' in mt_upper or 'LV434000' in mt_upper or 'MICROLOGIC' in mt_upper:
        return CANON_NSX
    for key in _PM_SCHNEIDER:
        if mt_upper == key.upper():
            return key
    if 'M4M' in mt_upper or mt_upper.startswith('ABB'):
        return CANON_M4M
    return None


def _load_legacy(canonical: str, maps_dir: str) -> RegMap:
    """Carga el mapa de un medidor canónico desde su fuente original
    (dict hardcodeado o .xls/.xlsx de fabricante). Es el generador del JSON
    unificado y el fallback en runtime si el medidor no está en regmaps.json.
    """
    if canonical == CANON_WM20:
        return load_wm20()
    if canonical == CANON_7KT:
        return load_siemens_7kt()
    if canonical == CANON_NSX:
        return load_nsx_lv434000()
    if canonical in _PM_SCHNEIDER:
        filename, device_col = _PM_SCHNEIDER[canonical]
        filepath = _find_data_file(filename, maps_dir)
        if not os.path.exists(filepath):
            log.warning('Mapa de registros ausente para %s: %s', canonical, filepath)
            return {}
        try:
            return load_schneider_xls(filepath, device_col)
        except Exception:
            log.exception('Error al cargar el mapa Schneider %s para %s', filepath, canonical)
            return {}
    if canonical == CANON_M4M:
        filepath = _find_data_file(_M4M_FILE, maps_dir)
        if not os.path.exists(filepath):
            log.warning('Mapa de registros ausente para %s: %s', canonical, filepath)
            return {}
        try:
            return load_m4m_xlsx(filepath)
        except Exception:
            log.exception('Error al cargar el mapa M4M %s para %s', filepath, canonical)
            return {}
    return {}


# ── Mapa unificado en JSON: {medidor_canónico: {reg: [name, unit, dtype, cat]}} ──
REGMAPS_JSON = 'regmaps.json'
_json_cache_by_path: dict[str, dict[str, RegMap]] = {}


def _load_regmaps_json(maps_dir: str) -> dict[str, RegMap]:
    """Carga (y cachea por ruta) ``data/regmaps.json``, convirtiendo claves de
    registro a int y entradas a tupla. Devuelve {} si no existe o falla.
    """
    path = _find_data_file(REGMAPS_JSON, maps_dir)
    if path in _json_cache_by_path:
        return _json_cache_by_path[path]
    if not os.path.exists(path):
        _json_cache_by_path[path] = {}
        return {}
    try:
        with open(path, encoding='utf-8') as f:
            raw = json.load(f)
        parsed: dict[str, RegMap] = {
            meter: {int(reg): tuple(entry) for reg, entry in regs.items()}
            for meter, regs in raw.items()
        }
    except Exception:
        log.exception('Error al leer el mapa unificado %s', path)
        parsed = {}
    _json_cache_by_path[path] = parsed
    return parsed


def get_reg_map(meter_type: str, maps_dir: str) -> RegMap:
    """
    Carga y retorna el mapa de registros para el tipo de medidor indicado.

    Fuente primaria: ``data/regmaps.json`` (mapa unificado, generado por
    ``tools/generate_regmaps.py``). Si el medidor no figura en el JSON, recurre
    al loader original (dict hardcodeado o .xls). Retorna dict vacío si el
    medidor no está soportado o no se encuentra ninguna fuente.
    """
    canonical = _canonical_meter(meter_type)
    if canonical is None:
        log.warning('Tipo de medidor no soportado: %r', meter_type)
        return {}

    unified = _load_regmaps_json(maps_dir)
    if canonical in unified:
        return dict(unified[canonical])   # copia: protege la caché de mutaciones

    log.info('Medidor %r no está en %s; usando el loader original.',
             canonical, REGMAPS_JSON)
    return _load_legacy(canonical, maps_dir)


def auto_detect_meter(start_addr: int, qty: int) -> str:
    """
    Intenta detectar el tipo de medidor por el rango de registros leídos.
    Retorna el tipo sugerido o cadena vacía.
    """
    if start_addr == 0:
        return 'Siemens 7KT'
    if 80 <= start_addr <= 90:
        return 'Gavazzi WM20-96'
    if 2999 <= start_addr <= 3200:
        # Rango ambiguo: PM5340 y PM2220 lo comparten. Se asume PM5340; defina
        # el medidor explícitamente en Ekis.xlsx para evitar la suposición.
        log.warning('auto_detect: rango %d ambiguo (PM5340/PM2220); se asume PM5340. '
                    'Especifique el medidor en Ekis.xlsx para evitarlo.', start_addr)
        return 'PM5340'
    if start_addr < 100:
        return 'Siemens 7KT'
    if start_addr >= 20000:
        return 'M4M'
    return ''
