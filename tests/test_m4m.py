"""ABB M4M: escala (Resolution), tipos de 64 bits, filas con varias cantidades
y dirección del cable (Reg (Dec)) sin corrimiento.

Las tramas se arman como las devolvería el medidor (big-endian, sin swap) y se
decodifican con el mapa real servido por data/regmaps.json.
"""
import os
import struct

import pytest

from modbus import DECODERS, decode_frame
from regmaps import get_reg_map, load_m4m_xlsx, _find_data_file, _M4M_FILE
from web_server import _pdu_start

ROOT = os.path.dirname(os.path.dirname(__file__))
DATA = os.path.join(ROOT, 'data')


@pytest.fixture(scope='module')
def m4m():
    return get_reg_map('ABB M4M 30', DATA)


def _by_name(decoded):
    return {d.name: d for d in decoded}


def test_m4m_tipos_escala_y_clave_pdu_mas_uno(m4m):
    # Reg (Dec) 23298 = 0x5B02 'Phase voltage L1' → clave 23299 (PDU + 1)
    assert m4m[23299] == ('Phase voltage L1', 'V', 'UINT32', 'Real-Time values', 0.1)
    assert m4m[23323][2:] == ('INT32', 'Real-Time values', 0.01)          # Active power Total
    assert m4m[20481][2:] == ('UINT64', 'Energy (total)', 0.01)           # Active energy import
    assert m4m[20489][2] == 'INT64'                                        # Active energy net
    assert 23298 not in m4m and 20480 not in m4m


def test_m4m_expande_cantidades_por_fase_y_tarifa(m4m):
    # 'Active energy - import' L1, L2, L3: Reg 21600, 3 cantidades × 4 registros
    assert [m4m[k][0] for k in (21601, 21605, 21609)] == [
        'Active energy - import L1', 'Active energy - import L2', 'Active energy - import L3']
    # Tarifas 1..6 desde Reg 20848
    assert m4m[20849][0].endswith('T1') and m4m[20869][0].endswith('T6')


def test_m4m_json_coincide_con_planilla(m4m):
    assert m4m == load_m4m_xlsx(_find_data_file(_M4M_FILE, DATA))


def test_uint64_valido_y_centinela():
    size, fn = DECODERS['UINT64']
    assert size == 8
    assert fn(struct.pack('>Q', 2 ** 40)) == float(2 ** 40)
    assert fn(b'\xff' * 8) is None


def test_decode_trama_m4m_tiempo_real(m4m):
    # Lectura como la del EKI-08: FC03 desde 23296 (0x5B00).
    payload = struct.pack(
        '>IIII',
        4000,      # 23296 Three phase system voltage   400,0 V
        2301,      # 23298 Phase voltage L1              230,1 V
        2298,      # 23300 Phase voltage L2              229,8 V
        0xFFFFFFFF,  # 23302 Phase voltage L3            no disponible
    )
    decoded = _by_name(decode_frame('t', 'EKI-08', '1', 23296, payload, m4m))
    assert decoded['Three phase system voltage'].value == pytest.approx(400.0)
    assert decoded['Phase voltage L1'].value == 230.1      # sin ruido binario
    assert decoded['Phase voltage L1'].unit == 'V'
    assert decoded['Phase voltage L1'].raw_hex == '00 00 08 FD'
    assert decoded['Phase voltage L2'].value == pytest.approx(229.8)
    assert decoded['Phase voltage L3'].value is None


def test_decode_trama_m4m_potencia_negativa(m4m):
    # Active power Total (0x5B1A = 23322) y L1, INT32 × 0,01 W
    payload = struct.pack('>ii', -1234567, 45678)
    decoded = _by_name(decode_frame('t', 'EKI-08', '1', 23322, payload, m4m))
    assert decoded['Active power Total'].value == pytest.approx(-12345.67)
    assert decoded['Active power Total'].data_type == 'INT32'
    assert decoded['Active power L1'].value == pytest.approx(456.78)


def test_decode_trama_m4m_energias_64_bits(m4m):
    # 0x5000 = 20480: import (u64), export (u64), net (i64), × 0,01 kWh
    import_raw = 123_456_789_012        # > 2^32: con UINT32 saldría basura
    payload = struct.pack('>QQq', import_raw, 50_000, -7_500)
    decoded = _by_name(decode_frame('t', 'EKI-08', '1', 20480, payload, m4m))
    assert decoded['Active energy - import'].value == pytest.approx(1_234_567_890.12)
    assert decoded['Active energy - import'].data_type == 'UINT64'
    assert decoded['Active energy - export'].value == pytest.approx(500.0)
    assert decoded['Active energy - net'].value == pytest.approx(-75.0)
    assert decoded['Active energy - net'].unit == 'kWh'


def test_web_lee_m4m_desde_la_direccion_del_cable(m4m):
    # Ekis.xlsx: EKI-08 Address 23296 (= 0x5B00). La lectura debe pedir
    # exactamente esa dirección, no 23295.
    assert _pdu_start(23296, m4m) == 23296
    assert _pdu_start(20480, m4m) == 20480
