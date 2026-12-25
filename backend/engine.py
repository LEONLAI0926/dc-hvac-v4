import json
import math
import os
from copy import deepcopy
from chief_eng import build_chief_engineer_package, hx_price_multiplier
from cop_v4 import (
    load_cop_v4,
    lookup_dx_dual_cop,
    lookup_multi_fp_cop,
    lookup_shu_cop,
    eval_iec_ahu_unit,
)

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WEATHER_PATH = os.path.join(BASE_DIR, "data", "weather_presets.json")

_WEATHER_CACHE = None

def load_weather_presets():
    global _WEATHER_CACHE
    if _WEATHER_CACHE is None:
        with open(WEATHER_PATH, "r", encoding="utf-8") as f:
            _WEATHER_CACHE = json.load(f)
    return _WEATHER_CACHE

# GB/IEC Standard Motor Power Lookup (mirrors Excel LOOKUP with 1.15 margin)
GB_MOTORS = [
    (0, 1.5), (1.5, 2.2), (2.2, 3), (3, 4), (4, 5.5), (5.5, 7.5), (7.5, 11),
    (11, 15), (15, 18.5), (18.5, 22), (22, 30), (30, 37), (37, 45), (45, 55),
    (55, 75), (75, 90), (90, 110), (110, 132), (132, 160), (160, 200),
    (200, 220), (220, 250), (250, 315), (315, 355), (355, 400),
]

def gb_motor_kw(shaft_kw: float) -> float:
    if shaft_kw <= 0:
        return 0.0
    target = shaft_kw * 1.15
    ans = 1.5
    for lo, rating in GB_MOTORS:
        if target >= lo:
            ans = rating
        else:
            break
    return float(ans)

def ceil_int(x: float) -> int:
    if x <= 0:
        return 0
    return int(math.ceil(x - 1e-12))

# ==============================================================================
# REAL BENCHMARK COP DATABASE (Sheet 12 — from 16份实测冷机选型单 + 典型多联450kW Excel)
# ==============================================================================
WC_COP_DB = [
    {"key": "磁悬浮变频离心机|7/12℃",   "type": "磁悬浮变频离心机", "temp": "7/12℃",  "ts": 7,  "tr": 12, "dt": 5,  "cops": [11.80, 10.60,  9.50,  8.30,  7.20,  6.20], "pl_boost": 1.28, "source": "行业磁悬浮离心典型按7/12℃标准工况换算"},
    {"key": "磁悬浮变频离心机|12/18℃",  "type": "磁悬浮变频离心机", "temp": "12/18℃", "ts": 12, "tr": 18, "dt": 6,  "cops": [14.20, 12.60, 11.10,  9.80,  8.60,  7.45], "pl_boost": 1.32, "source": "行业磁悬浮离心典型按12/18℃中温工况换算"},
    {"key": "磁悬浮变频离心机|15/21℃",  "type": "磁悬浮变频离心机", "temp": "15/21℃", "ts": 15, "tr": 21, "dt": 6,  "cops": [16.80, 14.50, 12.60, 10.90,  9.50,  8.41], "pl_boost": 1.38, "source": "行业典型参考曲线: 磁悬浮-1400/1800RT-21/15℃ (磁悬浮基准)"},
    {"key": "磁悬浮变频离心机|18/24℃",  "type": "磁悬浮变频离心机", "temp": "18/24℃", "ts": 18, "tr": 24, "dt": 6,  "cops": [19.50, 16.80, 14.40, 12.50, 11.00,  9.78], "pl_boost": 1.42, "source": "行业典型参考曲线: 磁悬浮-1400/1800RT-24/18℃ (磁悬浮基准)"},
    {"key": "磁悬浮变频离心机|27/37℃",  "type": "磁悬浮变频离心机", "temp": "27/37℃", "ts": 27, "tr": 37, "dt": 10, "cops": [26.00, 24.00, 21.50, 19.20, 17.40, 15.80], "pl_boost": 1.30, "source": "高温磁悬浮液冷耦合工况推算"},

    {"key": "常规变频离心机|7/12℃",    "type": "常规变频离心机",   "temp": "7/12℃",  "ts": 7,  "tr": 12, "dt": 5,  "cops": [10.20,  9.30,  8.35,  7.40,  6.50,  5.85], "pl_boost": 1.15, "source": "行业变频离心典型按7/12℃标准工况换算"},
    {"key": "常规变频离心机|12/18℃",   "type": "常规变频离心机",   "temp": "12/18℃", "ts": 12, "tr": 18, "dt": 6,  "cops": [12.40, 11.20,  9.95,  8.85,  7.80,  6.85], "pl_boost": 1.18, "source": "行业变频离心典型按12/18℃中温工况换算"},
    {"key": "常规变频离心机|15/21℃",   "type": "常规变频离心机",   "temp": "15/21℃", "ts": 15, "tr": 21, "dt": 6,  "cops": [14.80, 13.40, 11.90, 10.25,  8.85,  7.78], "pl_boost": 1.22, "source": "行业典型参考曲线: 变频离心机-1400/1800RT-21/15℃ (变频离心基准)"},
    {"key": "常规变频离心机|18/24℃",   "type": "常规变频离心机",   "temp": "18/24℃", "ts": 18, "tr": 24, "dt": 6,  "cops": [16.80, 15.20, 13.60, 11.95, 10.45,  9.02], "pl_boost": 1.24, "source": "行业典型参考曲线: 变频离心机-1400/1800RT-24/18℃ (变频离心基准)"},
    {"key": "常规变频离心机|27/37℃",   "type": "常规变频离心机",   "temp": "27/37℃", "ts": 27, "tr": 37, "dt": 10, "cops": [24.50, 22.80, 20.60, 18.60, 16.90, 15.44], "pl_boost": 1.18, "source": "行业典型参考曲线: 行业典型高温水离心机 1200RT高温水(COP=15.44)"},

    {"key": "高温水变频离心机|7/12℃",  "type": "高温水变频离心机", "temp": "7/12℃",  "ts": 7,  "tr": 12, "dt": 5,  "cops": [10.50,  9.50,  8.50,  7.55,  6.65,  5.95], "pl_boost": 1.15, "source": "行业高温水离心基准 7/12℃基准"},
    {"key": "高温水变频离心机|12/18℃", "type": "高温水变频离心机", "temp": "12/18℃", "ts": 12, "tr": 18, "dt": 6,  "cops": [12.80, 11.50, 10.20,  9.10,  8.00,  7.05], "pl_boost": 1.18, "source": "行业高温水离心基准 12/18℃基准"},
    {"key": "高温水变频离心机|15/21℃", "type": "高温水变频离心机", "temp": "15/21℃", "ts": 15, "tr": 21, "dt": 6,  "cops": [15.20, 13.70, 12.10, 10.50,  9.10,  7.95], "pl_boost": 1.22, "source": "行业高温水离心基准 15/21℃中温基准"},
    {"key": "高温水变频离心机|18/24℃", "type": "高温水变频离心机", "temp": "18/24℃", "ts": 18, "tr": 24, "dt": 6,  "cops": [17.20, 15.60, 13.90, 12.20, 10.70,  9.30], "pl_boost": 1.24, "source": "行业高温水离心基准 18/24℃高温基准"},
    {"key": "高温水变频离心机|27/37℃", "type": "高温水变频离心机", "temp": "27/37℃", "ts": 27, "tr": 37, "dt": 10, "cops": [24.50, 22.80, 20.60, 18.60, 16.90, 15.44], "pl_boost": 1.20, "source": "行业典型参考曲线: 行业典型高温水离心机 1200RT (27/37℃)"},
]
WC_COP_MAP = {r["key"]: r for r in WC_COP_DB}

AC_COP_DB = [
    {"key": "风冷磁悬浮冷机|7/12℃",   "type": "风冷磁悬浮冷机",   "temp": "7/12℃",  "ts": 7,  "tr": 12, "dt": 5,  "eers": [ 7.40,  6.50,  5.60,  4.85,  4.10, 3.45], "fc_dt": 6.0, "source": "行业风冷磁悬浮典型 7/12℃标准工况"},
    {"key": "风冷磁悬浮冷机|12/18℃",  "type": "风冷磁悬浮冷机",   "temp": "12/18℃", "ts": 12, "tr": 18, "dt": 6,  "eers": [ 9.20,  8.10,  6.95,  5.95,  5.05, 4.25], "fc_dt": 6.0, "source": "风冷磁悬浮12/18℃中温数据中心工况"},
    {"key": "风冷磁悬浮冷机|15/21℃",  "type": "风冷磁悬浮冷机",   "temp": "15/21℃", "ts": 15, "tr": 21, "dt": 6,  "eers": [10.60,  9.30,  8.00,  6.85,  5.75, 4.85], "fc_dt": 6.0, "source": "风冷磁悬浮15/21℃高效数据中心工况"},
    {"key": "风冷磁悬浮冷机|18/24℃",  "type": "风冷磁悬浮冷机",   "temp": "18/24℃", "ts": 18, "tr": 24, "dt": 6,  "eers": [12.10, 10.60,  9.15,  7.80,  6.55, 5.45], "fc_dt": 6.0, "source": "风冷磁悬浮18/24℃高温节能工况"},
    {"key": "风冷磁悬浮冷机|27/37℃",  "type": "风冷磁悬浮冷机",   "temp": "27/37℃", "ts": 27, "tr": 37, "dt": 10, "eers": [16.50, 14.20, 12.10, 10.10,  8.20, 6.51], "fc_dt": 6.0, "source": "行业典型参考曲线: 行业风冷磁悬浮基准 1685kW (27/37℃@35℃ EER=6.506)"},

    {"key": "风冷自然冷螺杆机|7/12℃", "type": "风冷自然冷螺杆机", "temp": "7/12℃",  "ts": 7,  "tr": 12, "dt": 5,  "eers": [ 6.20,  5.45,  4.75,  4.10,  3.50, 2.95], "fc_dt": 6.5, "source": "常规变频螺杆风冷自然冷7/12℃"},
    {"key": "风冷自然冷螺杆机|12/18℃","type": "风冷自然冷螺杆机", "temp": "12/18℃", "ts": 12, "tr": 18, "dt": 6,  "eers": [ 7.60,  6.70,  5.85,  5.05,  4.30, 3.65], "fc_dt": 6.5, "source": "常规变频螺杆风冷自然冷12/18℃"},
    {"key": "风冷自然冷螺杆机|15/21℃","type": "风冷自然冷螺杆机", "temp": "15/21℃", "ts": 15, "tr": 21, "dt": 6,  "eers": [ 8.75,  7.70,  6.70,  5.80,  4.95, 4.15], "fc_dt": 6.5, "source": "常规变频螺杆风冷自然冷15/21℃"},
    {"key": "风冷自然冷螺杆机|18/24℃","type": "风冷自然冷螺杆机", "temp": "18/24℃", "ts": 18, "tr": 24, "dt": 6,  "eers": [ 9.95,  8.75,  7.60,  6.55,  5.60, 4.70], "fc_dt": 6.5, "source": "常规变频螺杆风冷自然冷18/24℃"},
    {"key": "风冷自然冷螺杆机|27/37℃","type": "风冷自然冷螺杆机", "temp": "27/37℃", "ts": 27, "tr": 37, "dt": 10, "eers": [13.50, 11.80, 10.10,  8.50,  7.05, 5.65], "fc_dt": 6.5, "source": "高温风冷螺杆27/37℃工况"},
]
AC_COP_MAP = {r["key"]: r for r in AC_COP_DB}

VRF_COP_DB = [
    {"tier": "档1", "range": "Tdb ≤ 6.0℃",       "limit": 6.0,  "c100": 14.50, "c75": 26.50, "c50": 48.00, "spray_boost": 1.00, "spray_kgh": 0.0,    "mode": "低温氟泵自然冷/低压缩比", "source": "行业典型参考典型多联450kW(4~6℃)"},
    {"tier": "档2", "range": "6.0 < Tdb ≤ 10.0℃","limit": 10.0, "c100": 12.40, "c75": 16.50, "c50": 28.00, "spray_boost": 1.00, "spray_kgh": 0.0,    "mode": "低温氟泵混合/高效DX",     "source": "行业典型参考典型多联450kW(8~10℃)"},
    {"tier": "档3", "range": "10.0 < Tdb ≤ 15.0℃","limit": 15.0,"c100":  9.80, "c75": 12.20, "c50": 14.50, "spray_boost": 1.00, "spray_kgh": 0.0,    "mode": "过渡季高效磁悬浮DX",       "source": "行业典型参考典型多联450kW(12~14℃)"},
    {"tier": "档4", "range": "15.0 < Tdb ≤ 20.0℃","limit": 20.0,"c100":  7.80, "c75":  9.50, "c50": 11.20, "spray_boost": 1.00, "spray_kgh": 0.0,    "mode": "温和季磁悬浮DX",           "source": "行业典型参考典型多联450kW(16~20℃)"},
    {"tier": "档5", "range": "20.0 < Tdb ≤ 25.0℃","limit": 25.0,"c100":  6.40, "c75":  7.60, "c50":  8.40, "spray_boost": 1.00, "spray_kgh": 0.0,    "mode": "常规夏季磁悬浮DX",         "source": "行业典型参考典型多联450kW(22~24℃)"},
    {"tier": "档6", "range": "25.0 < Tdb ≤ 30.0℃","limit": 30.0,"c100":  5.55, "c75":  6.45, "c50":  6.85, "spray_boost": 1.03, "spray_kgh": 512.0,  "mode": "高温夏季磁悬浮DX",         "source": "行业典型参考典型多联450kW(26~30℃)"},
    {"tier": "档7", "range": "Tdb > 30.0℃",      "limit": 99.0, "c100":  5.20, "c75":  5.95, "c50":  6.30, "spray_boost": 1.08, "spray_kgh": 1100.0, "mode": "极端高温(可选微喷淋)",     "source": "行业典型参考典型多联450kW(32~36℃)"},
]

def get_default_config():
    rooms = [
        {"floor": "1F", "name": "1#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "1F", "name": "2#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "2F", "name": "1#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "2F", "name": "2#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "3F", "name": "1#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "3F", "name": "2#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "4F", "name": "1#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "4F", "name": "2#智算机房(950DT)", "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 100, "a_n": 48, "a_liq": 0.83, "b_kw": 24, "b_n": 12, "b_liq": 0.60, "c_kw": 18, "c_n": 12, "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 7, "ac_b": 2, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 8, "cdu_b": 2},
        {"floor": "5F", "name": "1#智算机房(风冷)",  "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 20,  "a_n": 161,"a_liq": 0.00, "b_kw": 0,  "b_n": 0,  "b_liq": 0.00, "c_kw": 0,  "c_n": 0,  "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 18,"ac_b": 4, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 0, "cdu_b": 0},
        {"floor": "5F", "name": "2#智算机房(风冷)",  "area": 850, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 20,  "a_n": 161,"a_liq": 0.00, "b_kw": 0,  "b_n": 0,  "b_liq": 0.00, "c_kw": 0,  "c_n": 0,  "c_liq": 0.0, "ac_type": "风墙/精密空调", "ac_cap": 200, "ac_pwr": 12.5, "ac_m": 18,"ac_b": 4, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 0, "cdu_b": 0},
        {"floor": "5F", "name": "3#智算机房(液冷A)", "area": 190, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 40,  "a_n": 18, "a_liq": 0.70, "b_kw": 0,  "b_n": 0,  "b_liq": 0.00, "c_kw": 0,  "c_n": 0,  "c_liq": 0.0, "ac_type": "列间/精密空调", "ac_cap": 120, "ac_pwr": 7.5,  "ac_m": 2, "ac_b": 1, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 1, "cdu_b": 1},
        {"floor": "5F", "name": "4#智算机房(液冷B)", "area": 190, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 40,  "a_n": 18, "a_liq": 0.70, "b_kw": 0,  "b_n": 0,  "b_liq": 0.00, "c_kw": 0,  "c_n": 0,  "c_liq": 0.0, "ac_type": "列间/精密空调", "ac_cap": 120, "ac_pwr": 7.5,  "ac_m": 2, "ac_b": 1, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 1, "cdu_b": 1},
        {"floor": "5F", "name": "5#智算机房(液冷C)", "area": 190, "height": 8.05, "env": 30, "light": 10, "people": 2, "a_kw": 40,  "a_n": 18, "a_liq": 0.70, "b_kw": 0,  "b_n": 0,  "b_liq": 0.00, "c_kw": 0,  "c_n": 0,  "c_liq": 0.0, "ac_type": "列间/精密空调", "ac_cap": 120, "ac_pwr": 7.5,  "ac_m": 2, "ac_b": 1, "cdu_cap": 600, "cdu_pwr": 12.5, "cdu_m": 1, "cdu_b": 1},
    ]
    elec_rooms = [
        {"floor": "1F", "name": "1F高低压配电及电池区", "area": 1840, "env": 28, "tx_kw": 720, "ups_kw": 260, "fix_kw": 60.4, "ac_type": "机房同源末端", "ac_cap": 120, "ac_pwr": 7.5, "ac_m": 10, "ac_b": 2},
        {"floor": "2F", "name": "2F高低压配电及电池区", "area": 1840, "env": 28, "tx_kw": 680, "ups_kw": 240, "fix_kw": 60.4, "ac_type": "机房同源末端", "ac_cap": 120, "ac_pwr": 7.5, "ac_m": 9,  "ac_b": 2},
        {"floor": "3F", "name": "3F高低压配电及电池区", "area": 1840, "env": 28, "tx_kw": 680, "ups_kw": 240, "fix_kw": 60.4, "ac_type": "机房同源末端", "ac_cap": 120, "ac_pwr": 7.5, "ac_m": 9,  "ac_b": 2},
        {"floor": "4F", "name": "4F高低压配电及电池区", "area": 1840, "env": 28, "tx_kw": 680, "ups_kw": 240, "fix_kw": 60.4, "ac_type": "机房同源末端", "ac_cap": 120, "ac_pwr": 7.5, "ac_m": 9,  "ac_b": 2},
        {"floor": "5F", "name": "5F高低压配电及电池区", "area": 1840, "env": 28, "tx_kw": 190, "ups_kw": 110, "fix_kw": 47.2, "ac_type": "机房同源末端", "ac_cap": 120, "ac_pwr": 7.5, "ac_m": 4,  "ac_b": 1},
    ]
    return {
        "project_name": "华南51MW智算中心暖通全耦合示例项目",
        "weather_id": "dongguan",
        "rooms": rooms,
        "elec_rooms": elec_rooms,
        "params": {
            "it_load_ratio": 1.0,
            "standby_mode": "冷备运行(N台满载)",
            "elec_ac_mode": "跟随主机房同源",
            "plf_mode": "快速系数模式",
            "plf_it_ups": 0.025,
            "plf_ac_ups": 0.0058,
            "plf_batt": 0.0014,
            "plf_tx": 0.0075,
            "plf_line": 0.010,
            "olf_light": 0.0042,
            "olf_power": 0.0029,
            "ach": 0.6,
            "fresh_flow_ratio": 1.0,
            "fresh_fan_pa": 1000,
            "fresh_fan_eff": 0.70,
            "fresh_cool_tdb": 25.0,
            "fresh_cool_h": 68.5,
            "fresh_out_w": 17.0,
            "fresh_cop": 3.2,
            "fresh_preheat_tdb": 5.0,
            "humid_d_min": 9.3,
            "humid_d_max": 11.9,
            "humid_kw_per_kg": 0.05,
            "dehumid_kw_per_kg": 0.453,
            "conc_n": 4.0,
            "tower_wt_yield": 0.95,
            "ro_yield": 0.75,
            "cond_recov": 0.0,
            "makeup_kwh_m3": 0.195,
            "humid_fan_kw": 0.35,
            "cdu_pwr_ratio": 0.0208333333,
            "plf_full": 0.063,
            "plf_fixed_share": 0.25,
            "olf_full": 0.015,
            "elec_price": 0.68,
            "water_price": 4.50,
            "carbon_factor": 0.5366,
            "tco_years": 10,
            "tes_minutes": 15,
            "tank_hours": 12,
        },
        "s1": {
            "mode": "闭式冷却塔直供",
            "dx_curve_mode": "实测17点水进温曲线(17~33℃)",
            "dt": 8.0,
            "hx_dt": 1.5,
            "dry_tdb": 0.0,
            "dry_approach": 8.0,
            "dry_max_tcw": 34.0,
            "min_tcw": 7.0,
            "dry_kwh_m3": 0.085,
            "pump_head": 38.0,
            "pump_eff": 0.85,
            "dx_fan_eer": 15.0,
            "dx_cop_limits": [5.0, 10.0, 15.0, 20.0, 25.0, 99.0],
            "dx_cops": [23.2, 18.1, 12.2, 10.2, 8.5, 5.8],
        },
        "s2": {
            "chiller_type": "磁悬浮变频离心机",
            "water_temp": "15/21℃",
            "tower_type": "开式冷却塔",
            "liq_mode": "独立冷塔直供液冷",
            "hx_dt": 1.5,
            "cw_dt": 6.0,
            "chwp_head": 36.0,
            "fan_eer": 18.0,
        },
        "s3": {
            "chiller_type": "风冷磁悬浮冷机",
            "water_temp": "15/21℃",
            "liq_tower_type": "闭式冷却塔",
            "liq_hx_dt": 1.5,
            "fc_eer": 26.0,
            "chwp_head": 36.0,
            "fan_eer": 18.0,
            "liq_dt": 8.0,
            "liq_dry_tdb": 5.0,
            "liq_pump_head": 35.0,
        },
        "s4": {
            "vendor": "典型磁悬浮多联(450kW)",
            "spray_mode": "不配置喷淋",
            "liq_tower_type": "闭式冷却塔",
            "liq_hx_dt": 1.5,
            "unit_cap": 450.0,
            "fan_eer": 20.0,
            "spray_tdb": 30.0,
            "spray_rate": 1.10,
            "liq_dt": 8.0,
            "liq_dry_tdb": 5.0,
            "liq_pump_head": 35.0,
        },
        "s5": {
            "vendor": "参考机型D",
            "unit_cap": 200.0,
            "liq_tower_type": "闭式冷却塔",
            "liq_hx_dt": 1.5,
            "liq_dt": 8.0,
            "liq_dry_tdb": 5.0,
            "liq_pump_head": 35.0,
        },
        "s6": {
            "unit_cap": 250.0,
            "liq_tower_type": "闭式冷却塔",
            "liq_hx_dt": 1.5,
            "liq_dt": 8.0,
            "liq_dry_tdb": 5.0,
            "liq_pump_head": 35.0,
        },
    }

def _build_water_treatment(peak_raw_h, peak_net_h, peak_ro_h, circ_flow, vol_basis, is_open_tower, tank_hours, is_dry_only=False):
    """Exact mirror of v3_sheets_core.add_water_treatment_block (9 items)."""
    items = []
    # 1. 12h raw water tank
    req1 = peak_raw_h * tank_hours
    spec1 = 500.0
    m1 = ceil_int(req1 / spec1) if req1 > 0 else 0
    items.append({"idx": 1, "name": "12h 应急市政原水蓄水池", "req": round(req1, 1), "unit": "m³", "spec": spec1, "pwr": 0.0, "main": m1, "bak": 0, "tot": m1, "cap": m1 * spec1, "price": 35.0, "capex": round(m1 * 35.0, 1), "note": "按100%满载夏季峰值小时原水量×12h分格核定"})
    # 2. 12h soft/RO tank
    req2 = peak_net_h * tank_hours
    spec2 = 500.0
    m2 = ceil_int(req2 / spec2) if req2 > 0 else 0
    items.append({"idx": 2, "name": "12h 应急净水/软化及RO水池", "req": round(req2, 1), "unit": "m³", "spec": spec2, "pwr": 0.0, "main": m2, "bak": 0, "tot": m2, "cap": m2 * spec2, "price": 40.0, "capex": round(m2 * 40.0, 1), "note": "按100%满载峰值净水×12h分格(软水+RO纯水池)"})
    # 3. UF
    req3 = peak_raw_h * 1.2
    spec3 = 50.0
    m3 = ceil_int(req3 / spec3) if req3 > 0 else 0
    b3 = 1 if m3 > 0 else 0
    items.append({"idx": 3, "name": "超滤装置 (UF预处理系统)", "req": round(req3, 1), "unit": "m³/h", "spec": spec3, "pwr": 7.5, "main": m3, "bak": b3, "tot": m3 + b3, "cap": m3 * spec3, "price": 28.0, "capex": round((m3 + b3) * 28.0, 1), "note": "去除原水悬浮物/胶体，按峰值原水×1.2选型(N+1)"})
    # 4. Na-ion Softener
    req4 = max(0.0, peak_net_h - peak_ro_h) * 1.2
    spec4 = 50.0
    m4 = ceil_int(req4 / spec4) if req4 > 0 else 0
    b4 = 1 if m4 > 0 else 0
    items.append({"idx": 4, "name": "全自动钠离子软化水装置", "req": round(req4, 1), "unit": "m³/h", "spec": spec4, "pwr": 4.0, "main": m4, "bak": b4, "tot": m4 + b4, "cap": m4 * spec4, "price": 18.0, "capex": round((m4 + b4) * 18.0, 1), "note": "去除钙镁离子防冷塔结垢，硬度≤0.03mmol/L"})
    # 5. RO Pure Water
    req5 = max(2.0, peak_ro_h * 1.2)
    spec5 = 5.0
    m5 = ceil_int(req5 / spec5) if req5 > 0 else 0
    b5 = 1 if m5 > 0 else 0
    items.append({"idx": 5, "name": "反渗透 RO 纯水机组(含CIP)", "req": round(req5, 1), "unit": "m³/h", "spec": spec5, "pwr": 11.0, "main": m5, "bak": b5, "tot": m5 + b5, "cap": m5 * spec5, "price": 25.0, "capex": round((m5 + b5) * 25.0, 1), "note": "供给恒湿机加湿+微喷淋+闭式系统初充纯水(≤10μS/cm)"})
    # 6. Auto Dosing
    req6 = 0.0 if is_dry_only else circ_flow
    spec6 = 2000.0
    m6 = ceil_int(req6 / spec6) if req6 > 0 else 0
    b6 = 1 if m6 > 0 else 0
    items.append({"idx": 6, "name": "全自动智能加药装置(三药桶+在线电导)", "req": round(req6, 1), "unit": "m³/h(服务)", "spec": spec6, "pwr": 4.0, "main": m6, "bak": b6, "tot": m6 + b6, "cap": m6 * spec6, "price": 16.0, "capex": round((m6 + b6) * 16.0, 1), "note": "缓蚀阻垢+氧化/非氧化杀菌+在线电导率自动排污"})
    # 7. Side-stream filter
    req7 = 0.0 if is_dry_only else circ_flow * (0.06 if is_open_tower else 0.04)
    spec7 = 100.0
    m7 = ceil_int(req7 / spec7) if req7 > 0 else 0
    b7 = 1 if m7 > 0 else 0
    items.append({"idx": 7, "name": "冷却水旁流过滤器(浅层砂滤/纤维球)", "req": round(req7, 1), "unit": "m³/h", "spec": spec7, "pwr": 11.0, "main": m7, "bak": b7, "tot": m7 + b7, "cap": m7 * spec7, "price": 22.0, "capex": round((m7 + b7) * 22.0, 1), "note": "开式塔按6%/闭式塔按4%旁滤，浊度≤5NTU"})
    # 8. Closed Expansion / Degassing
    req8 = vol_basis * 0.05 * 0.05
    spec8 = 5.0
    m8 = ceil_int(req8 / spec8) if req8 > 0 else 0
    items.append({"idx": 8, "name": "闭式自动定压补水排气装置(囊式罐+双泵)", "req": round(req8, 2), "unit": "m³/h", "spec": spec8, "pwr": 2.2, "main": m8, "bak": 0, "tot": m8, "cap": m8 * spec8, "price": 14.0, "capex": round(m8 * 14.0, 1), "note": "系统水容量按3min循环量、补水泵按5%核定"})
    # 9. VFD Booster Makeup Pump
    req9 = peak_net_h
    spec9 = 60.0
    m9 = ceil_int(req9 / spec9) if req9 > 0 else 0
    b9 = 1 if m9 > 0 else 0
    items.append({"idx": 9, "name": "变频补水供水机组(冷塔喷淋+加湿)", "req": round(req9, 1), "unit": "m³/h", "spec": spec9, "pwr": 15.0, "main": m9, "bak": b9, "tot": m9 + b9, "cap": m9 * spec9, "price": 18.0, "capex": round((m9 + b9) * 18.0, 1), "note": "一用一备/多用一备变频恒压补水机组(扬程50m)"})

    for it in items:
        it["ok"] = (it["cap"] >= it["req"] - 1e-6) if it["req"] > 0 else True
        it["status"] = "--" if it["req"] <= 0 else ("✓ 满足" if it["ok"] else "⚠ 欠配")
    tot_pwr = round(sum(it["pwr"] * it["main"] for it in items), 1)
    tot_cnt = sum(it["tot"] for it in items)
    tot_capex = round(sum(it["capex"] for it in items), 1)
    return {"items": items, "total_pwr": tot_pwr, "total_cnt": tot_cnt, "total_capex": tot_capex}


def run_full_simulation(cfg: dict, weather_obj: dict) -> dict:
    # Backwards-compatible default merge for V3 -> V4 configs
    _def = get_default_config()
    p = {**_def["params"], **cfg.get("params", {})}
    cfg = {
        **cfg,
        "params": p,
        "s1": {**_def["s1"], **cfg.get("s1", {})},
        "s2": {**_def["s2"], **cfg.get("s2", {})},
        "s3": {**_def["s3"], **cfg.get("s3", {})},
        "s4": {**_def["s4"], **cfg.get("s4", {})},
        "s5": {**_def["s5"], **cfg.get("s5", {})},
        "s6": {**_def["s6"], **cfg.get("s6", {})},
    }
    lr = float(p["it_load_ratio"])
    alt = float(weather_obj["altitude"])
    rho = round(1.182 * ((1.0 - 0.0000225577 * alt) ** 5.25588), 3)

    # ---- 1. Room & Electrical Loads + Terminal Checks (Sheet 02) ----
    room_rows = []
    tot_area = tot_ppl = tot_racks = 0
    tot_it = tot_it_liq = tot_it_wind = tot_it_liq_rack = tot_env = tot_lp = tot_q_wind_rm = tot_q_rm = tot_fa = 0.0
    tot_ac_m = tot_ac_b = tot_cdu_m = tot_cdu_b = 0
    tot_ac_cap = tot_cdu_cap = 0.0
    warn_rooms_ac = warn_rooms_cdu = 0

    for rm in cfg["rooms"]:
        area = float(rm.get("area", 0))
        h = float(rm.get("height", 8.05))
        env_w = float(rm.get("env", 30))
        lgt_w = float(rm.get("light", 10))
        ppl = int(rm.get("people", 0))
        ak, an, al = float(rm.get("a_kw", 0)), int(rm.get("a_n", 0)), float(rm.get("a_liq", 0))
        bk, bn, bl = float(rm.get("b_kw", 0)), int(rm.get("b_n", 0)), float(rm.get("b_liq", 0))
        ck, cn, cl = float(rm.get("c_kw", 0)), int(rm.get("c_n", 0)), float(rm.get("c_liq", 0))

        it_tot = ak * an + bk * bn + ck * cn
        it_liq = ak * an * al + bk * bn * bl + ck * cn * cl
        it_liq_rack = (ak * an if al > 0 else 0.0) + (bk * bn if bl > 0 else 0.0) + (ck * cn if cl > 0 else 0.0)
        it_wind = it_tot - it_liq
        q_env = area * env_w / 1000.0
        q_lp = area * lgt_w / 1000.0 + ppl * 0.1
        q_wind_req = it_wind + q_env + q_lp
        q_tot = it_tot + q_env + q_lp
        fa = math.ceil((area * h * float(p["ach"])) / 100.0) * 100.0 if area > 0 else 0.0

        ac_cap_u = float(rm.get("ac_cap", 200))
        ac_m = int(rm.get("ac_m", 0))
        ac_b = int(rm.get("ac_b", 0))
        ac_cap_tot = ac_cap_u * ac_m
        ac_ratio = (ac_cap_tot / q_wind_req) if q_wind_req > 0 else 0.0
        ac_ok = (ac_cap_tot >= q_wind_req - 1e-6) if q_wind_req > 0 else True
        if not ac_ok:
            warn_rooms_ac += 1
        ac_status = "--" if q_wind_req <= 0 else ("✓ 满足" if ac_ok else f"⚠ 欠配!差{q_wind_req - ac_cap_tot:.1f}kW")

        cdu_cap_u = float(rm.get("cdu_cap", 600))
        cdu_m = int(rm.get("cdu_m", 0))
        cdu_b = int(rm.get("cdu_b", 0))
        cdu_cap_tot = cdu_cap_u * cdu_m
        cdu_ratio = (cdu_cap_tot / it_liq) if it_liq > 0 else 0.0
        cdu_ok = (cdu_cap_tot >= it_liq - 1e-6) if it_liq > 0 else True
        if not cdu_ok:
            warn_rooms_cdu += 1
        cdu_status = "--" if it_liq <= 0 else ("✓ 满足" if cdu_ok else f"⚠ 欠配!差{it_liq - cdu_cap_tot:.1f}kW")

        room_rows.append({
            **rm,
            "it_tot": round(it_tot, 1), "it_liq": round(it_liq, 1), "it_wind": round(it_wind, 1),
            "q_env": round(q_env, 1), "q_lp": round(q_lp, 1), "q_wind_req": round(q_wind_req, 1),
            "q_tot": round(q_tot, 1), "fa": int(fa),
            "ac_cap_tot": round(ac_cap_tot, 1), "ac_ratio": round(ac_ratio, 2), "ac_ok": ac_ok, "ac_status": ac_status,
            "cdu_cap_tot": round(cdu_cap_tot, 1), "cdu_ratio": round(cdu_ratio, 2), "cdu_ok": cdu_ok, "cdu_status": cdu_status,
        })
        tot_area += area; tot_ppl += ppl; tot_racks += (an + bn + cn)
        tot_it += it_tot; tot_it_liq += it_liq; tot_it_wind += it_wind; tot_it_liq_rack += it_liq_rack
        tot_env += q_env; tot_lp += q_lp; tot_q_wind_rm += q_wind_req; tot_q_rm += q_tot; tot_fa += fa
        tot_ac_m += ac_m; tot_ac_b += ac_b; tot_ac_cap += ac_cap_tot
        tot_cdu_m += cdu_m; tot_cdu_b += cdu_b; tot_cdu_cap += cdu_cap_tot

    elec_rows = []
    tot_e_env = tot_e_fix = tot_e_dyn = tot_e_q = 0.0
    tot_e_m = tot_e_b = 0
    tot_e_cap = 0.0
    warn_elec = 0
    for er in cfg["elec_rooms"]:
        ea = float(er.get("area", 0))
        e_env = ea * float(er.get("env", 28)) / 1000.0
        e_dyn = float(er.get("tx_kw", 0)) + float(er.get("ups_kw", 0))
        e_fix = float(er.get("fix_kw", 0))
        e_q = e_env + e_dyn + e_fix
        em, eb, ecap_u = int(er.get("ac_m", 0)), int(er.get("ac_b", 0)), float(er.get("ac_cap", 120))
        ecap_tot = em * ecap_u
        eratio = (ecap_tot / e_q) if e_q > 0 else 0.0
        eok = (ecap_tot >= e_q - 1e-6) if e_q > 0 else True
        if not eok:
            warn_elec += 1
        elec_rows.append({
            **er,
            "q_env": round(e_env, 1), "q_dyn": round(e_dyn, 1), "q_tot": round(e_q, 1),
            "ac_cap_tot": round(ecap_tot, 1), "ac_ratio": round(eratio, 2), "ac_ok": eok,
            "ac_status": "--" if e_q <= 0 else ("✓ 满足" if eok else f"⚠ 欠配!差{e_q - ecap_tot:.1f}kW"),
        })
        tot_e_env += e_env; tot_e_fix += e_fix; tot_e_dyn += e_dyn; tot_e_q += e_q
        tot_e_m += em; tot_e_b += eb; tot_e_cap += ecap_tot

    it_run = tot_it * lr
    q_wind_design = tot_q_wind_rm + tot_e_q
    q_liq_design = tot_it_liq
    q_bldg_design = tot_q_rm + tot_e_q
    liq_ratio = (tot_it_liq_rack / tot_it) if tot_it > 0 else 0.0
    liq_heat_ratio = (tot_it_liq / tot_it) if tot_it > 0 else 0.0
    liq_hvac_ratio = (tot_it_liq / q_bldg_design) if q_bldg_design > 0 else 0.0
    total_wind_m = tot_ac_m + tot_e_m
    total_wind_b = tot_ac_b + tot_e_b
    all_terminals_ok = (warn_rooms_ac == 0 and warn_rooms_cdu == 0 and warn_elec == 0)

    # ---- 2. Sheet 07: 8760h Fresh Air & Humidifier Engine ----
    dates = weather_obj["dates"]
    months = weather_obj["months"]
    tdbs = weather_obj["tdb"]
    twbs = weather_obj["twb"]
    ws_arr = weather_obj["w"]
    hs = weather_obj["h"]

    fa_flow = tot_fa * float(p["fresh_flow_ratio"])
    fa_pa = float(p["fresh_fan_pa"])
    fa_eff = float(p["fresh_fan_eff"])
    fa_ctdb = float(p["fresh_cool_tdb"])
    fa_ch = float(p["fresh_cool_h"])
    fa_ow = float(p["fresh_out_w"])
    fa_cop = float(p["fresh_cop"])
    fa_ptdb = float(p["fresh_preheat_tdb"])
    d_min = float(p["humid_d_min"])
    d_max = float(p["humid_d_max"])
    h_kw_kg = float(p["humid_kw_per_kg"])
    dh_kw_kg = float(p["dehumid_kw_per_kg"])
    h_fan_u = float(p["humid_fan_kw"])

    # Pass 1: find max humid & dehumid to size humidifier count (exact Sheet 02 AG32 logic!)
    fa_n_arr = [0.0] * 8760
    hum_q_arr = [0.0] * 8760  # m3/h humidification water
    cond_s_arr = [0.0] * 8760  # m3/h total condensate
    hum_t_arr = [0.0] * 8760  # kW humidifier power

    max_hum_kgh = 0.0
    max_dehum_kgh = 0.0
    tot_precool_h = tot_preheat_h = tot_hum_h = tot_dehum_h = 0
    tot_hum_kg = tot_dehum_kg = tot_predehum_kg = 0.0

    # Store intermediate mode/qty for pass 2 power calc
    h_modes = [0] * 8760  # 0=stop, 1=hum, 2=dehum, 3=deadband
    h_qtys = [0.0] * 8760

    fa_fan_base = (fa_flow * fa_pa / (3600.0 * fa_eff * 1000.0)) if fa_flow > 0 else 0.0

    for i in range(8760):
        tdb = tdbs[i]
        w_out = ws_arr[i]
        h_out = hs[i]
        if fa_flow <= 0:
            fa_mode = 0
            w_in = w_out
            q_pc = q_ph = pre_dehum = fa_pwr = 0.0
        else:
            if tdb > fa_ctdb and h_out > fa_ch:
                fa_mode = 1  # precool
                tot_precool_h += 1
                w_in = min(w_out, fa_ow)
                q_pc = fa_flow * rho / 3600.0 * (h_out - fa_ch)
                q_ph = 0.0
            elif tdb < fa_ptdb:
                fa_mode = 2  # preheat
                tot_preheat_h += 1
                w_in = w_out
                q_pc = 0.0
                q_ph = fa_flow * rho * 1.005 / 3600.0 * (fa_ptdb - tdb)
            else:
                fa_mode = 3
                w_in = w_out
                q_pc = q_ph = 0.0
            pre_dehum = max(0.0, (w_out - w_in) * rho * fa_flow / 1000.0)
            fa_pwr = fa_fan_base + q_pc / fa_cop + q_ph
        fa_n_arr[i] = fa_pwr
        tot_predehum_kg += pre_dehum

        if fa_flow <= 0:
            h_modes[i] = 0
            hum_kg = dehum_kg = 0.0
        elif w_in < d_min:
            h_modes[i] = 1
            tot_hum_h += 1
            hum_kg = (d_min - w_in) * rho * fa_flow / 1000.0
            dehum_kg = 0.0
            h_qtys[i] = hum_kg
            if hum_kg > max_hum_kgh:
                max_hum_kgh = hum_kg
        elif w_in > d_max:
            h_modes[i] = 2
            tot_dehum_h += 1
            hum_kg = 0.0
            dehum_kg = (w_in - d_max) * rho * fa_flow / 1000.0 + tot_ppl * 0.167
            h_qtys[i] = dehum_kg
            if dehum_kg > max_dehum_kgh:
                max_dehum_kgh = dehum_kg
        else:
            h_modes[i] = 3
            hum_kg = dehum_kg = 0.0

        tot_hum_kg += hum_kg
        tot_dehum_kg += dehum_kg
        hum_q_arr[i] = hum_kg / 1000.0
        cond_s_arr[i] = (pre_dehum + dehum_kg) / 1000.0

    humid_main_cnt = max(ceil_int(max_dehum_kgh / 15.0), ceil_int(max_hum_kgh / 20.0)) if tot_fa > 0 else 0
    humid_base_fan = humid_main_cnt * h_fan_u
    for i in range(8760):
        hm = h_modes[i]
        if hm == 1:
            hum_t_arr[i] = h_qtys[i] * h_kw_kg + humid_base_fan
        elif hm == 2:
            hum_t_arr[i] = h_qtys[i] * dh_kw_kg + humid_base_fan
        elif hm == 3:
            hum_t_arr[i] = humid_base_fan * 0.3
        else:
            hum_t_arr[i] = 0.0

    fresh_air_summary = {
        "design_m3h": int(tot_fa),
        "total_wan_m3": round(fa_flow * 8760.0 / 10000.0, 1),
        "precool_h": tot_precool_h,
        "preheat_h": tot_preheat_h,
        "humid_h": tot_hum_h,
        "dehumid_h": tot_dehum_h,
        "max_humid_kgh": round(max_hum_kgh, 1),
        "max_dehumid_kgh": round(max_dehum_kgh, 1),
        "humid_t_yr": round(tot_hum_kg / 1000.0, 1),
        "dehumid_t_yr": round((tot_predehum_kg + tot_dehum_kg) / 1000.0, 1),
        "condensate_m3_yr": round(sum(cond_s_arr), 1),
        "fan_mwh": round(sum(fa_n_arr) / 1000.0, 1),
        "humid_mwh": round(sum(hum_t_arr) / 1000.0, 1),
        "humid_main_cnt": humid_main_cnt,
    }

    # Shared constants for 6 cold source 8760h simulations
    conc_n = float(p["conc_n"])
    conc_mult = conc_n / max(conc_n - 1.0, 0.1)
    wt_y = float(p["tower_wt_yield"])
    ro_y = float(p["ro_yield"])
    cond_rec = float(p["cond_recov"])
    mk_kwh = float(p["makeup_kwh_m3"])
    cdu_r = float(p["cdu_pwr_ratio"])
    if p.get("plf_mode") == "精细分项模式":
        plf_full = (
            float(p.get("plf_it_ups", 0.025))
            + float(p.get("plf_ac_ups", 0.0058))
            + float(p.get("plf_batt", 0.0014))
            + float(p.get("plf_tx", 0.0075))
            + float(p.get("plf_line", 0.010))
        )
        olf_full = float(p.get("olf_light", 0.0042)) + float(p.get("olf_power", 0.0029))
    else:
        plf_full = float(p["plf_full"])
        olf_full = float(p["olf_full"])
    plf_fix = float(p["plf_fixed_share"])
    e_price = float(p["elec_price"])
    w_price = float(p["water_price"])
    c_fac = float(p["carbon_factor"])
    tco_yr = int(p["tco_years"])
    tes_min = float(p["tes_minutes"])
    tank_hr = float(p["tank_hours"])

    # Standby mode & electrical room AC decoupling
    standby_mode = p.get("standby_mode", "冷备运行(N台满载)")
    is_hot_standby = (standby_mode == "热备运行(N+M全开均载)")
    hot_ratio = max(0.55, min(0.92, tot_ac_m / max(tot_ac_m + tot_ac_b, 1))) if tot_ac_m > 0 else 0.80
    eff_unit_lr = lr * (hot_ratio if is_hot_standby else 1.0)
    elec_ind_fp = (p.get("elec_ac_mode", "跟随主机房同源") == "配电间独立氟泵多联")

    plf_olf_hr = 0.0 if it_run <= 0 else (tot_it * plf_full * (plf_fix + (1.0 - plf_fix) * lr) + tot_it * olf_full * (0.5 + 0.5 * lr))
    cdu_pwr_hr = tot_it_liq * lr * cdu_r
    liq_it_run = tot_it_liq * lr
    wind_it_run = tot_it_wind * lr
    env_tot_ref = tot_env if elec_ind_fp else (tot_env + tot_e_env)
    fix_lp_e = tot_lp if elec_ind_fp else (tot_lp + tot_e_fix + tot_e_dyn * (plf_fix + (1.0 - plf_fix) * lr))
    q_wind_main_design = tot_q_wind_rm if elec_ind_fp else q_wind_design
    pl_pump = 0.3 + 0.7 * lr

    # Precompute hourly dedicated multi-fluoropump power for electrical rooms if decoupled
    elec_fp_host_arr = [0.0] * 8760
    elec_fp_fan_arr = [0.0] * 8760
    if elec_ind_fp and it_run > 0 and tot_e_q > 0:
        e_fix_run = tot_e_fix + tot_e_dyn * (plf_fix + (1.0 - plf_fix) * lr)
        for i in range(8760):
            tdb = tdbs[i]
            eq_h = max(0.0, tot_e_env * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + e_fix_run)
            ecop = lookup_multi_fp_cop("参考机型A", tdb, eff_unit_lr)
            ep_tot = eq_h / max(ecop, 1.0)
            ep_fan = min(ep_tot * 0.25, eq_h / 20.0)
            elec_fp_fan_arr[i] = ep_fan
            elec_fp_host_arr[i] = max(0.0, ep_tot - ep_fan)

    def k1_evap(tdb):
        if tdb <= 0.0:
            return 0.001
        if tdb <= 20.0:
            return 0.001 + 0.00002 * tdb
        if tdb <= 40.0:
            return 0.0014 + 0.00001 * (tdb - 20.0)
        return 0.0016

    def pack_scheme_result(sid, name, arch_desc, host_arr, fan_arr, twr_arr, pmp_arr, cdu_arr, aux_arr,
                           tot_arr, net_w_arr, raw_w_arr, cop_arr, mode_counts,
                           equip_main, equip_wt, cop_curve):
        it_mwh_yr = it_run * 8760.0 / 1000.0
        s_host = sum(host_arr) / 1000.0
        s_fan = sum(fan_arr) / 1000.0
        s_twr = sum(twr_arr) / 1000.0
        s_pmp = sum(pmp_arr) / 1000.0
        s_cdu = sum(cdu_arr) / 1000.0
        s_aux = sum(aux_arr) / 1000.0
        s_cool = s_host + s_fan + s_twr + s_pmp + s_cdu + s_aux
        s_plf = plf_olf_hr * 8760.0 / 1000.0
        s_tot = sum(tot_arr) / 1000.0

        pue = (s_tot / it_mwh_yr) if it_mwh_yr > 0 else 0.0
        clf = (s_cool / it_mwh_yr) if it_mwh_yr > 0 else 0.0
        pue_list = [(t / it_run) if it_run > 0 else 0.0 for t in tot_arr]
        pue_max = max(pue_list) if pue_list else 0.0
        pue_min = min(pue_list) if pue_list else 0.0

        s_net_w = sum(net_w_arr)
        s_raw_w = sum(raw_w_arr)
        wue_net = (s_net_w / it_mwh_yr) if it_mwh_yr > 0 else 0.0
        wue_raw = (s_raw_w / it_mwh_yr) if it_mwh_yr > 0 else 0.0
        max_hr_w = max(raw_w_arr) if raw_w_arr else 0.0

        # Sliding 12h & 24h peak raw water (crucial for IEC/AHU & emergency tank sizing)
        max_12h_w = 0.0
        max_24h_w = 0.0
        win12 = 0.0
        win24 = 0.0
        for idx_h in range(8760):
            v = raw_w_arr[idx_h]
            win12 += v
            win24 += v
            if idx_h >= 12:
                win12 -= raw_w_arr[idx_h - 12]
            if idx_h >= 24:
                win24 -= raw_w_arr[idx_h - 24]
            if win12 > max_12h_w:
                max_12h_w = win12
            if win24 > max_24h_w:
                max_24h_w = win24

        # Daily peak raw water
        max_day_w = 0.0
        cur_day = 0.0
        prev_d = None
        for idx_h in range(8760):
            if dates[idx_h] != prev_d or (idx_h % 24 == 0):
                cur_day = raw_w_arr[idx_h]
                prev_d = dates[idx_h]
            else:
                cur_day += raw_w_arr[idx_h]
            if cur_day > max_day_w:
                max_day_w = cur_day

        opex_wan = (s_tot * 1000.0 * e_price + s_raw_w * w_price) / 10000.0
        capex_m = equip_main["total_capex"]
        capex_w = equip_wt["total_capex"]
        capex_tot = round(capex_m + capex_w, 1)
        tco_wan = round(capex_tot + opex_wan * tco_yr, 1)
        carbon_t = round(s_tot * c_fac, 1)
        pos_cops = [c for c in cop_arr if c > 0]
        avg_cop = round(sum(pos_cops) / len(pos_cops), 2) if pos_cops else 0.0

        # Monthly aggregation
        m_cnt = [0] * 12
        m_tdb = [0.0] * 12
        m_twb = [0.0] * 12
        m_tot = [0.0] * 12
        m_raw = [0.0] * 12
        for idx_h in range(8760):
            mi = months[idx_h] - 1
            m_cnt[mi] += 1
            m_tdb[mi] += tdbs[idx_h]
            m_twb[mi] += twbs[idx_h]
            m_tot[mi] += tot_arr[idx_h]
            m_raw[mi] += raw_w_arr[idx_h]
        monthly = []
        for mi in range(12):
            hrs = m_cnt[mi] or 1
            it_m_mwh = hrs * it_run / 1000.0
            monthly.append({
                "month": mi + 1,
                "avg_tdb": round(m_tdb[mi] / hrs, 1),
                "avg_twb": round(m_twb[mi] / hrs, 1),
                "it_mwh": round(it_m_mwh, 1),
                "pue": round((m_tot[mi] / (it_m_mwh * 1000.0)) if it_m_mwh > 0 else 0.0, 4),
                "wue": round((m_raw[mi] / it_m_mwh) if it_m_mwh > 0 else 0.0, 4),
                "total_mwh": round(m_tot[mi] / 1000.0, 1),
                "raw_water_m3": round(m_raw[mi], 1),
            })

        breakdown = [
            {"label": "1. IT设备总能耗",          "mwh": round(it_mwh_yr, 1), "avg_kw": round(it_run, 1),                "share": round(it_mwh_yr / s_tot, 4) if s_tot else 0, "pue_delta": 1.0000},
            {"label": "2. 冷源主机 / 压机",        "mwh": round(s_host, 1),    "avg_kw": round(s_host * 1000 / 8760, 1),  "share": round(s_host / s_tot, 4) if s_tot else 0,    "pue_delta": round(s_host / it_mwh_yr, 4) if it_mwh_yr else 0},
            {"label": "3. 机房空调末端风机",       "mwh": round(s_fan, 1),     "avg_kw": round(s_fan * 1000 / 8760, 1),   "share": round(s_fan / s_tot, 4) if s_tot else 0,     "pue_delta": round(s_fan / it_mwh_yr, 4) if it_mwh_yr else 0},
            {"label": "4. 冷却塔 / 干冷器",        "mwh": round(s_twr, 1),     "avg_kw": round(s_twr * 1000 / 8760, 1),   "share": round(s_twr / s_tot, 4) if s_tot else 0,     "pue_delta": round(s_twr / it_mwh_yr, 4) if it_mwh_yr else 0},
            {"label": "5. 一次/二次/冷冻泵",       "mwh": round(s_pmp, 1),     "avg_kw": round(s_pmp * 1000 / 8760, 1),   "share": round(s_pmp / s_tot, 4) if s_tot else 0,     "pue_delta": round(s_pmp / it_mwh_yr, 4) if it_mwh_yr else 0},
            {"label": "6. 液冷 CDU 循环泵",        "mwh": round(s_cdu, 1),     "avg_kw": round(s_cdu * 1000 / 8760, 1),   "share": round(s_cdu / s_tot, 4) if s_tot else 0,     "pue_delta": round(s_cdu / it_mwh_yr, 4) if it_mwh_yr else 0},
            {"label": "7. 新风+恒湿+补水泵",       "mwh": round(s_aux, 1),     "avg_kw": round(s_aux * 1000 / 8760, 1),   "share": round(s_aux / s_tot, 4) if s_tot else 0,     "pue_delta": round(s_aux / it_mwh_yr, 4) if it_mwh_yr else 0},
            {"label": "8. 配电+照明动力(PLF+OLF)", "mwh": round(s_plf, 1),     "avg_kw": round(s_plf * 1000 / 8760, 1),   "share": round(s_plf / s_tot, 4) if s_tot else 0,     "pue_delta": round(s_plf / it_mwh_yr, 4) if it_mwh_yr else 0},
        ]

        return {
            "id": sid,
            "name": name,
            "arch": arch_desc,
            "kpis": {
                "pue": round(pue, 4),
                "pue_max": round(pue_max, 3),
                "pue_min": round(pue_min, 3),
                "clf": round(clf, 4),
                "wue_raw": round(wue_raw, 4),
                "wue_net": round(wue_net, 4),
                "total_gwh": round(s_tot / 1000.0, 2),
                "cooling_gwh": round(s_cool / 1000.0, 2),
                "raw_water_wan_m3": round(s_raw_w / 10000.0, 2),
                "net_water_wan_m3": round(s_net_w / 10000.0, 2),
                "wt_self_water_wan_m3": round((s_raw_w - s_net_w) / 10000.0, 2),
                "max_hour_water": round(max_hr_w, 2),
                "max_12h_water": round(max_12h_w, 1),
                "max_24h_water": round(max_24h_w, 1),
                "max_day_water": round(max_day_w, 1),
                "tank_12h_m3": round(max(max_hr_w * tank_hr, max_12h_w), 1),
                "opex_wan": round(opex_wan, 1),
                "capex_main_wan": round(capex_m, 1),
                "capex_wt_wan": round(capex_w, 1),
                "capex_total_wan": capex_tot,
                "tco_wan": tco_wan,
                "carbon_t": carbon_t,
                "avg_cop": avg_cop,
                "mode_counts": mode_counts,
                "awards": [],
            },
            "breakdown": breakdown,
            "monthly": monthly,
            "cop_curve": cop_curve,
            "equip_main": equip_main,
            "equip_wt": equip_wt,
        }

    # ==========================================================================
    # SCHEME 1: 风液同源 / 冷却塔 + 水冷DX双冷源系统 (03 + 08)
    # ==========================================================================
    s1 = cfg["s1"]
    s1_closed = (s1["mode"] == "闭式冷却塔直供")
    s1_use_real_17 = (s1.get("dx_curve_mode", "实测17点水进温曲线(17~33℃)") == "实测17点水进温曲线(17~33℃)")
    s1_dt = float(s1["dt"])
    s1_app = 2.5 if s1_closed else 3.5
    s1_hx = 0.0 if s1_closed else float(s1.get("hx_dt", 1.5))
    s1_min_tcw = float(s1["min_tcw"])
    s1_dry_tdb = float(s1["dry_tdb"])
    s1_dry_app = float(s1["dry_approach"])
    s1_dry_max = float(s1["dry_max_tcw"])
    s1_wet_kwh = 0.11 if s1_closed else 0.03
    s1_dry_kwh = float(s1["dry_kwh_m3"])
    s1_head = float(s1["pump_head"])
    s1_eff = float(s1["pump_eff"])
    s1_drift = 0.00005 if s1_closed else 0.0001
    s1_fan_eer = float(s1["dx_fan_eer"])
    s1_lims = s1["dx_cop_limits"]
    s1_cops = s1["dx_cops"]
    s1_tot_head = s1_head + (0.0 if s1_closed else 32.0)
    s1_denom = 1.0 - (s1_tot_head * pl_pump) / (1.163 * s1_dt * 367.0 * s1_eff)
    s1_hot_fan_scale = (hot_ratio ** 1.7) if is_hot_standby else 1.0
    s1_hot_cop_boost = (1.0 + (1.0 - hot_ratio) * 0.45) if is_hot_standby else 1.0

    h1_host, h1_fan, h1_twr, h1_pmp, h1_cdu, h1_aux, h1_tot = [], [], [], [], [], [], []
    h1_nw, h1_rw, h1_cop = [], [], []
    s1_dry_h = s1_wet_h = s1_fc_dx_h = 0
    for i in range(8760):
        tdb, twb = tdbs[i], twbs[i]
        dyn_g = 0.0 if it_run <= 0 else (env_tot_ref * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + fix_lp_e)
        q_w = 0.0 if it_run <= 0 else max(0.0, wind_it_run + dyn_g + hum_t_arr[i])
        is_dry = s1_closed and (tdb <= s1_dry_tdb) and (tdb + s1_dry_app <= s1_dry_max)
        if is_dry:
            s1_dry_h += 1
            tcw = max(s1_min_tcw, tdb + s1_dry_app)
        else:
            s1_wet_h += 1
            tcw = max(s1_min_tcw, twb + s1_app + s1_hx)
        if s1_use_real_17:
            # Real 17-pt DX dual-source curve (17..33C) already includes compressor + indoor fan!
            cop = lookup_dx_dual_cop(tcw) * s1_hot_cop_boost
            if tcw <= 18.0:
                s1_fc_dx_h += 1
            p_dx_all = q_w / max(cop, 1.0)
            p_fan_pure = q_w / (19.416 / s1_hot_fan_scale)
            p_fan = min(p_dx_all, p_fan_pure)
            p_dx = max(0.0, p_dx_all - p_fan)
        else:
            cop = s1_cops[-1]
            for lim, cv in zip(s1_lims, s1_cops):
                if tcw < lim:
                    cop = cv
                    break
            cop = cop * s1_hot_cop_boost
            p_dx = q_w / cop
            p_fan = (q_w / s1_fan_eer) * s1_hot_fan_scale
        z_rej = 0.0 if it_run <= 0 else (liq_it_run + cdu_pwr_hr + q_w + p_dx + p_fan) / s1_denom
        flow = z_rej / (1.163 * s1_dt)
        if is_dry:
            p_twr = flow * s1_dry_kwh * min(1.0, max(0.25, 1.0 - 0.03 * (s1_min_tcw - (tdb + s1_dry_app))))
        else:
            p_twr = flow * s1_wet_kwh * min(1.0, max(0.35, 1.0 - 0.03 * (s1_min_tcw - (twb + s1_app))))
        p_pmp = flow * s1_tot_head * pl_pump / (367.0 * s1_eff)
        evap = k1_evap(tdb) * z_rej / 1.163
        drft = flow * s1_drift
        t_edb = 0.0 if is_dry else max(evap + drft, evap * conc_mult)
        ccr = cond_s_arr[i] * cond_rec
        nw = max(0.0, t_edb - ccr) + hum_q_arr[i]
        rw = max(0.0, t_edb - ccr) / wt_y + hum_q_arr[i] / ro_y
        p_aux = fa_n_arr[i] + hum_t_arr[i] + rw * mk_kwh
        p_host_tot = p_dx + elec_fp_host_arr[i]
        p_fan_tot = p_fan + elec_fp_fan_arr[i]
        p_tot = it_run + p_host_tot + p_fan_tot + p_twr + p_pmp + cdu_pwr_hr + p_aux + plf_olf_hr
        h1_host.append(p_host_tot); h1_fan.append(p_fan_tot); h1_twr.append(p_twr); h1_pmp.append(p_pmp)
        h1_cdu.append(cdu_pwr_hr); h1_aux.append(p_aux); h1_tot.append(p_tot)
        h1_nw.append(nw); h1_rw.append(rw); h1_cop.append(cop)

    # S1 Main Equipment & Water Treatment (100% full load)
    s1_des_cop = lookup_dx_dual_cop(33.0) if s1_use_real_17 else s1_cops[-1]
    s1_q_rej = (q_wind_main_design * (1.0 + (1.0 / s1_des_cop if s1_use_real_17 else (1.0 / s1_des_cop + 1.0 / s1_fan_eer))) + q_liq_design * (1.0 + cdu_r)) * 1.04
    s1_cw_flow = s1_q_rej / (1.163 * s1_dt)
    s1_e_items = []
    # Tower
    t_req = s1_cw_flow * 1.3; t_spec = 800.0; t_m = ceil_int(t_req / t_spec); t_b = max(1, ceil_int(t_m / 6.0)) if t_m else 0
    t_pwr = gb_motor_kw(t_spec * s1_wet_kwh); t_pr = 65.0 if s1_closed else 30.0
    s1_e_items.append({"idx": 1, "name": "蒸发式闭式冷却塔" if s1_closed else "逆流开式冷却塔", "req": round(t_req, 1), "unit": "m³/h", "spec": t_spec, "pwr": t_pwr, "main": t_m, "bak": t_b, "tot": t_m + t_b, "cap": t_m * t_spec, "price": t_pr, "capex": round((t_m + t_b) * t_pr, 1), "ok": True, "status": "✓ 满足", "note": "冷却水量×1.3冗余，按国标电机自动匹配"})
    # HX
    hx_req = 0.0 if s1_closed else s1_q_rej * 1.1; hx_spec = 6000.0; hx_m = ceil_int(hx_req / hx_spec) if hx_req > 0 else 0; hx_b = max(1, ceil_int(hx_m / 6.0)) if hx_m else 0
    s1_hx_pr = round(24.0 * hx_price_multiplier(float(s1.get("hx_dt", 1.5))), 1)
    s1_e_items.append({"idx": 2, "name": f"自然/隔离板式换热器(端差{float(s1.get('hx_dt',1.5)):.1f}℃)", "req": round(hx_req, 1), "unit": "kW", "spec": hx_spec, "pwr": 0.0, "main": hx_m, "bak": hx_b, "tot": hx_m + hx_b, "cap": hx_m * hx_spec, "price": s1_hx_pr, "capex": round((hx_m + hx_b) * s1_hx_pr, 1), "ok": True, "status": "--" if hx_req <= 0 else "✓ 满足", "note": "闭式塔直供时为0；开式塔+板换自动激活，单价随端差联动"})
    # Primary pump
    p1_req = s1_cw_flow * 1.1; p1_spec = 750.0; p1_m = ceil_int(p1_req / p1_spec); p1_b = max(1, ceil_int(p1_m / 5.0)) if p1_m else 0
    p1_pwr = gb_motor_kw(p1_spec * (s1_head if s1_closed else 32.0) / (367.0 * s1_eff))
    s1_e_items.append({"idx": 3, "name": "一次变频冷却水泵", "req": round(p1_req, 1), "unit": "m³/h", "spec": p1_spec, "pwr": p1_pwr, "main": p1_m, "bak": p1_b, "tot": p1_m + p1_b, "cap": p1_m * p1_spec, "price": 16.0, "capex": round((p1_m + p1_b) * 16.0, 1), "ok": True, "status": "✓ 满足", "note": "循环水量×1.1冗余，变频运行"})
    # Secondary pump
    p2_req = 0.0 if s1_closed else s1_cw_flow * 1.1; p2_spec = 750.0; p2_m = ceil_int(p2_req / p2_spec) if p2_req > 0 else 0; p2_b = max(1, ceil_int(p2_m / 5.0)) if p2_m else 0
    p2_pwr = gb_motor_kw(p2_spec * s1_head / (367.0 * s1_eff)) if p2_m else 0.0
    s1_e_items.append({"idx": 4, "name": "二次变频冷却水泵(开式+板换用)", "req": round(p2_req, 1), "unit": "m³/h", "spec": p2_spec, "pwr": p2_pwr, "main": p2_m, "bak": p2_b, "tot": p2_m + p2_b, "cap": p2_m * p2_spec, "price": 16.0, "capex": round((p2_m + p2_b) * 16.0, 1), "ok": True, "status": "--" if p2_req <= 0 else "✓ 满足", "note": "闭式塔直供时为0；开式塔+板换自动激活"})
    # Terminals summary
    tm_m = total_wind_m + tot_cdu_m; tm_b = total_wind_b + tot_cdu_b
    s1_e_items.append({"idx": 5, "name": "末端汇总(水冷DX风墙+液冷CDU)", "req": round(q_bldg_design, 1), "unit": "kW", "spec": "-", "pwr": 0.0, "main": tm_m, "bak": tm_b, "tot": tm_m + tm_b, "cap": round(tot_ac_cap + tot_e_cap + tot_cdu_cap, 1), "price": 18.0, "capex": round((tm_m + tm_b) * 18.0, 1), "ok": all_terminals_ok, "status": "✓ 满足" if all_terminals_ok else "⚠ 欠配", "note": "自动汇总02表水冷DX风墙+液冷CDU总台数"})
    s1_equip_main = {"items": s1_e_items, "total_pwr": round(sum(x["pwr"] * x["main"] for x in s1_e_items), 1), "total_cnt": sum(x["tot"] for x in s1_e_items), "total_capex": round(sum(x["capex"] for x in s1_e_items), 1)}
    s1_peak_evap = 0.00156 * s1_q_rej / 1.163
    s1_peak_net = max(s1_peak_evap + s1_cw_flow * s1_drift, s1_peak_evap * conc_mult) + max_hum_kgh / 1000.0
    s1_peak_raw = max(s1_peak_evap + s1_cw_flow * s1_drift, s1_peak_evap * conc_mult) / wt_y + (max_hum_kgh / 1000.0) / ro_y
    s1_equip_wt = _build_water_treatment(s1_peak_raw, s1_peak_net, max_hum_kgh / 1000.0, s1_cw_flow, s1_cw_flow, not s1_closed, tank_hr)
    if s1_use_real_17:
        s1_curve = [{"label": f"{t}℃", "value": round(lookup_dx_dual_cop(float(t)) * s1_hot_cop_boost, 2)} for t in [17, 19, 21, 23, 25, 27, 29, 31, 33]]
        s1_mode_dict = {"DX全自然冷(≤18℃)": s1_fc_dx_h, "DX混合/补冷": max(0, 8760 - s1_fc_dx_h), "冷塔干运行": s1_dry_h}
        s1_arch = f"{s1['mode']} + 实测17点DX双冷源 (ΔT{s1_dt:.0f}℃)"
    else:
        s1_curve = [{"label": f"<{s1_lims[k]}℃" if k < 5 else "≥35℃", "value": round(s1_cops[k] * s1_hot_cop_boost, 2)} for k in range(6)]
        s1_mode_dict = {"湿运行": s1_wet_h, "干冷运行": s1_dry_h}
        s1_arch = f"{s1['mode']} + 自定义DX (ΔT{s1_dt:.0f}℃)"
    res_s1 = pack_scheme_result("s1", "方案1：风液同源/水冷DX", s1_arch,
                                h1_host, h1_fan, h1_twr, h1_pmp, h1_cdu, h1_aux, h1_tot, h1_nw, h1_rw, h1_cop,
                                s1_mode_dict, s1_equip_main, s1_equip_wt, s1_curve)

    # ==========================================================================
    # SCHEME 2: 离心/磁悬浮冷水机组 + 板换 + 冷却塔 (04 + 09)
    # ==========================================================================
    s2 = cfg["s2"]
    s2_rec = WC_COP_MAP.get(f"{s2['chiller_type']}|{s2['water_temp']}", WC_COP_DB[2])
    s2_ts, s2_tr, s2_ch_dt = float(s2_rec["ts"]), float(s2_rec["tr"]), float(s2_rec["dt"])
    s2_cops = s2_rec["cops"]
    s2_plb = float(s2_rec["pl_boost"])
    s2_open = (s2["tower_type"] == "开式冷却塔")
    s2_app = 3.5 if s2_open else 2.5
    s2_twr_kwh = 0.03 if s2_open else 0.11
    s2_drift = 0.0001 if s2_open else 0.00005
    s2_hx = float(s2["hx_dt"])
    s2_cw_dt = float(s2["cw_dt"])
    s2_chwp_h = float(s2["chwp_head"])
    s2_fan_eer = float(s2["fan_eer"])
    s2_unified = (s2["liq_mode"] == "由冷机统一供冷")
    s2_ceft_lims = [18.0, 21.0, 24.0, 27.0, 30.0, 99.0]

    h2_host, h2_fan, h2_twr, h2_pmp, h2_cdu, h2_aux, h2_tot = [], [], [], [], [], [], []
    h2_nw, h2_rw, h2_cop = [], [], []
    s2_fc_h = s2_hy_h = s2_mc_h = 0
    for i in range(8760):
        tdb, twb = tdbs[i], twbs[i]
        dyn_g = 0.0 if it_run <= 0 else (env_tot_ref * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + fix_lp_e)
        air_net = 0.0 if it_run <= 0 else max(0.0, wind_it_run + dyn_g + hum_t_arr[i])
        p_fan = (air_net / s2_fan_eer) * (hot_ratio ** 1.7 if is_hot_standby else 1.0)
        q_chw = 0.0 if it_run <= 0 else (air_net + p_fan + (liq_it_run + cdu_pwr_hr if s2_unified else 0.0))
        ceft = max(10.0, twb + s2_app)
        if ceft <= s2_ts - s2_hx:
            s2_fc_h += 1; beta = 0.0; cop = 0.0; p_ch = 0.0
        else:
            if ceft < s2_tr - s2_hx:
                s2_hy_h += 1
                beta = max(0.05, min(1.0, (ceft + s2_hx - s2_ts) / max(s2_ch_dt, 1.0)))
            else:
                s2_mc_h += 1
                beta = 1.0
            bcop = s2_cops[-1]
            for lim, cv in zip(s2_ceft_lims, s2_cops):
                if ceft <= lim:
                    bcop = cv
                    break
            pl_r = beta * eff_unit_lr
            pl_boost = 1.0 + (s2_plb - 1.0) * max(0.0, 1.0 - abs(pl_r - 0.55) / 0.45)
            cop = bcop * pl_boost
            p_ch = q_chw * beta / cop

        q_liq_ind = 0.0 if s2_unified else (liq_it_run + cdu_pwr_hr)
        z_rej = 0.0 if it_run <= 0 else (q_chw + p_ch + q_liq_ind) * 1.035
        f_chw = q_chw / (1.163 * max(s2_ch_dt, 1.0))
        f_cw_ch = (q_chw + p_ch) * 1.02 / (1.163 * s2_cw_dt)
        f_cw_liq = q_liq_ind * 1.02 / (1.163 * 8.0)
        p_twr = (f_cw_ch * s2_twr_kwh + f_cw_liq * 0.11) * min(1.0, max(0.35, 1.0 - 0.025 * (15.0 - twb)))
        p_pmp = (f_chw * s2_chwp_h + f_cw_ch * 32.0 + f_cw_liq * 35.0) * pl_pump / (367.0 * 0.85)
        evap = k1_evap(tdb) * z_rej / 1.163
        drft = f_cw_ch * s2_drift + f_cw_liq * 0.00005
        t_edb = max(evap + drft, evap * conc_mult)
        ccr = cond_s_arr[i] * cond_rec
        nw = max(0.0, t_edb - ccr) + hum_q_arr[i]
        rw = max(0.0, t_edb - ccr) / wt_y + hum_q_arr[i] / ro_y
        p_aux = fa_n_arr[i] + hum_t_arr[i] + rw * mk_kwh
        p_host_tot = p_ch + elec_fp_host_arr[i]
        p_fan_tot = p_fan + elec_fp_fan_arr[i]
        p_tot = it_run + p_host_tot + p_fan_tot + p_twr + p_pmp + cdu_pwr_hr + p_aux + plf_olf_hr
        h2_host.append(p_host_tot); h2_fan.append(p_fan_tot); h2_twr.append(p_twr); h2_pmp.append(p_pmp)
        h2_cdu.append(cdu_pwr_hr); h2_aux.append(p_aux); h2_tot.append(p_tot)
        h2_nw.append(nw); h2_rw.append(rw); h2_cop.append(cop)

    # S2 Main Equipment & Water Treatment
    s2_q_ch_des = q_wind_design * (1.0 + 1.0 / s2_fan_eer) * 1.05 + (q_liq_design * (1.0 + cdu_r) * 1.05 if s2_unified else 0.0)
    s2_q_liq_ind_des = 0.0 if s2_unified else q_liq_design * (1.0 + cdu_r)
    s2_f_chw_des = s2_q_ch_des / (1.163 * s2_ch_dt)
    s2_q_cw_ch = s2_q_ch_des * (1.0 + 1.0 / s2_cops[-1])
    s2_f_cw_ch = s2_q_cw_ch / (1.163 * s2_cw_dt)
    s2_f_cw_liq = s2_q_liq_ind_des / (1.163 * 8.0)

    s2_e_items = []
    # Chiller
    ch_spec = 4922.0; ch_m = ceil_int(s2_q_ch_des / ch_spec); ch_b = max(1, ceil_int(ch_m / 5.0)) if ch_m else 0
    ch_pwr = round(ch_spec / s2_cops[-1], 1)
    s2_e_items.append({"idx": 1, "name": f"{s2['chiller_type']} ({s2['water_temp']})", "req": round(s2_q_ch_des, 1), "unit": "kW", "spec": ch_spec, "pwr": ch_pwr, "main": ch_m, "bak": ch_b, "tot": ch_m + ch_b, "cap": ch_m * ch_spec, "price": 360.0, "capex": round((ch_m + ch_b) * 360.0, 1), "ok": True, "status": "✓ 满足", "note": f"1400RT=4922kW，32℃满载COP={s2_cops[-1]:.2f}"})
    # Plate HX
    hx2_req = s2_q_ch_des * 1.15; hx2_spec = 4922.0; hx2_m = ceil_int(hx2_req / hx2_spec); hx2_b = max(1, ceil_int(hx2_m / 5.0)) if hx2_m else 0
    s2_hx_pr = round(28.0 * hx_price_multiplier(s2_hx), 1)
    s2_e_items.append({"idx": 2, "name": f"自然冷却板式换热器(端差{s2_hx:.1f}℃)", "req": round(hx2_req, 1), "unit": "kW", "spec": hx2_spec, "pwr": 0.0, "main": hx2_m, "bak": hx2_b, "tot": hx2_m + hx2_b, "cap": hx2_m * hx2_spec, "price": s2_hx_pr, "capex": round((hx2_m + hx2_b) * s2_hx_pr, 1), "ok": True, "status": "✓ 满足", "note": f"低温季自然冷/串联预冷，端差{s2_hx:.1f}℃，面积与单价自动联动"})
    # CHW pump
    cp_req = s2_f_chw_des * 1.1; cp_spec = 800.0; cp_m = ceil_int(cp_req / cp_spec); cp_b = max(1, ceil_int(cp_m / 5.0)) if cp_m else 0
    s2_e_items.append({"idx": 3, "name": "冷冻水变频循环水泵", "req": round(cp_req, 1), "unit": "m³/h", "spec": cp_spec, "pwr": gb_motor_kw(cp_spec * s2_chwp_h / (367.0 * 0.85)), "main": cp_m, "bak": cp_b, "tot": cp_m + cp_b, "cap": cp_m * cp_spec, "price": 16.0, "capex": round((cp_m + cp_b) * 16.0, 1), "ok": True, "status": "✓ 满足", "note": f"按ΔT={s2_ch_dt:.0f}℃流量×1.1，扬程{s2_chwp_h:.0f}m"})
    # CW pump
    cwp_req = s2_f_cw_ch * 1.1; cwp_spec = 950.0; cwp_m = ceil_int(cwp_req / cwp_spec); cwp_b = max(1, ceil_int(cwp_m / 5.0)) if cwp_m else 0
    s2_e_items.append({"idx": 4, "name": "冷机侧冷却水变频泵", "req": round(cwp_req, 1), "unit": "m³/h", "spec": cwp_spec, "pwr": gb_motor_kw(cwp_spec * 32.0 / (367.0 * 0.85)), "main": cwp_m, "bak": cwp_b, "tot": cwp_m + cwp_b, "cap": cwp_m * cwp_spec, "price": 17.0, "capex": round((cwp_m + cwp_b) * 17.0, 1), "ok": True, "status": "✓ 满足", "note": "冷机排热ΔT6℃×1.1，扬程32m"})
    # Chiller tower
    ct_req = s2_f_cw_ch * 1.3; ct_spec = 950.0; ct_m = ceil_int(ct_req / ct_spec); ct_b = max(1, ceil_int(ct_m / 5.0)) if ct_m else 0
    ct_pr = 30.0 if s2_open else 68.0
    s2_e_items.append({"idx": 5, "name": f"冷机侧{s2['tower_type']}", "req": round(ct_req, 1), "unit": "m³/h", "spec": ct_spec, "pwr": gb_motor_kw(ct_spec * s2_twr_kwh), "main": ct_m, "bak": ct_b, "tot": ct_m + ct_b, "cap": ct_m * ct_spec, "price": ct_pr, "capex": round((ct_m + ct_b) * ct_pr, 1), "ok": True, "status": "✓ 满足", "note": "按冷却水量×1.3倍率冗余"})
    # Liq tower
    lt_req = s2_f_cw_liq * 1.32; lt_spec = 800.0; lt_m = ceil_int(lt_req / lt_spec) if lt_req > 0 else 0; lt_b = max(1, ceil_int(lt_m / 5.0)) if lt_m else 0
    s2_e_items.append({"idx": 6, "name": "液冷侧独立冷塔及循环泵(解耦用)", "req": round(lt_req, 1), "unit": "m³/h", "spec": lt_spec, "pwr": gb_motor_kw(lt_spec * (0.11 + 35.0 / (367.0 * 0.85))) if lt_m else 0.0, "main": lt_m, "bak": lt_b, "tot": lt_m + lt_b, "cap": lt_m * lt_spec, "price": 82.0, "capex": round((lt_m + lt_b) * 82.0, 1), "ok": True, "status": "--" if lt_req <= 0 else "✓ 满足", "note": "独立直供液冷32/40℃中温水；统一供冷时自动为0"})
    # TES Tank 15min
    tes_req = (s2_q_ch_des * (tes_min / 60.0)) / (1.163 * s2_ch_dt * 0.85)
    tes_spec = 150.0; tes_m = ceil_int(tes_req / tes_spec)
    s2_e_items.append({"idx": 7, "name": f"{int(tes_min)}min 应急闭式水蓄冷罐(连续供冷)", "req": round(tes_req, 1), "unit": "m³", "spec": tes_spec, "pwr": 0.0, "main": tes_m, "bak": 0, "tot": tes_m, "cap": tes_m * tes_spec, "price": 38.0, "capex": round(tes_m * 38.0, 1), "ok": True, "status": "✓ 满足", "note": f"有效系数0.85，保障断电切换连续供冷{int(tes_min)}min"})
    # Terminals
    s2_e_items.append({"idx": 8, "name": "末端汇总(冷冻水风墙+液冷CDU)", "req": round(q_bldg_design, 1), "unit": "kW", "spec": "-", "pwr": 0.0, "main": tm_m, "bak": tm_b, "tot": tm_m + tm_b, "cap": round(tot_ac_cap + tot_e_cap + tot_cdu_cap, 1), "price": 15.0, "capex": round((tm_m + tm_b) * 15.0, 1), "ok": all_terminals_ok, "status": "✓ 满足" if all_terminals_ok else "⚠ 欠配", "note": "自动汇总02表冷冻水风墙+液冷CDU总台数"})
    s2_equip_main = {"items": s2_e_items, "total_pwr": round(sum(x["pwr"] * x["main"] for x in s2_e_items), 1), "total_cnt": sum(x["tot"] for x in s2_e_items), "total_capex": round(sum(x["capex"] for x in s2_e_items), 1)}
    s2_peak_evap = 0.00156 * (s2_q_cw_ch + s2_q_liq_ind_des) / 1.163
    s2_peak_drft = s2_f_cw_ch * s2_drift + s2_f_cw_liq * 0.00005
    s2_peak_net = max(s2_peak_evap + s2_peak_drft, s2_peak_evap * conc_mult) + max_hum_kgh / 1000.0
    s2_peak_raw = max(s2_peak_evap + s2_peak_drft, s2_peak_evap * conc_mult) / wt_y + (max_hum_kgh / 1000.0) / ro_y
    s2_equip_wt = _build_water_treatment(s2_peak_raw, s2_peak_net, max_hum_kgh / 1000.0, s2_f_cw_ch + s2_f_cw_liq, s2_f_chw_des + s2_f_cw_liq, s2_open, tank_hr)
    s2_curve = [{"label": lbl, "value": val} for lbl, val in zip(["≤18℃", "18~21℃", "21~24℃", "24~27℃", "27~30℃", ">30℃"], s2_cops)]
    res_s2 = pack_scheme_result("s2", "方案2：离心冷机+板换+塔", f"{s2['chiller_type']} {s2['water_temp']} / {s2['tower_type']}",
                                h2_host, h2_fan, h2_twr, h2_pmp, h2_cdu, h2_aux, h2_tot, h2_nw, h2_rw, h2_cop,
                                {"完全自然冷": s2_fc_h, "部分自然冷": s2_hy_h, "纯机械制冷": s2_mc_h}, s2_equip_main, s2_equip_wt, s2_curve)

    # ==========================================================================
    # SCHEME 3: 风冷冷水机组 + 液冷侧冷却塔/干冷器 (05 + 10)
    # ==========================================================================
    s3 = cfg["s3"]
    s3_rec = AC_COP_MAP.get(f"{s3['chiller_type']}|{s3['water_temp']}", AC_COP_DB[2])
    s3_ts, s3_tr, s3_ch_dt = float(s3_rec["ts"]), float(s3_rec["tr"]), float(s3_rec["dt"])
    s3_eers = s3_rec["eers"]
    s3_fc_dt = float(s3_rec["fc_dt"])
    s3_fc_eer = float(s3["fc_eer"])
    s3_chwp_h = float(s3["chwp_head"])
    s3_fan_eer = float(s3["fan_eer"])
    s3_lt = s3["liq_tower_type"]
    s3_liq_dt = float(s3["liq_dt"])
    s3_lt_kwh = 0.11 if s3_lt == "闭式冷却塔" else (0.03 if s3_lt == "开式冷却塔+板换" else 0.180)
    s3_lt_drift = 0.00005 if s3_lt == "闭式冷却塔" else (0.0001 if s3_lt == "开式冷却塔+板换" else 0.0)
    s3_dry_tdb = float(s3["liq_dry_tdb"])
    s3_lp_h = float(s3["liq_pump_head"])
    s3_tdb_lims = [10.0, 15.0, 20.0, 25.0, 30.0, 99.0]

    h3_host, h3_fan, h3_twr, h3_pmp, h3_cdu, h3_aux, h3_tot = [], [], [], [], [], [], []
    h3_nw, h3_rw, h3_cop = [], [], []
    s3_fc_h = s3_hy_h = s3_mc_h = 0
    for i in range(8760):
        tdb, twb = tdbs[i], twbs[i]
        dyn_g = 0.0 if it_run <= 0 else (env_tot_ref * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + fix_lp_e)
        air_net = 0.0 if it_run <= 0 else max(0.0, wind_it_run + dyn_g + hum_t_arr[i])
        p_fan = (air_net / s3_fan_eer) * (hot_ratio ** 1.7 if is_hot_standby else 1.0)
        q_chw = 0.0 if it_run <= 0 else (air_net + p_fan)
        s3_hot_boost = (1.0 + (1.0 - hot_ratio) * 0.25) if is_hot_standby else 1.0
        if tdb <= s3_ts - s3_fc_dt:
            s3_fc_h += 1; eer = s3_fc_eer * s3_hot_boost
        else:
            beer = s3_eers[-1]
            for lim, ev in zip(s3_tdb_lims, s3_eers):
                if tdb <= lim:
                    beer = ev
                    break
            beer *= s3_hot_boost
            if tdb < s3_tr - s3_fc_dt:
                s3_hy_h += 1
                beta = max(0.05, min(1.0, (tdb + s3_fc_dt - s3_ts) / max(s3_ch_dt, 1.0)))
                eer = 1.0 / (beta / beer + (1.0 - beta) / (s3_fc_eer * s3_hot_boost))
            else:
                s3_mc_h += 1
                eer = beer
        p_ch = q_chw / eer if eer > 0 else 0.0
        q_liq_tot = (liq_it_run + cdu_pwr_hr) * 1.03
        f_liq = q_liq_tot / (1.163 * s3_liq_dt)
        f_chw = q_chw / (1.163 * max(s3_ch_dt, 1.0))
        is_wet = (tot_it_liq > 0) and (s3_lt != "闭式干冷器(无水)") and not (s3_lt == "闭式冷却塔" and tdb <= s3_dry_tdb)
        z_wet = q_liq_tot if is_wet else 0.0
        p_twr = f_liq * s3_lt_kwh * min(1.0, max(0.30, 1.0 - 0.025 * (15.0 - twb)))
        p_pmp = (f_chw * s3_chwp_h + f_liq * s3_lp_h * (2.0 if s3_lt == "开式冷却塔+板换" else 1.0)) * pl_pump / (367.0 * 0.85)
        if z_wet > 0:
            evap = k1_evap(tdb) * z_wet / 1.163
            drft = f_liq * s3_lt_drift
            t_edb = max(evap + drft, evap * conc_mult)
        else:
            t_edb = 0.0
        ccr = cond_s_arr[i] * cond_rec
        nw = max(0.0, t_edb - ccr) + hum_q_arr[i]
        rw = max(0.0, t_edb - ccr) / wt_y + hum_q_arr[i] / ro_y
        p_aux = fa_n_arr[i] + hum_t_arr[i] + rw * mk_kwh
        p_host_tot = p_ch + elec_fp_host_arr[i]
        p_fan_tot = p_fan + elec_fp_fan_arr[i]
        p_tot = it_run + p_host_tot + p_fan_tot + p_twr + p_pmp + cdu_pwr_hr + p_aux + plf_olf_hr
        h3_host.append(p_host_tot); h3_fan.append(p_fan_tot); h3_twr.append(p_twr); h3_pmp.append(p_pmp)
        h3_cdu.append(cdu_pwr_hr); h3_aux.append(p_aux); h3_tot.append(p_tot)
        h3_nw.append(nw); h3_rw.append(rw); h3_cop.append(eer)

    s3_q_ch_des = q_wind_design * (1.0 + 1.0 / s3_fan_eer) * 1.05
    s3_f_chw = s3_q_ch_des / (1.163 * s3_ch_dt)
    s3_q_liq_des = q_liq_design * (1.0 + cdu_r)
    s3_f_liq = s3_q_liq_des / (1.163 * s3_liq_dt)
    s3_e_items = []
    ac_spec = 1685.0; ac_m = ceil_int(s3_q_ch_des / ac_spec); ac_b = max(1, ceil_int(ac_m / 5.0)) if ac_m else 0
    s3_e_items.append({"idx": 1, "name": f"{s3['chiller_type']} ({s3['water_temp']})", "req": round(s3_q_ch_des, 1), "unit": "kW", "spec": ac_spec, "pwr": round(ac_spec / s3_eers[-1], 1), "main": ac_m, "bak": ac_b, "tot": ac_m + ac_b, "cap": ac_m * ac_spec, "price": 195.0, "capex": round((ac_m + ac_b) * 195.0, 1), "ok": True, "status": "✓ 满足", "note": f"对标行业风冷磁悬浮 1685kW，35℃额定EER={s3_eers[-1]:.2f}"})
    cp3_req = s3_f_chw * 1.1; cp3_spec = 500.0; cp3_m = ceil_int(cp3_req / cp3_spec); cp3_b = max(1, ceil_int(cp3_m / 5.0)) if cp3_m else 0
    s3_e_items.append({"idx": 2, "name": "冷冻水变频循环水泵", "req": round(cp3_req, 1), "unit": "m³/h", "spec": cp3_spec, "pwr": gb_motor_kw(cp3_spec * s3_chwp_h / (367.0 * 0.85)), "main": cp3_m, "bak": cp3_b, "tot": cp3_m + cp3_b, "cap": cp3_m * cp3_spec, "price": 13.0, "capex": round((cp3_m + cp3_b) * 13.0, 1), "ok": True, "status": "✓ 满足", "note": f"冷冻水ΔT={s3_ch_dt:.0f}℃×1.1，扬程{s3_chwp_h:.0f}m"})
    tes3_req = (s3_q_ch_des * (tes_min / 60.0)) / (1.163 * s3_ch_dt * 0.85); tes3_spec = 150.0; tes3_m = ceil_int(tes3_req / tes3_spec)
    s3_e_items.append({"idx": 3, "name": f"{int(tes_min)}min 应急闭式水蓄冷罐", "req": round(tes3_req, 1), "unit": "m³", "spec": tes3_spec, "pwr": 0.0, "main": tes3_m, "bak": 0, "tot": tes3_m, "cap": tes3_m * tes3_spec, "price": 38.0, "capex": round(tes3_m * 38.0, 1), "ok": True, "status": "✓ 满足", "note": "保障冷机重启期间连续供冷"})
    lt3_req = s3_f_liq * 1.32; lt3_spec = 800.0; lt3_m = ceil_int(lt3_req / lt3_spec) if lt3_req > 0 else 0; lt3_b = max(1, ceil_int(lt3_m / 5.0)) if lt3_m else 0
    lt3_pr = 65.0 if s3_lt == "闭式冷却塔" else (30.0 if s3_lt == "开式冷却塔+板换" else 72.0)
    s3_e_items.append({"idx": 4, "name": f"液冷侧{s3_lt}", "req": round(lt3_req, 1), "unit": "m³/h", "spec": lt3_spec, "pwr": gb_motor_kw(lt3_spec * s3_lt_kwh) if lt3_m else 0.0, "main": lt3_m, "bak": lt3_b, "tot": lt3_m + lt3_b, "cap": lt3_m * lt3_spec, "price": lt3_pr, "capex": round((lt3_m + lt3_b) * lt3_pr, 1), "ok": True, "status": "--" if lt3_req <= 0 else "✓ 满足", "note": "切换干冷器可实现全楼无水冷却"})
    hx3_req = s3_q_liq_des * 1.1 if s3_lt == "开式冷却塔+板换" else 0.0; hx3_spec = 6000.0; hx3_m = ceil_int(hx3_req / hx3_spec) if hx3_req > 0 else 0; hx3_b = 1 if hx3_m else 0
    s3_hx_pr = round(24.0 * hx_price_multiplier(float(s3.get("liq_hx_dt", 1.5))), 1)
    s3_e_items.append({"idx": 5, "name": f"液冷侧隔离板换(端差{float(s3.get('liq_hx_dt',1.5)):.1f}℃)", "req": round(hx3_req, 1), "unit": "kW", "spec": hx3_spec, "pwr": 0.0, "main": hx3_m, "bak": hx3_b, "tot": hx3_m + hx3_b, "cap": hx3_m * hx3_spec, "price": s3_hx_pr, "capex": round((hx3_m + hx3_b) * s3_hx_pr, 1), "ok": True, "status": "--" if hx3_req <= 0 else "✓ 满足", "note": "仅选开式冷却塔+板换时启用，单价随端差自动联动"})
    lp3_req = s3_f_liq * 1.1; lp3_spec = 750.0; lp3_m = ceil_int(lp3_req / lp3_spec) * (2 if s3_lt == "开式冷却塔+板换" else 1) if lp3_req > 0 else 0; lp3_b = max(1, ceil_int(lp3_m / 4.0)) if lp3_m else 0
    s3_e_items.append({"idx": 6, "name": "液冷侧一次/二次冷却水泵", "req": round(lp3_req, 1), "unit": "m³/h", "spec": lp3_spec, "pwr": gb_motor_kw(lp3_spec * s3_lp_h / (367.0 * 0.85)) if lp3_m else 0.0, "main": lp3_m, "bak": lp3_b, "tot": lp3_m + lp3_b, "cap": lp3_m * lp3_spec, "price": 16.0, "capex": round((lp3_m + lp3_b) * 16.0, 1), "ok": True, "status": "--" if lp3_req <= 0 else "✓ 满足", "note": "液冷侧变频循环水泵"})
    s3_e_items.append({"idx": 7, "name": "末端汇总(冷冻水风墙+液冷CDU)", "req": round(q_bldg_design, 1), "unit": "kW", "spec": "-", "pwr": 0.0, "main": tm_m, "bak": tm_b, "tot": tm_m + tm_b, "cap": round(tot_ac_cap + tot_e_cap + tot_cdu_cap, 1), "price": 15.0, "capex": round((tm_m + tm_b) * 15.0, 1), "ok": all_terminals_ok, "status": "✓ 满足" if all_terminals_ok else "⚠ 欠配", "note": "自动汇总02表末端台数"})
    s3_equip_main = {"items": s3_e_items, "total_pwr": round(sum(x["pwr"] * x["main"] for x in s3_e_items), 1), "total_cnt": sum(x["tot"] for x in s3_e_items), "total_capex": round(sum(x["capex"] for x in s3_e_items), 1)}
    s3_dry_only = (s3_lt == "闭式干冷器(无水)")
    s3_pe = 0.0 if s3_dry_only else (0.00156 * s3_q_liq_des / 1.163)
    s3_pd = 0.0 if s3_dry_only else (s3_f_liq * s3_lt_drift)
    s3_pn = (0.0 if s3_dry_only else max(s3_pe + s3_pd, s3_pe * conc_mult)) + max_hum_kgh / 1000.0
    s3_pr = (0.0 if s3_dry_only else max(s3_pe + s3_pd, s3_pe * conc_mult) / wt_y) + (max_hum_kgh / 1000.0) / ro_y
    s3_equip_wt = _build_water_treatment(s3_pr, s3_pn, max_hum_kgh / 1000.0, s3_f_liq, s3_f_chw + s3_f_liq, s3_lt == "开式冷却塔+板换", tank_hr, is_dry_only=s3_dry_only)
    s3_curve = [{"label": lbl, "value": val} for lbl, val in zip(["≤10℃", "10~15℃", "15~20℃", "20~25℃", "25~30℃", ">30℃"], s3_eers)]
    res_s3 = pack_scheme_result("s3", "方案3：风冷冷机+冷却塔", f"{s3['chiller_type']} {s3['water_temp']} / {s3_lt}",
                                h3_host, h3_fan, h3_twr, h3_pmp, h3_cdu, h3_aux, h3_tot, h3_nw, h3_rw, h3_cop,
                                {"完全自然冷": s3_fc_h, "部分自然冷": s3_hy_h, "纯机械制冷": s3_mc_h}, s3_equip_main, s3_equip_wt, s3_curve)

    # ==========================================================================
    # SCHEME 4: 风冷氟泵磁悬浮多联 (典型多联450kW + 参考机型A/B/C/D四组参考机型) (06 + 11)
    # ==========================================================================
    s4 = cfg["s4"]
    s4_vendor = s4.get("vendor", "典型磁悬浮多联(450kW)")
    s4_spray = (s4["spray_mode"] == "开启高温微喷淋")
    s4_lt = s4["liq_tower_type"]
    s4_ucap = float(s4["unit_cap"])
    s4_fan_eer = float(s4["fan_eer"])
    s4_stdb = float(s4["spray_tdb"])
    s4_srate = float(s4["spray_rate"])
    s4_liq_dt = float(s4["liq_dt"])
    s4_lt_kwh = 0.11 if s4_lt == "闭式冷却塔" else (0.03 if s4_lt == "开式冷却塔+板换" else 0.180)
    s4_lt_drift = 0.00005 if s4_lt == "闭式冷却塔" else (0.0001 if s4_lt == "开式冷却塔+板换" else 0.0)
    s4_dry_tdb = float(s4["liq_dry_tdb"])
    s4_lp_h = float(s4["liq_pump_head"])

    def _s4_xm450_cops(use_lr: float, use_spray: bool):
        out = []
        for row in VRF_COP_DB:
            if use_lr >= 0.75:
                base = row["c75"] + (use_lr - 0.75) / 0.25 * (row["c100"] - row["c75"])
            elif use_lr >= 0.50:
                base = row["c50"] + (use_lr - 0.50) / 0.25 * (row["c75"] - row["c50"])
            else:
                base = row["c50"]
            out.append(round(base * (row["spray_boost"] if use_spray else 1.0), 2))
        return out

    s4_active_cops = _s4_xm450_cops(eff_unit_lr, s4_spray)
    s4_lims = [r["limit"] for r in VRF_COP_DB]
    s4_is_xm = (s4_vendor == "典型磁悬浮多联(450kW)")
    s4_v_short = s4_vendor.replace("参考多联", "参考机型").replace("(多联氟泵)", "")

    h4_host, h4_fan, h4_twr, h4_pmp, h4_cdu, h4_aux, h4_tot = [], [], [], [], [], [], []
    h4_nw, h4_rw, h4_cop = [], [], []
    s4_fp_h = s4_sp_h = s4_dx_h = 0
    fp_thr = 8.0 if eff_unit_lr <= 0.75 else 6.0
    # Precompute liquid + aux arrays common to S4 vendor PK
    s4_q_w_arr = [0.0] * 8760
    s4_nonhost_arr = [0.0] * 8760
    for i in range(8760):
        tdb, twb = tdbs[i], twbs[i]
        dyn_g = 0.0 if it_run <= 0 else (env_tot_ref * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + fix_lp_e)
        q_w = 0.0 if it_run <= 0 else max(0.0, wind_it_run + dyn_g + hum_t_arr[i])
        s4_q_w_arr[i] = q_w
        if tdb <= fp_thr:
            s4_fp_h += 1; is_sp = False
        elif s4_spray and tdb >= s4_stdb:
            s4_sp_h += 1; is_sp = True
        else:
            s4_dx_h += 1; is_sp = False
        if s4_is_xm:
            cop = s4_active_cops[-1]
            for lim, cv in zip(s4_lims, s4_active_cops):
                if tdb <= lim:
                    cop = cv
                    break
            p_out = q_w / cop
            p_fan = (q_w / s4_fan_eer) * (hot_ratio ** 1.7 if is_hot_standby else 1.0)
        else:
            cop = lookup_multi_fp_cop(s4_v_short, tdb, eff_unit_lr) * (1.05 if is_sp else 1.0)
            p_v_tot = q_w / max(cop, 1.0)
            p_fan = min(p_v_tot * 0.25, (q_w / s4_fan_eer) * (hot_ratio ** 1.7 if is_hot_standby else 1.0))
            p_out = max(0.0, p_v_tot - p_fan)

        q_liq_tot = (liq_it_run + cdu_pwr_hr) * 1.03
        f_liq = q_liq_tot / (1.163 * s4_liq_dt)
        is_wet = (tot_it_liq > 0) and (s4_lt != "闭式干冷器(无水)") and not (s4_lt == "闭式冷却塔" and tdb <= s4_dry_tdb)
        z_wet = q_liq_tot if is_wet else 0.0
        p_twr = f_liq * s4_lt_kwh * min(1.0, max(0.30, 1.0 - 0.025 * (15.0 - twb)))
        p_pmp = f_liq * s4_lp_h * (2.0 if s4_lt == "开式冷却塔+板换" else 1.0) * pl_pump / (367.0 * 0.85)
        if z_wet > 0:
            evap = k1_evap(tdb) * z_wet / 1.163
            drft = f_liq * s4_lt_drift
            t_edb = max(evap + drft, evap * conc_mult)
        else:
            t_edb = 0.0
        spray_w = (q_w / 450.0) * s4_srate if is_sp else 0.0
        ccr = cond_s_arr[i] * cond_rec
        nw = max(0.0, t_edb - ccr) + spray_w + hum_q_arr[i]
        rw = max(0.0, t_edb - ccr) / wt_y + (spray_w + hum_q_arr[i]) / ro_y
        p_aux = fa_n_arr[i] + hum_t_arr[i] + rw * mk_kwh
        p_host_tot = p_out + elec_fp_host_arr[i]
        p_fan_tot = p_fan + elec_fp_fan_arr[i]
        base_other = it_run + p_twr + p_pmp + cdu_pwr_hr + p_aux + plf_olf_hr + elec_fp_host_arr[i] + elec_fp_fan_arr[i]
        s4_nonhost_arr[i] = base_other
        p_tot = base_other + p_out + p_fan
        h4_host.append(p_host_tot); h4_fan.append(p_fan_tot); h4_twr.append(p_twr); h4_pmp.append(p_pmp)
        h4_cdu.append(cdu_pwr_hr); h4_aux.append(p_aux); h4_tot.append(p_tot)
        h4_nw.append(nw); h4_rw.append(rw); h4_cop.append(cop)

    # S4 5-Vendor Quick PK (典型多联450kW + 4 vendors under current city & standby mode)
    s4_vendor_pk = []
    if it_run > 0:
        it_yr_kwh = it_run * 8760.0
        base_other_kwh = sum(s4_nonhost_arr)
        for vlabel in ["典型磁悬浮多联(450kW)", "参考多联A", "参考多联B", "参考多联C", "参考多联D"]:
            v_kwh = 0.0
            c_sum = 0.0
            if vlabel == "典型磁悬浮多联(450kW)":
                for i in range(8760):
                    tdb = tdbs[i]; q_w = s4_q_w_arr[i]
                    cv = s4_active_cops[-1]
                    for lim, cval in zip(s4_lims, s4_active_cops):
                        if tdb <= lim: cv = cval; break
                    pf = (q_w / s4_fan_eer) * (hot_ratio ** 1.7 if is_hot_standby else 1.0)
                    v_kwh += q_w / cv + pf
                    c_sum += cv
            else:
                vs = vlabel.replace("参考多联", "参考机型").replace("(多联氟泵)", "")
                for i in range(8760):
                    tdb = tdbs[i]; q_w = s4_q_w_arr[i]
                    sp_m = 1.05 if (s4_spray and tdb >= s4_stdb) else 1.0
                    cv = lookup_multi_fp_cop(vs, tdb, eff_unit_lr) * sp_m
                    v_kwh += q_w / max(cv, 1.0)
                    c_sum += cv
            vpue = (base_other_kwh + v_kwh) / it_yr_kwh
            s4_vendor_pk.append({
                "vendor": vlabel,
                "avg_cop": round(c_sum / 8760.0, 2),
                "pue": round(vpue, 4),
                "clf": round((base_other_kwh - it_yr_kwh - plf_olf_hr * 8760.0 + v_kwh) / it_yr_kwh, 4),
                "active": (vlabel == s4_vendor),
            })

    s4_q_vrf = q_wind_main_design * 1.05
    s4_q_liq_des = q_liq_design * (1.0 + cdu_r)
    s4_f_liq = s4_q_liq_des / (1.163 * s4_liq_dt)
    s4_e_items = []
    vrf_m = ceil_int(s4_q_vrf / s4_ucap); vrf_b = max(1, ceil_int(vrf_m / 5.0)) if vrf_m else 0
    s4_des_cop = s4_active_cops[-1] if s4_is_xm else lookup_multi_fp_cop(s4_v_short, 35.0, eff_unit_lr)
    s4_e_items.append({"idx": 1, "name": f"风冷氟泵多联室外主机({s4_vendor})", "req": round(s4_q_vrf, 1), "unit": "kW", "spec": s4_ucap, "pwr": round(s4_ucap / max(s4_des_cop, 1.0), 1), "main": vrf_m, "bak": vrf_b, "tot": vrf_m + vrf_b, "cap": vrf_m * s4_ucap, "price": 58.0, "capex": round((vrf_m + vrf_b) * 58.0, 1), "ok": True, "status": "✓ 满足", "note": "模块化氟泵多联(5+1冗余)，支持多厂家实测曲线切换"})
    in_spec = 200.0; in_m = ceil_int(q_wind_main_design / in_spec); in_b = max(2, ceil_int(in_m / 5.0)) if in_m else 0
    s4_e_items.append({"idx": 2, "name": "多联系统风墙/热管末端室内机", "req": round(q_wind_main_design, 1), "unit": "kW", "spec": in_spec, "pwr": round(in_spec / s4_fan_eer, 1), "main": in_m, "bak": in_b, "tot": in_m + in_b, "cap": in_m * in_spec, "price": 14.0, "capex": round((in_m + in_b) * 14.0, 1), "ok": True, "status": "✓ 满足", "note": f"室内风机EER={s4_fan_eer:.0f}(对标实测表5%功耗)"})
    lt4_req = s4_f_liq * 1.32; lt4_spec = 800.0; lt4_m = ceil_int(lt4_req / lt4_spec) if lt4_req > 0 else 0; lt4_b = max(1, ceil_int(lt4_m / 5.0)) if lt4_m else 0
    lt4_pr = 65.0 if s4_lt == "闭式冷却塔" else (30.0 if s4_lt == "开式冷却塔+板换" else 72.0)
    s4_e_items.append({"idx": 3, "name": f"液冷侧{s4_lt}", "req": round(lt4_req, 1), "unit": "m³/h", "spec": lt4_spec, "pwr": gb_motor_kw(lt4_spec * s4_lt_kwh) if lt4_m else 0.0, "main": lt4_m, "bak": lt4_b, "tot": lt4_m + lt4_b, "cap": lt4_m * lt4_spec, "price": lt4_pr, "capex": round((lt4_m + lt4_b) * lt4_pr, 1), "ok": True, "status": "--" if lt4_req <= 0 else "✓ 满足", "note": "切换干冷器可实现全风冷无水运行"})
    lp4_req = s4_f_liq * 1.1; lp4_spec = 750.0; lp4_m = ceil_int(lp4_req / lp4_spec) * (2 if s4_lt == "开式冷却塔+板换" else 1) if lp4_req > 0 else 0; lp4_b = max(1, ceil_int(lp4_m / 4.0)) if lp4_m else 0
    hx4_req = s4_q_liq_des * 1.1 if s4_lt == "开式冷却塔+板换" else 0.0; hx4_spec = 6000.0; hx4_m = ceil_int(hx4_req / hx4_spec) if hx4_req > 0 else 0; hx4_b = 1 if hx4_m else 0
    s4_e_items.append({"idx": 4, "name": f"液冷侧隔离板换及一/二次泵(端差{float(s4.get('liq_hx_dt',1.5)):.1f}℃)", "req": round(lp4_req, 1), "unit": "m³/h", "spec": lp4_spec, "pwr": gb_motor_kw(lp4_spec * s4_lp_h / (367.0 * 0.85)) if lp4_m else 0.0, "main": lp4_m, "bak": lp4_b, "tot": lp4_m + lp4_b, "cap": lp4_m * lp4_spec, "price": 20.0, "capex": round((lp4_m + lp4_b) * 20.0, 1), "ok": True, "status": "--" if lp4_req <= 0 else "✓ 满足", "note": "液冷侧变频循环泵及隔离板换"})
    s4_e_items.append({"idx": 5, "name": "液冷末端 CDU 分配单元(联动02表)", "req": round(q_liq_design, 1), "unit": "kW", "spec": 600.0, "pwr": 12.5, "main": tot_cdu_m, "bak": tot_cdu_b, "tot": tot_cdu_m + tot_cdu_b, "cap": round(tot_cdu_cap, 1), "price": 22.0, "capex": round((tot_cdu_m + tot_cdu_b) * 22.0, 1), "ok": warn_rooms_cdu == 0, "status": "✓ 满足" if warn_rooms_cdu == 0 else "⚠ 欠配", "note": "自动汇总02表液冷CDU台数"})
    s4_equip_main = {"items": s4_e_items, "total_pwr": round(sum(x["pwr"] * x["main"] for x in s4_e_items), 1), "total_cnt": sum(x["tot"] for x in s4_e_items), "total_capex": round(sum(x["capex"] for x in s4_e_items), 1)}
    s4_dry_only = (s4_lt == "闭式干冷器(无水)") or (tot_it_liq <= 0)
    s4_pe = 0.0 if s4_dry_only else (0.00156 * s4_q_liq_des / 1.163)
    s4_pd = 0.0 if s4_dry_only else (s4_f_liq * s4_lt_drift)
    s4_peak_ro = max_hum_kgh / 1000.0 + ((q_wind_main_design / 450.0) * s4_srate if s4_spray else 0.0)
    s4_pn = (0.0 if s4_dry_only else max(s4_pe + s4_pd, s4_pe * conc_mult)) + s4_peak_ro
    s4_pr = (0.0 if s4_dry_only else max(s4_pe + s4_pd, s4_pe * conc_mult) / wt_y) + s4_peak_ro / ro_y
    s4_equip_wt = _build_water_treatment(s4_pr, s4_pn, s4_peak_ro, s4_f_liq, s4_f_liq, s4_lt == "开式冷却塔+板换", tank_hr, is_dry_only=s4_dry_only)
    if s4_is_xm:
        s4_curve = [{"label": r["range"], "value": s4_active_cops[k]} for k, r in enumerate(VRF_COP_DB)]
    else:
        s4_curve = [{"label": f"{t}℃", "value": round(lookup_multi_fp_cop(s4_v_short, float(t), eff_unit_lr), 2)} for t in [6, 10, 15, 20, 25, 30, 35]]
    res_s4 = pack_scheme_result("s4", "方案4：风冷氟泵磁悬浮多联", f"{s4_vendor}({s4['spray_mode']}) / {s4_lt}",
                                h4_host, h4_fan, h4_twr, h4_pmp, h4_cdu, h4_aux, h4_tot, h4_nw, h4_rw, h4_cop,
                                {"低温氟泵自然冷": s4_fp_h, "喷淋增效DX": s4_sp_h, "磁悬浮DX": s4_dx_h}, s4_equip_main, s4_equip_wt, s4_curve)
    res_s4["vendor_pk"] = s4_vendor_pk

    # ==========================================================================
    # SCHEME 5 (NEW V4): 一拖一风冷氟泵精密空调 (SHU 200kW · 四组参考机型二维矩阵)
    # ==========================================================================
    s5 = cfg["s5"]
    s5_vendor = s5.get("vendor", "参考机型D")
    s5_ucap = float(s5.get("unit_cap", 200.0))
    s5_lt = s5.get("liq_tower_type", "闭式冷却塔")
    s5_liq_dt = float(s5.get("liq_dt", 8.0))
    s5_lt_kwh = 0.11 if s5_lt == "闭式冷却塔" else (0.03 if s5_lt == "开式冷却塔+板换" else 0.180)
    s5_lt_drift = 0.00005 if s5_lt == "闭式冷却塔" else (0.0001 if s5_lt == "开式冷却塔+板换" else 0.0)
    s5_dry_tdb = float(s5.get("liq_dry_tdb", 5.0))
    s5_lp_h = float(s5.get("liq_pump_head", 35.0))
    s5_load_pct = eff_unit_lr * 100.0

    h5_host, h5_fan, h5_twr, h5_pmp, h5_cdu, h5_aux, h5_tot = [], [], [], [], [], [], []
    h5_nw, h5_rw, h5_cop = [], [], []
    s5_fp_h = s5_mix_h = s5_dx_h = 0
    s5_qw_arr = [0.0] * 8760
    s5_other_arr = [0.0] * 8760
    for i in range(8760):
        tdb, twb = tdbs[i], twbs[i]
        dyn_g = 0.0 if it_run <= 0 else (env_tot_ref * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + fix_lp_e)
        q_w = 0.0 if it_run <= 0 else max(0.0, wind_it_run + dyn_g + hum_t_arr[i])
        s5_qw_arr[i] = q_w
        if tdb <= 8.0:
            s5_fp_h += 1
        elif tdb <= 18.0:
            s5_mix_h += 1
        else:
            s5_dx_h += 1
        cop = lookup_shu_cop(s5_vendor, tdb, s5_load_pct)
        p_shu_tot = q_w / max(cop, 1.0)
        p_fan = min(p_shu_tot * 0.28, (q_w / 18.0) * (hot_ratio ** 1.7 if is_hot_standby else 1.0))
        p_out = max(0.0, p_shu_tot - p_fan)

        q_liq_tot = (liq_it_run + cdu_pwr_hr) * 1.03
        f_liq = q_liq_tot / (1.163 * s5_liq_dt)
        is_wet = (tot_it_liq > 0) and (s5_lt != "闭式干冷器(无水)") and not (s5_lt == "闭式冷却塔" and tdb <= s5_dry_tdb)
        z_wet = q_liq_tot if is_wet else 0.0
        p_twr = f_liq * s5_lt_kwh * min(1.0, max(0.30, 1.0 - 0.025 * (15.0 - twb)))
        p_pmp = f_liq * s5_lp_h * (2.0 if s5_lt == "开式冷却塔+板换" else 1.0) * pl_pump / (367.0 * 0.85)
        if z_wet > 0:
            evap = k1_evap(tdb) * z_wet / 1.163
            drft = f_liq * s5_lt_drift
            t_edb = max(evap + drft, evap * conc_mult)
        else:
            t_edb = 0.0
        ccr = cond_s_arr[i] * cond_rec
        nw = max(0.0, t_edb - ccr) + hum_q_arr[i]
        rw = max(0.0, t_edb - ccr) / wt_y + hum_q_arr[i] / ro_y
        p_aux = fa_n_arr[i] + hum_t_arr[i] + rw * mk_kwh
        p_host_tot = p_out + elec_fp_host_arr[i]
        p_fan_tot = p_fan + elec_fp_fan_arr[i]
        base_other = it_run + p_twr + p_pmp + cdu_pwr_hr + p_aux + plf_olf_hr + elec_fp_host_arr[i] + elec_fp_fan_arr[i]
        s5_other_arr[i] = base_other
        p_tot = base_other + p_shu_tot
        h5_host.append(p_host_tot); h5_fan.append(p_fan_tot); h5_twr.append(p_twr); h5_pmp.append(p_pmp)
        h5_cdu.append(cdu_pwr_hr); h5_aux.append(p_aux); h5_tot.append(p_tot)
        h5_nw.append(nw); h5_rw.append(rw); h5_cop.append(cop)

    # S5 4-Vendor Cold vs Hot Standby PK Table
    s5_vendor_pk = []
    if it_run > 0:
        it_yr_kwh = it_run * 8760.0
        base_other_kwh = sum(s5_other_arr)
        for vname in ["参考机型A", "参考机型B", "参考机型C", "参考机型D"]:
            cold_kwh = hot_kwh = c_cold = c_hot = 0.0
            hot_lp = lr * hot_ratio * 100.0
            cold_lp = lr * 100.0
            for i in range(8760):
                tdb = tdbs[i]; q_w = s5_qw_arr[i]
                cc = lookup_shu_cop(vname, tdb, cold_lp)
                ch = lookup_shu_cop(vname, tdb, hot_lp)
                cold_kwh += q_w / max(cc, 1.0); c_cold += cc
                hot_kwh += q_w / max(ch, 1.0); c_hot += ch
            pue_cold = (base_other_kwh + cold_kwh) / it_yr_kwh
            pue_hot = (base_other_kwh + hot_kwh) / it_yr_kwh
            s5_vendor_pk.append({
                "vendor": vname,
                "cop_cold": round(c_cold / 8760.0, 2),
                "pue_cold": round(pue_cold, 4),
                "cop_hot": round(c_hot / 8760.0, 2),
                "pue_hot": round(pue_hot, 4),
                "hot_delta": round(pue_hot - pue_cold, 4),
                "active": (vname == s5_vendor),
            })

    s5_q_shu = q_wind_main_design * 1.05
    s5_q_liq_des = q_liq_design * (1.0 + cdu_r)
    s5_f_liq = s5_q_liq_des / (1.163 * s5_liq_dt)
    s5_e_items = []
    shu_m = ceil_int(s5_q_shu / s5_ucap); shu_b = max(2, ceil_int(shu_m / 4.0)) if shu_m else 0
    shu_cop35 = lookup_shu_cop(s5_vendor, 35.0, 100.0)
    s5_e_items.append({"idx": 1, "name": f"一拖一风冷氟泵精密空调({s5_vendor} SHU{int(s5_ucap)})", "req": round(s5_q_shu, 1), "unit": "kW", "spec": s5_ucap, "pwr": round(s5_ucap / max(shu_cop35, 1.0), 1), "main": shu_m, "bak": shu_b, "tot": shu_m + shu_b, "cap": shu_m * s5_ucap, "price": 42.0, "capex": round((shu_m + shu_b) * 42.0, 1), "ok": True, "status": "✓ 满足", "note": f"一拖一独立冷媒回路(4+1冗余)，35℃满载整机COP={shu_cop35:.2f}，含室内机+室外机"})
    lt5_req = s5_f_liq * 1.32; lt5_spec = 800.0; lt5_m = ceil_int(lt5_req / lt5_spec) if lt5_req > 0 else 0; lt5_b = max(1, ceil_int(lt5_m / 5.0)) if lt5_m else 0
    lt5_pr = 65.0 if s5_lt == "闭式冷却塔" else (30.0 if s5_lt == "开式冷却塔+板换" else 72.0)
    s5_e_items.append({"idx": 2, "name": f"液冷侧{s5_lt}", "req": round(lt5_req, 1), "unit": "m³/h", "spec": lt5_spec, "pwr": gb_motor_kw(lt5_spec * s5_lt_kwh) if lt5_m else 0.0, "main": lt5_m, "bak": lt5_b, "tot": lt5_m + lt5_b, "cap": lt5_m * lt5_spec, "price": lt5_pr, "capex": round((lt5_m + lt5_b) * lt5_pr, 1), "ok": True, "status": "--" if lt5_req <= 0 else "✓ 满足", "note": "纯风冷项目自动为0；风液混布时服务液冷CDU"})
    lp5_req = s5_f_liq * 1.1; lp5_spec = 750.0; lp5_m = ceil_int(lp5_req / lp5_spec) * (2 if s5_lt == "开式冷却塔+板换" else 1) if lp5_req > 0 else 0; lp5_b = max(1, ceil_int(lp5_m / 4.0)) if lp5_m else 0
    hx5_req = s5_q_liq_des * 1.1 if s5_lt == "开式冷却塔+板换" else 0.0; hx5_spec = 6000.0; hx5_m = ceil_int(hx5_req / hx5_spec) if hx5_req > 0 else 0; hx5_b = 1 if hx5_m else 0
    s5_e_items.append({"idx": 3, "name": f"液冷侧隔离板换及一/二次泵(端差{float(s5.get('liq_hx_dt',1.5)):.1f}℃)", "req": round(lp5_req, 1), "unit": "m³/h", "spec": lp5_spec, "pwr": gb_motor_kw(lp5_spec * s5_lp_h / (367.0 * 0.85)) if lp5_m else 0.0, "main": lp5_m, "bak": lp5_b, "tot": lp5_m + lp5_b, "cap": lp5_m * lp5_spec, "price": 20.0, "capex": round((lp5_m + lp5_b) * 20.0, 1), "ok": True, "status": "--" if lp5_req <= 0 else "✓ 满足", "note": "液冷侧变频循环泵及隔离板换"})
    s5_e_items.append({"idx": 4, "name": "液冷末端 CDU 分配单元(联动02表)", "req": round(q_liq_design, 1), "unit": "kW", "spec": 600.0, "pwr": 12.5, "main": tot_cdu_m, "bak": tot_cdu_b, "tot": tot_cdu_m + tot_cdu_b, "cap": round(tot_cdu_cap, 1), "price": 22.0, "capex": round((tot_cdu_m + tot_cdu_b) * 22.0, 1), "ok": warn_rooms_cdu == 0, "status": "--" if q_liq_design <= 0 else ("✓ 满足" if warn_rooms_cdu == 0 else "⚠ 欠配"), "note": "自动汇总02表液冷CDU台数"})
    s5_equip_main = {"items": s5_e_items, "total_pwr": round(sum(x["pwr"] * x["main"] for x in s5_e_items), 1), "total_cnt": sum(x["tot"] for x in s5_e_items), "total_capex": round(sum(x["capex"] for x in s5_e_items), 1)}
    s5_dry_only = (s5_lt == "闭式干冷器(无水)") or (tot_it_liq <= 0)
    s5_pe = 0.0 if s5_dry_only else (0.00156 * s5_q_liq_des / 1.163)
    s5_pd = 0.0 if s5_dry_only else (s5_f_liq * s5_lt_drift)
    s5_pn = (0.0 if s5_dry_only else max(s5_pe + s5_pd, s5_pe * conc_mult)) + max_hum_kgh / 1000.0
    s5_pr = (0.0 if s5_dry_only else max(s5_pe + s5_pd, s5_pe * conc_mult) / wt_y) + (max_hum_kgh / 1000.0) / ro_y
    s5_equip_wt = _build_water_treatment(s5_pr, s5_pn, max_hum_kgh / 1000.0, s5_f_liq, s5_f_liq, s5_lt == "开式冷却塔+板换", tank_hr, is_dry_only=s5_dry_only)
    s5_curve = [{"label": f"{t}℃", "value": round(lookup_shu_cop(s5_vendor, float(t), s5_load_pct), 2)} for t in [5, 10, 15, 20, 25, 30, 35, 40]]
    res_s5 = pack_scheme_result("s5", "方案5：一拖一风冷氟泵(SHU)", f"{s5_vendor} SHU{int(s5_ucap)}({'热备' if is_hot_standby else '冷备'}{s5_load_pct:.0f}%) / {s5_lt}",
                                h5_host, h5_fan, h5_twr, h5_pmp, h5_cdu, h5_aux, h5_tot, h5_nw, h5_rw, h5_cop,
                                {"低温氟泵自然冷": s5_fp_h, "氟泵+DX混合": s5_mix_h, "变频DX机械冷": s5_dx_h}, s5_equip_main, s5_equip_wt, s5_curve)
    res_s5["vendor_pk"] = s5_vendor_pk

    # ==========================================================================
    # SCHEME 6 (NEW V4): 间接蒸发冷却机组 (IEC / AHU 250kW · 干/湿/DX三工况)
    # ==========================================================================
    s6 = cfg["s6"]
    s6_ucap = float(s6.get("unit_cap", 250.0))
    s6_lt = s6.get("liq_tower_type", "闭式冷却塔")
    s6_liq_dt = float(s6.get("liq_dt", 8.0))
    s6_lt_kwh = 0.11 if s6_lt == "闭式冷却塔" else (0.03 if s6_lt == "开式冷却塔+板换" else 0.180)
    s6_lt_drift = 0.00005 if s6_lt == "闭式冷却塔" else (0.0001 if s6_lt == "开式冷却塔+板换" else 0.0)
    s6_dry_tdb = float(s6.get("liq_dry_tdb", 5.0))
    s6_lp_h = float(s6.get("liq_pump_head", 35.0))

    h6_host, h6_fan, h6_twr, h6_pmp, h6_cdu, h6_aux, h6_tot = [], [], [], [], [], [], []
    h6_nw, h6_rw, h6_cop = [], [], []
    s6_dry_h = s6_wet_h = s6_dx_h = 0
    s6_max_iec_w_hr = 0.0
    for i in range(8760):
        tdb, twb = tdbs[i], twbs[i]
        dyn_g = 0.0 if it_run <= 0 else (env_tot_ref * max(-0.5, min(1.2, (tdb - 25.0) / 10.0)) + fix_lp_e)
        q_w = 0.0 if it_run <= 0 else max(0.0, wind_it_run + dyn_g + hum_t_arr[i])
        cap_u, fi_u, fo_u, wp_u, cp_u, w_kgh_u, m_idx = eval_iec_ahu_unit(tdb, twb, eff_unit_lr)
        if m_idx == 0:
            s6_dry_h += 1
        elif m_idx == 1:
            s6_wet_h += 1
        else:
            s6_dx_h += 1
        n_eq = (q_w / cap_u) if cap_u > 0 else 0.0
        p_in_fan = n_eq * fi_u
        p_out_fan = n_eq * fo_u
        p_sp_pmp = n_eq * wp_u
        p_comp = n_eq * cp_u
        p_iec_tot = p_in_fan + p_out_fan + p_sp_pmp + p_comp
        cop_iec = (q_w / p_iec_tot) if p_iec_tot > 0 else 0.0
        iec_w_m3h = (n_eq * w_kgh_u) / 1000.0
        if iec_w_m3h > s6_max_iec_w_hr:
            s6_max_iec_w_hr = iec_w_m3h

        q_liq_tot = (liq_it_run + cdu_pwr_hr) * 1.03
        f_liq = q_liq_tot / (1.163 * s6_liq_dt)
        is_wet = (tot_it_liq > 0) and (s6_lt != "闭式干冷器(无水)") and not (s6_lt == "闭式冷却塔" and tdb <= s6_dry_tdb)
        z_wet = q_liq_tot if is_wet else 0.0
        p_liq_twr = f_liq * s6_lt_kwh * min(1.0, max(0.30, 1.0 - 0.025 * (15.0 - twb)))
        p_liq_pmp = f_liq * s6_lp_h * (2.0 if s6_lt == "开式冷却塔+板换" else 1.0) * pl_pump / (367.0 * 0.85)
        if z_wet > 0:
            evap = k1_evap(tdb) * z_wet / 1.163
            drft = f_liq * s6_lt_drift
            t_edb = max(evap + drft, evap * conc_mult)
        else:
            t_edb = 0.0
        ccr = cond_s_arr[i] * cond_rec
        nw = max(0.0, t_edb + iec_w_m3h - ccr) + hum_q_arr[i]
        # IEC spray uses RO/softened water; compute raw via wt_y (soft/UF) for tower+IEC, ro_y for hum
        rw = max(0.0, t_edb - ccr) / wt_y + iec_w_m3h / wt_y + hum_q_arr[i] / ro_y
        p_aux = fa_n_arr[i] + hum_t_arr[i] + rw * mk_kwh
        p_host_tot = p_comp + elec_fp_host_arr[i]
        p_fan_tot = p_in_fan + elec_fp_fan_arr[i]
        p_twr_tot = p_out_fan + p_liq_twr
        p_pmp_tot = p_sp_pmp + p_liq_pmp
        p_tot = it_run + p_host_tot + p_fan_tot + p_twr_tot + p_pmp_tot + cdu_pwr_hr + p_aux + plf_olf_hr
        h6_host.append(p_host_tot); h6_fan.append(p_fan_tot); h6_twr.append(p_twr_tot); h6_pmp.append(p_pmp_tot)
        h6_cdu.append(cdu_pwr_hr); h6_aux.append(p_aux); h6_tot.append(p_tot)
        h6_nw.append(nw); h6_rw.append(rw); h6_cop.append(cop_iec)

    s6_q_iec = q_wind_main_design * 1.05
    s6_q_liq_des = q_liq_design * (1.0 + cdu_r)
    s6_f_liq = s6_q_liq_des / (1.163 * s6_liq_dt)
    s6_e_items = []
    iec_m = ceil_int(s6_q_iec / s6_ucap); iec_b = max(2, ceil_int(iec_m / 4.0)) if iec_m else 0
    s6_e_items.append({"idx": 1, "name": f"间接蒸发冷却机组(IEC/AHU {int(s6_ucap)}kW)", "req": round(s6_q_iec, 1), "unit": "kW", "spec": s6_ucap, "pwr": 78.0, "main": iec_m, "bak": iec_b, "tot": iec_m + iec_b, "cap": iec_m * s6_ucap, "price": 75.0, "capex": round((iec_m + iec_b) * 75.0, 1), "ok": True, "status": "✓ 满足", "note": "高分子/铝芯间接换热+变频内外风机+喷淋+DX机械补冷(4+1冗余，支持热备全开降耗)"})
    lt6_req = s6_f_liq * 1.32; lt6_spec = 800.0; lt6_m = ceil_int(lt6_req / lt6_spec) if lt6_req > 0 else 0; lt6_b = max(1, ceil_int(lt6_m / 5.0)) if lt6_m else 0
    lt6_pr = 65.0 if s6_lt == "闭式冷却塔" else (30.0 if s6_lt == "开式冷却塔+板换" else 72.0)
    s6_e_items.append({"idx": 2, "name": f"液冷侧{s6_lt}", "req": round(lt6_req, 1), "unit": "m³/h", "spec": lt6_spec, "pwr": gb_motor_kw(lt6_spec * s6_lt_kwh) if lt6_m else 0.0, "main": lt6_m, "bak": lt6_b, "tot": lt6_m + lt6_b, "cap": lt6_m * lt6_spec, "price": lt6_pr, "capex": round((lt6_m + lt6_b) * lt6_pr, 1), "ok": True, "status": "--" if lt6_req <= 0 else "✓ 满足", "note": "液冷侧独立散热，可切闭式塔或干冷器"})
    lp6_req = s6_f_liq * 1.1; lp6_spec = 750.0; lp6_m = ceil_int(lp6_req / lp6_spec) * (2 if s6_lt == "开式冷却塔+板换" else 1) if lp6_req > 0 else 0; lp6_b = max(1, ceil_int(lp6_m / 4.0)) if lp6_m else 0
    hx6_req = s6_q_liq_des * 1.1 if s6_lt == "开式冷却塔+板换" else 0.0; hx6_spec = 6000.0; hx6_m = ceil_int(hx6_req / hx6_spec) if hx6_req > 0 else 0; hx6_b = 1 if hx6_m else 0
    s6_e_items.append({"idx": 3, "name": f"液冷侧隔离板换及一/二次泵(端差{float(s6.get('liq_hx_dt',1.5)):.1f}℃)", "req": round(lp6_req, 1), "unit": "m³/h", "spec": lp6_spec, "pwr": gb_motor_kw(lp6_spec * s6_lp_h / (367.0 * 0.85)) if lp6_m else 0.0, "main": lp6_m, "bak": lp6_b, "tot": lp6_m + lp6_b, "cap": lp6_m * lp6_spec, "price": 20.0, "capex": round((lp6_m + lp6_b) * 20.0, 1), "ok": True, "status": "--" if lp6_req <= 0 else "✓ 满足", "note": "液冷侧变频循环泵及隔离板换"})
    s6_e_items.append({"idx": 4, "name": "液冷末端 CDU 分配单元(联动02表)", "req": round(q_liq_design, 1), "unit": "kW", "spec": 600.0, "pwr": 12.5, "main": tot_cdu_m, "bak": tot_cdu_b, "tot": tot_cdu_m + tot_cdu_b, "cap": round(tot_cdu_cap, 1), "price": 22.0, "capex": round((tot_cdu_m + tot_cdu_b) * 22.0, 1), "ok": warn_rooms_cdu == 0, "status": "--" if q_liq_design <= 0 else ("✓ 满足" if warn_rooms_cdu == 0 else "⚠ 欠配"), "note": "自动汇总02表液冷CDU台数"})
    s6_equip_main = {"items": s6_e_items, "total_pwr": round(sum(x["pwr"] * x["main"] for x in s6_e_items), 1), "total_cnt": sum(x["tot"] for x in s6_e_items), "total_capex": round(sum(x["capex"] for x in s6_e_items), 1)}
    s6_liq_dry = (s6_lt == "闭式干冷器(无水)") or (tot_it_liq <= 0)
    s6_pe = 0.0 if s6_liq_dry else (0.00156 * s6_q_liq_des / 1.163)
    s6_pd = 0.0 if s6_liq_dry else (s6_f_liq * s6_lt_drift)
    s6_peak_iec_net = s6_max_iec_w_hr / max(lr, 0.25)
    s6_pn = (0.0 if s6_liq_dry else max(s6_pe + s6_pd, s6_pe * conc_mult)) + s6_peak_iec_net + max_hum_kgh / 1000.0
    s6_pr = (0.0 if s6_liq_dry else max(s6_pe + s6_pd, s6_pe * conc_mult) / wt_y) + s6_peak_iec_net / wt_y + (max_hum_kgh / 1000.0) / ro_y
    s6_equip_wt = _build_water_treatment(s6_pr, s6_pn, max_hum_kgh / 1000.0 + s6_peak_iec_net * 0.2, s6_f_liq, s6_f_liq, s6_lt == "开式冷却塔+板换", tank_hr, is_dry_only=False)
    s6_curve = []
    for lbl, td_p, tw_p in [("干冷5℃", 5.0, 3.0), ("干冷12℃", 12.0, 8.0), ("湿冷16℃", 18.0, 14.0), ("湿冷20℃", 23.0, 17.0), ("湿+DX22℃", 28.0, 22.0), ("湿+DX25℃", 32.0, 25.0), ("极端28℃", 37.0, 28.0)]:
        cu, fiu, fou, wpu, cpu, _, _ = eval_iec_ahu_unit(td_p, tw_p, eff_unit_lr)
        s6_curve.append({"label": lbl, "value": round(cu / max(fiu + fou + wpu + cpu, 0.1), 2)})
    res_s6 = pack_scheme_result("s6", "方案6：间接蒸发冷(IEC/AHU)", f"IEC {int(s6_ucap)}kW({'热备' if is_hot_standby else '冷备'}{eff_unit_lr*100:.0f}%) / {s6_lt}",
                                h6_host, h6_fan, h6_twr, h6_pmp, h6_cdu, h6_aux, h6_tot, h6_nw, h6_rw, h6_cop,
                                {"干工况(零耗水)": s6_dry_h, "湿喷淋自然冷": s6_wet_h, "湿+DX补冷": s6_dx_h}, s6_equip_main, s6_equip_wt, s6_curve)

    # Award tags across all 6 schemes
    schemes = [res_s1, res_s2, res_s3, res_s4, res_s5, res_s6]
    min_pue = min(sc["kpis"]["pue"] for sc in schemes)
    min_wue = min(sc["kpis"]["wue_raw"] for sc in schemes)
    min_tco = min(sc["kpis"]["tco_wan"] for sc in schemes)
    min_capex = min(sc["kpis"]["capex_total_wan"] for sc in schemes)
    for sc in schemes:
        aw = []
        if abs(sc["kpis"]["pue"] - min_pue) < 1e-6:
            aw.append("★最低PUE")
        if abs(sc["kpis"]["wue_raw"] - min_wue) < 1e-6:
            aw.append("◆最低WUE")
        if abs(sc["kpis"]["tco_wan"] - min_tco) < 1e-6:
            aw.append("★最低TCO")
        if abs(sc["kpis"]["capex_total_wan"] - min_capex) < 1e-6:
            aw.append("▲最低初投资")
        sc["kpis"]["awards"] = aw

    loads_obj = {
        "rooms": room_rows,
        "elec_rooms": elec_rows,
        "summary": {
            "active_rooms": sum(1 for r in room_rows if float(r.get("area", 0)) > 0),
            "total_area": round(tot_area, 1),
            "total_racks": tot_racks,
            "it_total": round(tot_it, 1),
            "it_running": round(it_run, 1),
            "it_load_ratio": lr,
            "standby_mode": standby_mode,
            "hot_ratio": round(hot_ratio, 3),
            "eff_unit_lr": round(eff_unit_lr, 3),
            "elec_ac_mode": p.get("elec_ac_mode", "跟随主机房同源"),
            "plf_effective": round(plf_full, 4),
            "olf_effective": round(olf_full, 4),
            "it_liq": round(tot_it_liq, 1),
            "it_liq_rack": round(tot_it_liq_rack, 1),
            "it_wind": round(tot_it_wind, 1),
            "liq_ratio": round(liq_ratio, 4),
            "liq_heat_ratio": round(liq_heat_ratio, 4),
            "liq_hvac_ratio": round(liq_hvac_ratio, 4),
            "q_wind_design": round(q_wind_design, 1),
            "q_liq_design": round(q_liq_design, 1),
            "q_bldg_design": round(q_bldg_design, 1),
            "q_elec_design": round(tot_e_q, 1),
            "ac_cap_total": round(tot_ac_cap + tot_e_cap, 1),
            "ac_check_ratio": round((tot_ac_cap + tot_e_cap) / q_wind_design, 2) if q_wind_design > 0 else 0,
            "cdu_cap_total": round(tot_cdu_cap, 1),
            "cdu_check_ratio": round(tot_cdu_cap / q_liq_design, 2) if q_liq_design > 0 else 0,
            "wind_main_cnt": total_wind_m,
            "wind_bak_cnt": total_wind_b,
            "cdu_main_cnt": tot_cdu_m,
            "cdu_bak_cnt": tot_cdu_b,
            "warn_rooms_ac": warn_rooms_ac,
            "warn_rooms_cdu": warn_rooms_cdu,
            "warn_elec": warn_elec,
            "all_ok": all_terminals_ok,
            "status_text": "✓ 全楼末端满足" if all_terminals_ok else f"⚠ 存在 {warn_rooms_ac + warn_rooms_cdu + warn_elec} 处欠配",
        },
    }

    internals = {
        "s1_q_rej": s1_q_rej, "s1_cw_flow": s1_cw_flow, "s1_hx_m": hx_m, "s1_hx_b": hx_b,
        "s2_ts": s2_ts, "s2_tr": s2_tr, "s2_q_ch_des": s2_q_ch_des, "s2_hx_m": hx2_m, "s2_hx_b": hx2_b,
        "s2_f_chw_des": s2_f_chw_des, "s2_f_cw_ch": s2_f_cw_ch, "s2_f_cw_liq": s2_f_cw_liq, "s2_tes_vol": tes_m * tes_spec,
        "s3_ts": s3_ts, "s3_q_liq_des": s3_q_liq_des, "s3_hx_m": hx3_m, "s3_hx_b": hx3_b,
        "s3_f_chw": s3_f_chw, "s3_f_liq": s3_f_liq, "s3_tes_vol": tes3_m * tes3_spec,
        "s4_q_liq_des": s4_q_liq_des, "s4_hx_m": hx4_m, "s4_hx_b": hx4_b, "s4_f_liq": s4_f_liq,
        "s5_q_liq_des": s5_q_liq_des, "s5_hx_m": hx5_m, "s5_hx_b": hx5_b, "s5_f_liq": s5_f_liq,
        "s6_q_liq_des": s6_q_liq_des, "s6_hx_m": hx6_m, "s6_hx_b": hx6_b, "s6_f_liq": s6_f_liq,
    }
    chief_review = build_chief_engineer_package(cfg, weather_obj, loads_obj, schemes, internals)
    cop_v4 = load_cop_v4()

    return {
        "weather": {
            "name": weather_obj["name"],
            "altitude": alt,
            "air_density": rho,
            "max_tdb": round(max(tdbs), 1),
            "min_tdb": round(min(tdbs), 1),
            "max_twb": round(max(twbs), 1),
            "avg_tdb": round(sum(tdbs) / 8760.0, 1),
            "avg_twb": round(sum(twbs) / 8760.0, 1),
        },
        "loads": loads_obj,
        "fresh_air": fresh_air_summary,
        "schemes": schemes,
        "chief_review": chief_review,
        "cop_db": {
            "water_cooled": WC_COP_DB,
            "air_cooled": AC_COP_DB,
            "vrf": VRF_COP_DB,
            "dx_dual": cop_v4["dx_dual"],
            "shu_vendors": cop_v4["shu_vendors"],
            "multi_fp_vendors": cop_v4["multi_fp_vendors"],
            "iec_ahu": cop_v4["iec_ahu"],
        },
    }
