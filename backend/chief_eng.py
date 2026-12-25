import math

# Standard Steel Pipe Inner Diameters (mm) & Nominal DN for Data Center Main Headers
STD_PIPES = [
    ("DN100", 102), ("DN125", 127), ("DN150", 154), ("DN200", 207), ("DN250", 260),
    ("DN300", 312), ("DN350", 363), ("DN400", 412), ("DN450", 464), ("DN500", 514),
    ("DN600", 614), ("DN700", 714), ("DN800", 814), ("DN900", 914), ("DN1000", 1014),
]

def hx_price_multiplier(approach: float) -> float:
    """Smaller approach ΔT requires exponentially more plate area & cost."""
    if approach <= 1.05:
        return 1.35
    if approach <= 1.55:
        return 1.00
    if approach <= 2.05:
        return 0.82
    return 0.72

def hx_dp_kpa(approach: float) -> float:
    """Typical single-side plate HX pressure drop (kPa) vs thermal length."""
    if approach <= 1.05:
        return 62.0
    if approach <= 1.55:
        return 50.0
    if approach <= 2.05:
        return 42.0
    return 36.0

def calc_lmtd(t1_in: float, t1_out: float, t2_in: float, t2_out: float) -> float:
    """Counter-flow Log Mean Temperature Difference (LMTD)."""
    # Cold side = primary (1), Hot side = secondary (2)
    dt_a = abs(t2_in - t1_out)
    dt_b = abs(t2_out - t1_in)
    if dt_a <= 0.05 or dt_b <= 0.05:
        return max(dt_a, dt_b, 0.5)
    if abs(dt_a - dt_b) < 1e-4:
        return dt_a
    return (dt_a - dt_b) / math.log(dt_a / dt_b)

def make_hx_item(scheme_name, role, active, q_kw, main_cnt, bak_cnt,
                 p_in, p_out, s_in, s_out, approach, k_val=4.5, material="AISI 316L (0.6mm) / 1.6MPa", note=""):
    lmtd = calc_lmtd(p_in, p_out, s_in, s_out)
    dp = hx_dp_kpa(approach)
    if not active or q_kw <= 0 or main_cnt <= 0:
        return {
            "scheme": scheme_name, "role": role, "active": False,
            "q_kw": 0.0, "main": 0, "bak": 0,
            "p_in": round(p_in, 1), "p_out": round(p_out, 1),
            "s_in": round(s_in, 1), "s_out": round(s_out, 1),
            "approach": round(approach, 1), "lmtd": round(lmtd, 2),
            "flow_p": 0.0, "flow_s": 0.0,
            "area_unit": 0.0, "area_total": 0.0, "dp_kpa": dp,
            "material": material, "note": note or "当前架构未启用外置板换"
        }
    dt_p = max(abs(p_out - p_in), 1.0)
    dt_s = max(abs(s_in - s_out), 1.0)
    flow_p = q_kw / (1.163 * dt_p)
    flow_s = q_kw / (1.163 * dt_s)
    # Fouling margin 0.85
    area_tot = q_kw / (k_val * max(lmtd, 0.5) * 0.85)
    area_unit = area_tot / main_cnt
    return {
        "scheme": scheme_name, "role": role, "active": True,
        "q_kw": round(q_kw, 1), "main": main_cnt, "bak": bak_cnt,
        "p_in": round(p_in, 1), "p_out": round(p_out, 1),
        "s_in": round(s_in, 1), "s_out": round(s_out, 1),
        "approach": round(approach, 1), "lmtd": round(lmtd, 2),
        "flow_p": round(flow_p, 1), "flow_s": round(flow_s, 1),
        "area_unit": round(area_unit, 1), "area_total": round(area_tot, 1),
        "dp_kpa": dp, "material": material, "note": note
    }

def size_pipe_header(flow_m3h: float, target_vmax: float = 2.6, parallel_headers: int = 2) -> dict:
    """Select main header DN (twin-ring / dual-riser default=2 headers for Tier III/IV N+1 reliability)."""
    if flow_m3h <= 0:
        return {"dn": "-", "headers": 0, "flow_per_pipe": 0.0, "vel_ms": 0.0, "r_pam": 0.0, "ok": True, "status": "--"}
    f_pipe = flow_m3h / parallel_headers
    q_m3s = f_pipe / 3600.0
    chosen_dn, chosen_d, chosen_v = STD_PIPES[-1][0], STD_PIPES[-1][1], 0.0
    for dn, d_mm in STD_PIPES:
        area = math.pi * ((d_mm / 1000.0) ** 2) / 4.0
        v = q_m3s / area
        chosen_dn, chosen_d, chosen_v = dn, d_mm, v
        if v <= target_vmax:
            break
    # Darcy-Weisbach steel pipe unit friction R (Pa/m), lambda ~ 0.018
    d_m = chosen_d / 1000.0
    r_pam = 0.018 * (1000.0 * (chosen_v ** 2) / (2.0 * d_m))
    ok = chosen_v <= 3.0
    status = "✓ 经济流速" if 1.2 <= chosen_v <= 2.8 else ("✓ 偏低(裕量足)" if chosen_v < 1.2 else "⚠ 流速偏高")
    return {
        "dn": chosen_dn,
        "headers": parallel_headers,
        "flow_per_pipe": round(f_pipe, 1),
        "vel_ms": round(chosen_v, 2),
        "r_pam": round(r_pam, 1),
        "ok": ok,
        "status": status,
    }


def build_chief_engineer_package(cfg: dict, weather_obj: dict, loads: dict, schemes: list, internals: dict) -> dict:
    """
    Build Chief Data Center HVAC Engineer review package:
    1. Per-scheme Plate HX primary/secondary temp & thermal design specs (attached onto each scheme + master table)
    2. Main header hydraulic sizing & closed-system water volume
    3. Winter glycol anti-freeze & indoor dew-point condensation verification
    4. Structural interface (footprint, wet weight, roof load, plant room)
    5. Electrical interface (installed kW, peak running kW, UPS/generator continuous cooling kW, transformer kVA)
    6. Regulatory compliance & Chief Engineer executive review conclusions
    """
    s = loads["summary"]
    q_liq = s["q_liq_design"]
    q_wind = s["q_wind_design"]
    cdu_m = s["cdu_main_cnt"]
    cdu_b = s["cdu_bak_cnt"]
    min_tdb = float(min(weather_obj["tdb"]))
    max_twb = float(max(weather_obj["twb"]))
    max_tdb = float(max(weather_obj["tdb"]))
    alt = float(weather_obj["altitude"])

    # ---- 1. Plate Heat Exchanger Thermal Specs for ALL 6 Schemes ----
    s1_cfg, s2_cfg, s3_cfg, s4_cfg = cfg["s1"], cfg["s2"], cfg["s3"], cfg["s4"]
    s5_cfg, s6_cfg = cfg["s5"], cfg["s6"]
    # CDU secondary-side standard liquid cooling (Primary 32/40℃ -> Secondary cold-plate 35/45℃, approach 3.0℃)
    cdu_p_in, cdu_p_out = 32.0, 40.0
    cdu_s_out, cdu_s_in = 35.0, 45.0

    # S1 HX
    s1_closed = (s1_cfg["mode"] == "闭式冷却塔直供")
    s1_hx_dt = float(s1_cfg.get("hx_dt", 1.5))
    s1_dt = float(s1_cfg["dt"])
    s1_p_in = round(min(32.5, max_twb + 3.5), 1)
    s1_p_out = round(s1_p_in + s1_dt, 1)
    s1_s_out = round(s1_p_in + s1_hx_dt, 1)
    s1_s_in = round(s1_s_out + s1_dt, 1)
    s1_hx_list = [
        make_hx_item(
            "方案1：风液同源", "开式塔侧隔离板式换热器", not s1_closed,
            internals["s1_q_rej"], internals["s1_hx_m"], internals["s1_hx_b"],
            s1_p_in, s1_p_out, s1_s_in, s1_s_out, s1_hx_dt,
            note="闭式塔盘管内换热无需外置板换；切开式塔+板换后启用，隔离冷却塔开放水质"
        ),
        make_hx_item(
            "方案1：风液同源", "机房液冷 CDU 内置微通道板换", q_liq > 0,
            q_liq, cdu_m, cdu_b,
            s1_s_out if not s1_closed else 34.0, (s1_s_in if not s1_closed else 42.0),
            47.0, 37.0, 3.0, k_val=5.2, material="AISI 316L 钎焊板换 / 25μm过滤",
            note="一次侧闭式冷却水 ⇄ 二次侧服务器冷板循环去离子水(PG25/纯水)"
        ),
    ]

    # S2 HX
    s2_ts, s2_tr = internals["s2_ts"], internals["s2_tr"]
    s2_hx_dt = float(s2_cfg["hx_dt"])
    s2_open = (s2_cfg["tower_type"] == "开式冷却塔")
    s2_unified = (s2_cfg["liq_mode"] == "由冷机统一供冷")
    # Free cooling design switching point: Primary tower supply = Ts - dT_hx, return = Tr - dT_hx
    s2_hx_list = [
        make_hx_item(
            "方案2：离心冷机", "自然冷却板式换热器 (冷机串联/切换)", True,
            internals["s2_q_ch_des"], internals["s2_hx_m"], internals["s2_hx_b"],
            round(s2_ts - s2_hx_dt, 1), round(s2_tr - s2_hx_dt, 1),
            s2_tr, s2_ts, s2_hx_dt,
            note=f"当冷却塔出水≤{s2_ts - s2_hx_dt:.1f}℃进入全自然冷；≤{s2_tr - s2_hx_dt:.1f}℃进入部分自然冷预冷"
        ),
        make_hx_item(
            "方案2：离心冷机", "机房液冷 CDU 内置微通道板换", q_liq > 0,
            q_liq, cdu_m, cdu_b,
            s2_ts if s2_unified else cdu_p_in, s2_tr if s2_unified else cdu_p_out,
            cdu_s_in, cdu_s_out, 3.0, k_val=5.2, material="AISI 316L 钎焊板换 / 25μm过滤",
            note="独立冷塔直供液冷(32/40℃→35/45℃)或由冷机统一供冷"
        ),
    ]

    # S3 HX
    s3_lt = s3_cfg["liq_tower_type"]
    s3_l_hx_dt = float(s3_cfg.get("liq_hx_dt", 1.5))
    s3_l_dt = float(s3_cfg["liq_dt"])
    s3_p_in = round(min(30.5, max_twb + 3.5), 1)
    s3_s_out = round(s3_p_in + s3_l_hx_dt, 1)
    s3_hx_list = [
        make_hx_item(
            "方案3：风冷冷机", "液冷侧隔离板式换热器 (开式塔用)", (s3_lt == "开式冷却塔+板换") and q_liq > 0,
            internals["s3_q_liq_des"], internals["s3_hx_m"], internals["s3_hx_b"],
            s3_p_in, round(s3_p_in + s3_l_dt, 1),
            round(s3_s_out + s3_l_dt, 1), s3_s_out, s3_l_hx_dt,
            note="风冷冷机为闭式乙二醇/冷冻水无需板换；仅液冷选开式冷却塔时需配隔离板换"
        ),
        make_hx_item(
            "方案3：风冷冷机", "机房液冷 CDU 内置微通道板换", q_liq > 0,
            q_liq, cdu_m, cdu_b,
            s3_s_out if s3_lt == "开式冷却塔+板换" else cdu_p_in,
            round((s3_s_out if s3_lt == "开式冷却塔+板换" else cdu_p_in) + s3_l_dt, 1),
            cdu_s_in, cdu_s_out, 3.0, k_val=5.2, material="AISI 316L 钎焊板换 / 25μm过滤",
            note="隔离一次冷却水与机柜侧二次微通道冷板工质"
        ),
    ]

    # S4 HX
    s4_lt = s4_cfg["liq_tower_type"]
    s4_l_hx_dt = float(s4_cfg.get("liq_hx_dt", 1.5))
    s4_l_dt = float(s4_cfg["liq_dt"])
    s4_p_in = round(min(30.5, max_twb + 3.5), 1)
    s4_s_out = round(s4_p_in + s4_l_hx_dt, 1)
    s4_hx_list = [
        make_hx_item(
            "方案4：氟泵多联", "液冷侧隔离板式换热器 (开式塔用)", (s4_lt == "开式冷却塔+板换") and q_liq > 0,
            internals["s4_q_liq_des"], internals["s4_hx_m"], internals["s4_hx_b"],
            s4_p_in, round(s4_p_in + s4_l_dt, 1),
            round(s4_s_out + s4_l_dt, 1), s4_s_out, s4_l_hx_dt,
            note="风冷侧为制冷剂直接蒸发(DX/氟泵)无水板换；仅液冷选开式塔时配隔离板换"
        ),
        make_hx_item(
            "方案4：氟泵多联", "机房液冷 CDU 内置微通道板换", q_liq > 0,
            q_liq, cdu_m, cdu_b,
            s4_s_out if s4_lt == "开式冷却塔+板换" else cdu_p_in,
            round((s4_s_out if s4_lt == "开式冷却塔+板换" else cdu_p_in) + s4_l_dt, 1),
            cdu_s_in, cdu_s_out, 3.0, k_val=5.2, material="AISI 316L 钎焊板换 / 25μm过滤",
            note="隔离一次侧冷塔/干冷器与二次侧冷板微通道工质"
        ),
    ]

    # S5 HX (SHU one-to-one + liquid tower)
    s5_lt = s5_cfg.get("liq_tower_type", "闭式冷却塔")
    s5_l_hx_dt = float(s5_cfg.get("liq_hx_dt", 1.5))
    s5_l_dt = float(s5_cfg.get("liq_dt", 8.0))
    s5_p_in = round(min(30.5, max_twb + 3.5), 1)
    s5_s_out = round(s5_p_in + s5_l_hx_dt, 1)
    s5_hx_list = [
        make_hx_item(
            "方案5：一拖一氟泵SHU", "液冷侧隔离板式换热器 (开式塔用)", (s5_lt == "开式冷却塔+板换") and q_liq > 0,
            internals["s5_q_liq_des"], internals["s5_hx_m"], internals["s5_hx_b"],
            s5_p_in, round(s5_p_in + s5_l_dt, 1),
            round(s5_s_out + s5_l_dt, 1), s5_s_out, s5_l_hx_dt,
            note="一拖一SHU风冷侧为独立冷媒氟路无水板换；仅液冷选开式塔时配隔离板换"
        ),
        make_hx_item(
            "方案5：一拖一氟泵SHU", "机房液冷 CDU 内置微通道板换", q_liq > 0,
            q_liq, cdu_m, cdu_b,
            s5_s_out if s5_lt == "开式冷却塔+板换" else cdu_p_in,
            round((s5_s_out if s5_lt == "开式冷却塔+板换" else cdu_p_in) + s5_l_dt, 1),
            cdu_s_in, cdu_s_out, 3.0, k_val=5.2, material="AISI 316L 钎焊板换 / 25μm过滤",
            note="隔离一次侧冷塔/干冷器与二次侧冷板微通道工质"
        ),
    ]

    # S6 HX (IEC/AHU + liquid tower)
    s6_lt = s6_cfg.get("liq_tower_type", "闭式冷却塔")
    s6_l_hx_dt = float(s6_cfg.get("liq_hx_dt", 1.5))
    s6_l_dt = float(s6_cfg.get("liq_dt", 8.0))
    s6_p_in = round(min(30.5, max_twb + 3.5), 1)
    s6_s_out = round(s6_p_in + s6_l_hx_dt, 1)
    s6_hx_list = [
        make_hx_item(
            "方案6：间接蒸发冷IEC", "液冷侧隔离板式换热器 (开式塔用)", (s6_lt == "开式冷却塔+板换") and q_liq > 0,
            internals["s6_q_liq_des"], internals["s6_hx_m"], internals["s6_hx_b"],
            s6_p_in, round(s6_p_in + s6_l_dt, 1),
            round(s6_s_out + s6_l_dt, 1), s6_s_out, s6_l_hx_dt,
            note="IEC/AHU风冷侧为高分子/铝芯空气-空气间接换热；仅液冷选开式塔时配隔离板换"
        ),
        make_hx_item(
            "方案6：间接蒸发冷IEC", "机房液冷 CDU 内置微通道板换", q_liq > 0,
            q_liq, cdu_m, cdu_b,
            s6_s_out if s6_lt == "开式冷却塔+板换" else cdu_p_in,
            round((s6_s_out if s6_lt == "开式冷却塔+板换" else cdu_p_in) + s6_l_dt, 1),
            cdu_s_in, cdu_s_out, 3.0, k_val=5.2, material="AISI 316L 钎焊板换 / 25μm过滤",
            note="隔离一次侧冷塔/干冷器与二次侧冷板微通道工质"
        ),
    ]

    for sc, hxl in zip(schemes, [s1_hx_list, s2_hx_list, s3_hx_list, s4_hx_list, s5_hx_list, s6_hx_list]):
        sc["hx_specs"] = hxl
    hx_master = s1_hx_list + s2_hx_list + s3_hx_list + s4_hx_list + s5_hx_list + s6_hx_list

    # ---- 2. Hydraulics: Main Header Pipe Sizing & Water Volume ----
    hyd_rows = [
        {"scheme": "方案1：风液同源/水冷DX", "loop": "风液同源主冷却水干管 (双环路N+1)", "flow": round(internals["s1_cw_flow"], 1), **size_pipe_header(internals["s1_cw_flow"], 2.6, 2), "vol_m3": round(internals["s1_cw_flow"] * 0.05, 1)},
        {"scheme": "方案2：离心冷机", "loop": f"冷冻水主干管 ({s2_cfg['water_temp']}, 双环路)", "flow": round(internals["s2_f_chw_des"], 1), **size_pipe_header(internals["s2_f_chw_des"], 2.6, 2), "vol_m3": round(internals["s2_f_chw_des"] * 0.05 + internals["s2_tes_vol"], 1)},
        {"scheme": "方案2：离心冷机", "loop": "冷机侧冷却水主干管 (双环路)", "flow": round(internals["s2_f_cw_ch"], 1), **size_pipe_header(internals["s2_f_cw_ch"], 2.8, 2), "vol_m3": round(internals["s2_f_cw_ch"] * 0.04, 1)},
        {"scheme": "方案2：离心冷机", "loop": "液冷侧独立一次水主干管 (双环路)", "flow": round(internals["s2_f_cw_liq"], 1), **size_pipe_header(internals["s2_f_cw_liq"], 2.5, 2), "vol_m3": round(internals["s2_f_cw_liq"] * 0.05, 1)},
        {"scheme": "方案3：风冷冷机", "loop": f"风冷冷机冷冻水主干管 ({s3_cfg['water_temp']}, 双环路)", "flow": round(internals["s3_f_chw"], 1), **size_pipe_header(internals["s3_f_chw"], 2.6, 2), "vol_m3": round(internals["s3_f_chw"] * 0.05 + internals["s3_tes_vol"], 1)},
        {"scheme": "方案3：风冷冷机", "loop": "液冷侧一次冷却水主干管 (双环路)", "flow": round(internals["s3_f_liq"], 1), **size_pipe_header(internals["s3_f_liq"], 2.5, 2), "vol_m3": round(internals["s3_f_liq"] * 0.05, 1)},
        {"scheme": "方案4：氟泵多联", "loop": "液冷侧一次冷却水主干管 (风冷侧为铜管氟路)", "flow": round(internals["s4_f_liq"], 1), **size_pipe_header(internals["s4_f_liq"], 2.5, 2), "vol_m3": round(internals["s4_f_liq"] * 0.05, 1)},
        {"scheme": "方案5：一拖一氟泵SHU", "loop": "液冷侧一次冷却水主干管 (风冷侧为一拖一短氟管)", "flow": round(internals["s5_f_liq"], 1), **size_pipe_header(internals["s5_f_liq"], 2.5, 2), "vol_m3": round(internals["s5_f_liq"] * 0.05, 1)},
        {"scheme": "方案6：间接蒸发冷IEC", "loop": "液冷侧一次冷却水主干管 (风冷侧为AHU风道+喷淋补水管)", "flow": round(internals["s6_f_liq"], 1), **size_pipe_header(internals["s6_f_liq"], 2.5, 2), "vol_m3": round(internals["s6_f_liq"] * 0.05, 1)},
    ]

    # ---- 3. Winter Freeze Protection (Glycol) & Indoor Dew-Point Condensation Check ----
    if min_tdb >= 2.0:
        gly_pct, freeze_pt, flow_corr, gly_note = 0, 0.0, 1.00, "华南/温暖气候：室外闭式水系统无需加乙二醇，极端寒潮靠循环泵防冻联动即可"
    elif min_tdb >= -8.0:
        gly_pct, freeze_pt, flow_corr, gly_note = 25, -12.0, 1.06, "冬冷地区：风冷冷机/闭式塔/干冷器闭式环路推荐25%乙二醇防冻，泵流量及扬程放大6%~8%"
    elif min_tdb >= -18.0:
        gly_pct, freeze_pt, flow_corr, gly_note = 35, -20.0, 1.11, "寒冷地区：强制采用35%乙二醇溶液+室外水箱/集水盘电伴热，闭式系统设防冻排空阀"
    else:
        gly_pct, freeze_pt, flow_corr, gly_note = 45, -30.0, 1.16, "严寒地区(如张北/蒙西)：强制45%乙二醇防冻+双路伴热+防风百叶，冷机选低温启动型"

    # Design indoor room dew point at 25℃ / 60% RH (GB 50174 Class A upper bound)
    t_rm, rh_rm = 25.0, 60.0
    gam = math.log(rh_rm / 100.0) + (17.27 * t_rm) / (237.3 + t_rm)
    room_dp = round((237.3 * gam) / (17.27 - gam), 1)  # ~16.7℃

    cond_checks = [
        {"scheme": "方案1：风液同源", "supply_t": s1_s_out if not s1_closed else 34.0, "room_dp": room_dp,
         "margin": round((s1_s_out if not s1_closed else 34.0) - room_dp, 1),
         "ok": True, "status": "✓ 无结露风险", "note": "一次水≥32℃，远高于机房露点，仅需防烫/保冷薄层保温"},
        {"scheme": "方案2：离心冷机", "supply_t": s2_ts, "room_dp": room_dp,
         "margin": round(s2_ts - room_dp, 1),
         "ok": s2_ts >= room_dp + 1.5,
         "status": "✓ 干工况无结露" if s2_ts >= room_dp + 1.5 else "⚠ 低于露点(须防结露保温)",
         "note": "≥18℃冷冻水可实现纯显热无凝露；≤15℃时管路须用≥30mm B1级橡塑保温+接水盘"},
        {"scheme": "方案3：风冷冷机", "supply_t": internals["s3_ts"], "room_dp": room_dp,
         "margin": round(internals["s3_ts"] - room_dp, 1),
         "ok": internals["s3_ts"] >= room_dp + 1.5,
         "status": "✓ 干工况无结露" if internals["s3_ts"] >= room_dp + 1.5 else "⚠ 低于露点(须防结露保温)",
         "note": "风冷冷冻水侧按冷冻水温做防结露保温；液冷CDU二次供水35℃无结露风险"},
        {"scheme": "方案4：氟泵多联", "supply_t": 18.0, "room_dp": room_dp,
         "margin": round(18.0 - room_dp, 1),
         "ok": True, "status": "✓ 高蒸发温度低结露",
         "note": "蒸发温度18℃高于露点(16.7℃)，高显热比运行，冷媒铜管仍需20mm橡塑保温"},
        {"scheme": "方案5：一拖一氟泵SHU", "supply_t": 17.5, "room_dp": room_dp,
         "margin": round(17.5 - room_dp, 1),
         "ok": True, "status": "✓ 高显热低结露",
         "note": "SHU氟泵/DX室内大风量高显热比运行，氟管保温20mm，配电间可同步独立配置"},
        {"scheme": "方案6：间接蒸发冷IEC", "supply_t": 22.0, "room_dp": room_dp,
         "margin": round(22.0 - room_dp, 1),
         "ok": True, "status": "✓ 干式送风无结露",
         "note": "二次侧室内空气全闭式间接换热，送风22~24℃远高于露点，零外部湿气侵入风险"},
    ]

    # ---- 4. Structural Interface (提结构 & 建筑占地) ----
    # Empirical unit footprints & wet weights (GB 50174 / vendor catalogs)
    def calc_struct(sc_idx, sc):
        em = sc["equip_main"]["items"]
        wt = sc["equip_wt"]["items"]
        tank_m3 = wt[0]["cap"] + wt[1]["cap"]
        tank_area = round(tank_m3 / 4.2, 0)  # 4.2m effective water depth
        if sc_idx == 0:
            twr_cnt = em[0]["tot"]
            out_area = round(twr_cnt * (38 if s1_closed else 26) * 1.45, 0)
            out_wt = round(twr_cnt * (24.0 if s1_closed else 14.0), 1)
            plant_area = round((em[1]["tot"] * 18 + (em[2]["tot"] + em[3]["tot"]) * 12) * 1.6 + 180, 0)
            tes_wt = 0.0
        elif sc_idx == 1:
            twr_cnt = em[4]["tot"] + em[5]["tot"]
            out_area = round((em[4]["tot"] * (28 if s2_open else 40) + em[5]["tot"] * 38) * 1.45, 0)
            out_wt = round(em[4]["tot"] * (15.5 if s2_open else 25.0) + em[5]["tot"] * 24.0, 1)
            plant_area = round((em[0]["tot"] * 52 + em[1]["tot"] * 16 + (em[2]["tot"] + em[3]["tot"]) * 12) * 1.65 + 220, 0)
            tes_wt = round(em[6]["cap"] * 1.25, 1)
        elif sc_idx == 2:
            ch_cnt, lt_cnt = em[0]["tot"], em[3]["tot"]
            out_area = round((ch_cnt * 56 + lt_cnt * 42) * 1.5, 0)
            out_wt = round(ch_cnt * 16.5 + lt_cnt * 24.0, 1)
            plant_area = round((em[1]["tot"] * 12 + em[4]["tot"] * 16 + em[5]["tot"] * 12) * 1.6 + 160, 0)
            tes_wt = round(em[2]["cap"] * 1.25, 1)
        elif sc_idx == 3:
            vrf_cnt, lt_cnt = em[0]["tot"], em[2]["tot"]
            out_area = round((vrf_cnt * 16 + lt_cnt * 42) * 1.5, 0)
            out_wt = round(vrf_cnt * 4.2 + lt_cnt * 24.0, 1)
            plant_area = round((em[3]["tot"] * 14) * 1.6 + 120, 0)
            tes_wt = 0.0
        elif sc_idx == 4:
            # SHU 200kW outdoor condenser (~9m2, ~1.8t/unit) + liquid tower
            shu_cnt, lt_cnt = em[0]["tot"], em[1]["tot"]
            out_area = round((shu_cnt * 9.0 + lt_cnt * 42) * 1.45, 0)
            out_wt = round(shu_cnt * 1.8 + lt_cnt * 24.0, 1)
            plant_area = round((em[2]["tot"] * 12) * 1.5 + 80, 0)
            tes_wt = 0.0
        else:
            # IEC/AHU 250kW exterior/roof unit (~22m2, ~3.8t wet weight/unit) + liquid tower
            iec_cnt, lt_cnt = em[0]["tot"], em[1]["tot"]
            out_area = round((iec_cnt * 22.0 + lt_cnt * 42) * 1.40, 0)
            out_wt = round(iec_cnt * 3.8 + lt_cnt * 24.0, 1)
            plant_area = round((em[2]["tot"] * 12) * 1.5 + 90, 0)
            tes_wt = 0.0
        roof_kn_m2 = round((out_wt * 9.81) / max(out_area, 1.0), 2)
        return {
            "scheme": sc["name"],
            "outdoor_area": int(out_area),
            "outdoor_wet_t": out_wt,
            "roof_load_kn": roof_kn_m2,
            "plant_area": int(plant_area),
            "tes_wet_t": tes_wt,
            "water_tank_area": int(tank_area),
            "note": f"屋面活荷载建议≥{max(6.0, math.ceil(roof_kn_m2 * 1.35))} kN/㎡（含运维检修）"
        }

    structural = [calc_struct(i, sc) for i, sc in enumerate(schemes)]

    # ---- 5. Electrical Interface (提电气配电与柴发保障) ----
    electrical = []
    for sc in schemes:
        k = sc["kpis"]
        inst_kw = round(sc["equip_main"]["total_pwr"] + sc["equip_wt"]["total_pwr"] + s["wind_main_cnt"] * 12.5 + s["cdu_main_cnt"] * 12.5, 1)
        peak_hvac_kw = round((k["pue_max"] - 1.0 - float(cfg["params"]["plf_full"]) - float(cfg["params"]["olf_full"])) * s["it_total"], 1)
        peak_hvac_kw = max(peak_hvac_kw, round(k["cooling_gwh"] * 1e6 / 8760.0 * 1.15, 1))
        # Continuous cooling during generator transfer (pumps + CDU + indoor fans + pressurization/controls)
        bd = sc["breakdown"]
        cont_cool_kw = round(bd[2]["avg_kw"] + bd[4]["avg_kw"] + bd[5]["avg_kw"] + bd[6]["avg_kw"], 1)
        tx_kva = int(math.ceil((peak_hvac_kw / (0.85 * 0.80)) / 500.0) * 500)  # cosφ=0.85, 80% loading
        electrical.append({
            "scheme": sc["name"],
            "installed_kw": inst_kw,
            "peak_run_kw": peak_hvac_kw,
            "cont_ups_kw": cont_cool_kw,
            "tx_kva": tx_kva,
            "note": "含冷站一级负荷双电源切换；连续供冷段(泵+CDU+末端)建议挂UPS/HVDC"
        })

    # ---- 6. Chief Engineer Executive Review & Regulatory Compliance ----
    best_pue_sc = min(schemes, key=lambda x: x["kpis"]["pue"])
    best_wue_sc = min(schemes, key=lambda x: x["kpis"]["wue_raw"])
    best_tco_sc = min(schemes, key=lambda x: x["kpis"]["tco_wan"])

    compliance = []
    for sc in schemes:
        pue = sc["kpis"]["pue"]
        wue = sc["kpis"]["wue_raw"]
        if pue <= 1.15:
            pue_grade, pue_ok = "★ 绿色标杆 (≤1.15)", True
        elif pue <= 1.20:
            pue_grade, pue_ok = "✓ 枢纽达标 (≤1.20)", True
        elif pue <= 1.25:
            pue_grade, pue_ok = "✓ 国标达标 (≤1.25)", True
        else:
            pue_grade, pue_ok = "⚠ 超出1.25红线", False
        wue_grade = "★ 极限节水 (≤0.5)" if wue <= 0.5 else ("✓ 节水优良 (≤1.4)" if wue <= 1.4 else "常规蒸发冷 (＞1.4)")
        compliance.append({
            "scheme": sc["name"], "pue": pue, "pue_grade": pue_grade, "pue_ok": pue_ok,
            "wue": wue, "wue_grade": wue_grade
        })

    advisories = [
        f"【能效与经济性最优】当前气象（{weather_obj['name']}）下，{best_pue_sc['name']} 全年 PUE 最低（{best_pue_sc['kpis']['pue']:.4f}），{best_tco_sc['name']} {cfg['params']['tco_years']}年 TCO 最优（{best_tco_sc['kpis']['tco_wan']:,.0f} 万元）。",
        f"【节水与环保评估】{best_wue_sc['name']} 原水 WUE 最低（{best_wue_sc['kpis']['wue_raw']:.4f} L/kWh）。若项目地水资源指标受限，可将方案3或方案4液冷侧切换为「闭式干冷器(无水)」实现全楼近零耗水（WUE ≈ 0.001）。",
        f"【板换端差优化建议】方案2自然冷却板换当前端差为 {s2_hx_dt:.1f}℃，适当缩小至 1.0℃ 可提升过渡季免费自然冷时长并降低 PUE，但板换换热面积与水阻相应增加约 35%，建议结合机房净空与泵扬程综合权衡。",
        f"【防冻与防结露控制】当地最低干球 {min_tdb:.1f}℃，推荐乙二醇浓度 {gly_pct}%（{gly_note}）；机房按 25℃/60%RH 露点 {room_dp:.1f}℃ 校核，冷冻水 ≤15℃ 工况须强化管道与风墙防结露保温。",
    ]

    return {
        "compliance": compliance,
        "advisories": advisories,
        "hx_master": hx_master,
        "hydraulics": hyd_rows,
        "freeze": {
            "min_tdb": round(min_tdb, 1),
            "max_tdb": round(max_tdb, 1),
            "max_twb": round(max_twb, 1),
            "altitude": alt,
            "glycol_pct": gly_pct,
            "freeze_pt": freeze_pt,
            "flow_corr": flow_corr,
            "note": gly_note,
            "room_dp": room_dp,
            "cond_checks": cond_checks,
        },
        "structural": structural,
        "electrical": electrical,
    }
