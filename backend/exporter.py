import io
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from v3_styles import *
from v3_sheets_core import (
    build_sheet_02_loads,
    build_sheet_03_s1,
    build_sheet_04_s2,
    build_sheet_05_s3,
    build_sheet_06_s4,
    build_sheet_12_cop_db,
)
from v3_sheets_8760 import (
    build_sheet_07_fresh_air,
    build_sheet_08_s1_hourly,
    build_sheet_09_s2_hourly,
    build_sheet_10_s3_hourly,
    build_sheet_11_s4_hourly,
)
from v3_dashboard import build_sheet_00_dashboard

TAB_COLORS = {
    "00_项目总览驾驶舱": "1B365D",
    "01_气象参数": "D97706",
    "02_机房负荷与末端选型": "2563EB",
    "03_冷源1_风液同源系统": "0D9488",
    "04_冷源2_离心冷机+板换+塔": "059669",
    "05_冷源3_风冷冷机+冷却塔": "16A34A",
    "06_冷源4_风冷氟泵磁悬浮多联": "65A30D",
    "07_8760逐时新风与加除湿": "64748B",
    "08_8760逐时冷源1_风液同源": "475569",
    "09_8760逐时冷源2_离心冷机": "475569",
    "10_8760逐时冷源3_风冷冷机": "475569",
    "11_8760逐时冷源4_风冷氟泵多联": "475569",
    "12_冷机实测COP库与使用指南": "7C3AED",
}

def _build_sheet_01_from_weather(wb, weather_obj):
    ws = wb.create_sheet("01_气象参数")
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 9, "01_气象参数 — 典型气象年 8760 小时逐时气象输入表（由网页版当前气象自动写入）", True)
    style_legend_bar(ws, 2, 9, "替换范围：B3(城市)、D3(海拔m) 与 A5:I8764(8760h气象数据)")

    meta_cells = [
        (1, "气象城市", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (2, weather_obj["name"], FILL_YELLOW, FONT_BOLD, ALIGN_CENTER),
        (3, "海拔高度(m)", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (4, float(weather_obj["altitude"]), FILL_YELLOW, FONT_BOLD, ALIGN_RIGHT),
        (5, "有效行数", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (6, "=COUNT(D5:D8764)", FILL_WHITE, FONT_BOLD, ALIGN_RIGHT),
        (7, "干/湿球最高(℃)", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (8, '=TEXT(MAX(D5:D8764),"0.0")&" / "&TEXT(MAX(G5:G8764),"0.0")', FILL_WHITE, FONT_BOLD, ALIGN_CENTER),
        (9, '=IF(F3<>8760,"⚠行数≠8760，请检查","✓ 8760h气象数据就绪")', FILL_GREEN, FONT_OK, ALIGN_CENTER),
    ]
    for ci, val, fl, fn, al in meta_cells:
        c = ws.cell(3, ci, val); c.fill = fl; c.font = fn; c.alignment = al; c.border = BORDER_THIN
    ws.row_dimensions[3].height = 22

    hdrs = ["日期\n(yyyy-mm-dd)", "时刻\n(0~23)", "小时序号\n(1~8760)", "干球温度\n(℃)", "相对湿度\n(%)", "含湿量\n(g/kg)", "湿球温度\n(℃)", "露点温度\n(℃)", "空气焓值\n(kJ/kg)"]
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(4, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[4].height = 28

    dates, hours, tdbs, rhs, w_arr, twbs, tdps, hs = (
        weather_obj["dates"], weather_obj["hours"], weather_obj["tdb"], weather_obj["rh"],
        weather_obj["w"], weather_obj["twb"], weather_obj["tdp"], weather_obj["h"]
    )
    from datetime import datetime
    for i in range(8760):
        r = 5 + i
        try:
            dt_val = datetime.strptime(str(dates[i])[:10], "%Y-%m-%d")
        except Exception:
            dt_val = dates[i]
        ws.cell(r, 1, dt_val).number_format = "YYYY-MM-DD"
        ws.cell(r, 2, int(hours[i]))
        ws.cell(r, 3, i + 1)
        ws.cell(r, 4, float(tdbs[i])).number_format = "0.0"
        ws.cell(r, 5, float(rhs[i])).number_format = "0.0"
        ws.cell(r, 6, float(w_arr[i])).number_format = "0.00"
        ws.cell(r, 7, float(twbs[i])).number_format = "0.0"
        ws.cell(r, 8, float(tdps[i])).number_format = "0.0"
        ws.cell(r, 9, float(hs[i])).number_format = "0.0"

    set_col_widths(ws, {1: 14, 2: 12, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 28})
    ws.freeze_panes = "A5"
    return ws


def _apply_cfg_to_full_wb(wb, cfg):
    """Inject all web-edited rooms, electrical rooms, global params, and 4 cold source configs into the 13-sheet V3 formula workbook."""
    ws2 = wb["02_机房负荷与末端选型"]
    rooms = cfg.get("rooms", [])[:20]
    for idx in range(20):
        r = 7 + idx
        if idx < len(rooms):
            rm = rooms[idx]
            vals = [
                rm.get("floor", ""), rm.get("name", ""), float(rm.get("area", 0)), float(rm.get("height", 8.05)),
                float(rm.get("env", 30)), float(rm.get("light", 10)), int(rm.get("people", 0)),
                float(rm.get("a_kw", 0)), int(rm.get("a_n", 0)), float(rm.get("a_liq", 0)),
                float(rm.get("b_kw", 0)), int(rm.get("b_n", 0)), float(rm.get("b_liq", 0)),
                float(rm.get("c_kw", 0)), int(rm.get("c_n", 0)), float(rm.get("c_liq", 0)),
            ]
            for ci, v in enumerate(vals, 1):
                ws2.cell(r, ci, v)
            ws2.cell(r, 25, rm.get("ac_type", "风墙/精密空调"))
            ws2.cell(r, 26, float(rm.get("ac_cap", 200)))
            ws2.cell(r, 27, float(rm.get("ac_pwr", 12.5)))
            ws2.cell(r, 28, int(rm.get("ac_m", 0)))
            ws2.cell(r, 29, int(rm.get("ac_b", 0)))
            ws2.cell(r, 33, float(rm.get("cdu_cap", 600)))
            ws2.cell(r, 34, float(rm.get("cdu_pwr", 12.5)))
            ws2.cell(r, 35, int(rm.get("cdu_m", 0)))
            ws2.cell(r, 36, int(rm.get("cdu_b", 0)))
        else:
            ws2.cell(r, 1, ""); ws2.cell(r, 2, f"扩展机房{idx+1}（空）")
            for ci in (3, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 28, 29, 35, 36):
                ws2.cell(r, ci, 0)

    erms = cfg.get("elec_rooms", [])[:7]
    for idx in range(7):
        r = 31 + idx
        if idx < len(erms):
            er = erms[idx]
            ws2.cell(r, 1, er.get("floor", "")); ws2.cell(r, 2, er.get("name", ""))
            ws2.cell(r, 3, float(er.get("area", 0))); ws2.cell(r, 4, float(er.get("env", 28)))
            ws2.cell(r, 5, float(er.get("tx_kw", 0))); ws2.cell(r, 6, float(er.get("ups_kw", 0))); ws2.cell(r, 7, float(er.get("fix_kw", 0)))
            ws2.cell(r, 11, er.get("ac_type", "机房同源末端"))
            ws2.cell(r, 12, float(er.get("ac_cap", 120))); ws2.cell(r, 13, float(er.get("ac_pwr", 7.5)))
            ws2.cell(r, 14, int(er.get("ac_m", 0))); ws2.cell(r, 15, int(er.get("ac_b", 0)))
        else:
            ws2.cell(r, 1, ""); ws2.cell(r, 2, f"扩展电气区{idx+1}（空）")
            for ci in (3, 5, 6, 7, 14, 15):
                ws2.cell(r, ci, 0)

    p = cfg["params"]
    ws2["D42"] = float(p["it_load_ratio"])
    ws2["D44"] = float(p["ach"])
    ws2["D45"] = float(p["fresh_flow_ratio"])
    ws2["D46"] = float(p["fresh_fan_pa"])
    ws2["D47"] = float(p["fresh_fan_eff"])
    ws2["D48"] = float(p["fresh_cool_tdb"])
    ws2["D49"] = float(p["fresh_cool_h"])
    ws2["D50"] = float(p["fresh_out_w"])
    ws2["D51"] = float(p["fresh_cop"])
    ws2["D52"] = float(p["fresh_preheat_tdb"])
    ws2["D53"] = float(p["humid_d_min"])
    ws2["D54"] = float(p["humid_d_max"])
    ws2["D55"] = float(p["humid_kw_per_kg"])
    ws2["D56"] = float(p["dehumid_kw_per_kg"])

    ws2["Q42"] = float(p["conc_n"])
    ws2["Q43"] = float(p["tower_wt_yield"])
    ws2["Q44"] = float(p["ro_yield"])
    ws2["Q45"] = float(p["cond_recov"])
    ws2["Q46"] = float(p["makeup_kwh_m3"])
    ws2["Q47"] = float(p["humid_fan_kw"])
    ws2["Q48"] = float(p["cdu_pwr_ratio"])
    ws2["Q49"] = float(p["plf_full"])
    ws2["Q50"] = float(p["plf_fixed_share"])
    ws2["Q51"] = float(p["olf_full"])
    ws2["Q52"] = float(p["elec_price"])
    ws2["Q53"] = float(p["water_price"])
    ws2["Q54"] = float(p["carbon_factor"])
    ws2["Q55"] = int(p["tco_years"])
    ws2["Q56"] = float(p["tes_minutes"])
    ws2["Q57"] = float(p["tank_hours"])

    # Sheet 03 (S1)
    ws3 = wb["03_冷源1_风液同源系统"]; s1 = cfg["s1"]
    ws3["D6"] = s1["mode"]; ws3["D7"] = float(s1["dt"]); ws3["D10"] = float(s1["min_tcw"])
    ws3["D9"] = f'=IF(D6="闭式冷却塔直供",0,{float(s1.get("hx_dt", 1.5))})'
    ws3["D11"] = float(s1["dry_tdb"]); ws3["D12"] = float(s1["dry_approach"]); ws3["D13"] = float(s1["dry_max_tcw"])
    ws3["D15"] = float(s1["dry_kwh_m3"]); ws3["D16"] = float(s1["pump_head"]); ws3["D17"] = float(s1["pump_eff"]); ws3["D19"] = float(s1["dx_fan_eer"])
    for k in range(6):
        if k < 5:
            ws3.cell(6 + k, 11, float(s1["dx_cop_limits"][k]))
        ws3.cell(6 + k, 12, float(s1["dx_cops"][k]))

    # Sheet 04 (S2)
    ws4 = wb["04_冷源2_离心冷机+板换+塔"]; s2 = cfg["s2"]
    ws4["D6"] = s2["chiller_type"]; ws4["D7"] = s2["water_temp"]; ws4["D8"] = s2["tower_type"]; ws4["D9"] = s2["liq_mode"]
    ws4["D12"] = float(s2["hx_dt"]); ws4["D14"] = float(s2["cw_dt"]); ws4["D16"] = float(s2["chwp_head"]); ws4["D17"] = float(s2["fan_eer"])

    # Sheet 05 (S3)
    ws5 = wb["05_冷源3_风冷冷机+冷却塔"]; s3 = cfg["s3"]
    ws5["D6"] = s3["chiller_type"]; ws5["D7"] = s3["water_temp"]; ws5["D8"] = s3["liq_tower_type"]
    ws5["D12"] = float(s3["fc_eer"]); ws5["D13"] = float(s3["chwp_head"]); ws5["D14"] = float(s3["fan_eer"])
    ws5["D15"] = float(s3["liq_dt"]); ws5["D18"] = float(s3["liq_dry_tdb"]); ws5["D19"] = float(s3["liq_pump_head"])

    # Sheet 06 (S4)
    ws6 = wb["06_冷源4_风冷氟泵磁悬浮多联"]; s4 = cfg["s4"]
    ws6["D6"] = s4["spray_mode"]; ws6["D7"] = s4["liq_tower_type"]; ws6["D8"] = float(s4["unit_cap"])
    ws6["D9"] = float(s4["fan_eer"]); ws6["D10"] = float(s4["spray_tdb"]); ws6["D11"] = float(s4["spray_rate"])
    ws6["D12"] = float(s4["liq_dt"]); ws6["D15"] = float(s4["liq_dry_tdb"]); ws6["D16"] = float(s4["liq_pump_head"])

    # Clean award labels on Dashboard (no emoji boxes)
    ws0 = wb["00_项目总览驾驶舱"]
    ws0.column_dimensions["G"].width = 22
    ws0.column_dimensions["O"].width = 24
    for r in range(6, 10):
        ws0.cell(r, 15, (
            f'=TRIM(IF(C{r}=MIN($C$6:$C$9),"★最低PUE ","")'
            f'&IF(F{r}=MIN($F$6:$F$9),"◆最低WUE ","")'
            f'&IF(N{r}=MIN($N$6:$N$9),"★最低TCO",""))'
        ))
    for r in range(14, 23):
        ws0.row_dimensions[r].height = 24


def _append_chief_engineer_sheet(wb, res: dict, sheet_title: str = "07_板换一二次温度与总工提资"):
    """Append Chief HVAC Engineer design-review sheet (Plate HX Primary/Secondary Temps, Hydraulics, Freeze/Condensation, Structural & Electrical Interfaces)."""
    cr = res.get("chief_review")
    if not cr:
        return
    ws = wb.create_sheet(sheet_title)
    ws.sheet_properties.tabColor = "B45309"
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 12, "暖通设计总工深化校核与专业提资汇总表 — 板式换热器一/二次温度 · 水力管径 · 防冻防结露 · 提结构/提电气", True)

    # 1. Plate HX Master Table
    style_banner(ws, 3, 12, "一、四大方案板式换热器端差选择与一/二次侧进出口温度及热工选型表")
    hx_h = ["所属方案", "板换用途/名称", "启用状态", "设计换热量(kW)", "主+备(台)", "一次侧进/出水(℃)", "二次侧回/供水(℃)", "设计端差(℃)", "LMTD(℃)", "总换热面积(㎡)", "单侧水阻(kPa)", "板片材质与工况说明"]
    for ci, h in enumerate(hx_h, 1):
        c = ws.cell(4, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[4].height = 26
    r = 5
    for h in cr["hx_master"]:
        vals = [
            h["scheme"], h["role"], "启用" if h["active"] else "未启用",
            h["q_kw"] if h["active"] else "-", f"{h['main']}+{h['bak']}" if h["active"] else "-",
            f"{h['p_in']:.1f} → {h['p_out']:.1f}", f"{h['s_in']:.1f} → {h['s_out']:.1f}",
            h["approach"], h["lmtd"], h["area_total"] if h["active"] else "-", h["dp_kpa"], f"{h['material']} | {h['note']}"
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_BOLD if ci in (6, 7, 8) else FONT_DATA
            if ci in (6, 7) and h["active"]: c.fill = FILL_GREEN
            c.alignment = ALIGN_LEFT if ci in (1, 2, 12) else (ALIGN_CENTER if ci in (3, 5, 6, 7) else ALIGN_RIGHT)
        ws.row_dimensions[r].height = 20
        r += 1

    # 2. Hydraulics
    r += 1
    style_banner(ws, r, 12, "二、水力管网主干管径（双环路N+1）、经济流速与闭式系统水容量核算")
    r += 1
    hyd_h = ["所属方案", "主干管环路名称", "总流量(m³/h)", "并行管数", "推荐公称管径", "单管流量(m³/h)", "管内流速(m/s)", "比摩阻(Pa/m)", "闭式水容量(m³)", "流速校核", "", ""]
    for ci, h in enumerate(hyd_h[:10], 1):
        c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    r += 1
    for h in cr["hydraulics"]:
        vals = [h["scheme"], h["loop"], h["flow"], h["headers"], h["dn"], h["flow_per_pipe"], h["vel_ms"], h["r_pam"], h["vol_m3"], h["status"]]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
            c.alignment = ALIGN_LEFT if ci in (1, 2) else (ALIGN_CENTER if ci in (4, 5, 10) else ALIGN_RIGHT)
            if ci == 10 and isinstance(v, str) and v.startswith("✓"): c.fill = FILL_GREEN; c.font = FONT_OK
        r += 1

    # 3. Freeze & Dew Point Condensation Check
    r += 1
    fr = cr["freeze"]
    style_banner(ws, r, 12, f"三、冬季防冻（最低干球 {fr['min_tdb']}℃ → 推荐乙二醇 {fr['glycol_pct']}%，冰点 {fr['freeze_pt']}℃）与机房露点防结露校核")
    r += 1
    ch_h = ["冷源方案", "末端供水温度(℃)", "机房设计露点(℃)", "防结露安全裕度(℃)", "防结露判定", "保温与防结露控制要求"]
    for ci, h in enumerate(ch_h, 1):
        c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
    r += 1
    for cd in fr["cond_checks"]:
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
        vals = [cd["scheme"], cd["supply_t"], cd["room_dp"], cd["margin"], cd["status"], cd["note"]]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
            c.alignment = ALIGN_LEFT if ci in (1, 6) else (ALIGN_CENTER if ci == 5 else ALIGN_RIGHT)
            if ci == 5:
                c.fill = FILL_GREEN if cd["ok"] else FILL_RED
                c.font = FONT_OK if cd["ok"] else FONT_WARN
        for ci in range(6, 13): ws.cell(r, ci).border = BORDER_THIN
        r += 1

    # 4. Structural & Electrical Interfaces
    r += 1
    style_banner(ws, r, 12, "四、跨专业提资汇总表（提结构建筑荷载占地 & 提电气配电/UPS连续供冷/变压器容量）")
    r += 1
    se_h = ["冷源方案", "室外占地(㎡)", "室外湿重(t)", "屋面荷载(kN/㎡)", "冷站机房(㎡)", "蓄冷罐湿重(t)", "12h水池(㎡)",
            "暖通总装机(kW)", "夏季峰值运行(kW)", "UPS连续供冷(kW)", "推荐变压器(kVA)", "提资建议"]
    for ci, h in enumerate(se_h, 1):
        c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    r += 1
    for st, el in zip(cr["structural"], cr["electrical"]):
        vals = [st["scheme"], st["outdoor_area"], st["outdoor_wet_t"], st["roof_load_kn"], st["plant_area"], st["tes_wet_t"], st["water_tank_area"],
                el["installed_kw"], el["peak_run_kw"], el["cont_ups_kw"], el["tx_kva"], f"{st['note']}；{el['note']}"]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
            c.alignment = ALIGN_LEFT if ci in (1, 12) else ALIGN_RIGHT
        r += 1

    set_col_widths(ws, {1: 18, 2: 26, 3: 11, 4: 13, 5: 11, 6: 16, 7: 16, 8: 12, 9: 12, 10: 14, 11: 13, 12: 40})


def _safe_sheet_name(title: str) -> str:
    for ch in ("/", "\\", "?", "*", "[", "]", ":"):
        title = title.replace(ch, "_")
    return title[:31]


def _append_v4_extension_sheets(wb, cfg: dict, res: dict):
    """Append V4 Scheme 5 (SHU 4-Vendor), Scheme 6 (IEC/AHU), and 6-Scheme Executive Summary + V4 COP Library."""
    if not res or len(res.get("schemes", [])) < 6:
        return
    sc5, sc6 = res["schemes"][4], res["schemes"][5]
    s = res["loads"]["summary"]
    w = res["weather"]
    tco_yr = int(cfg["params"]["tco_years"])

    # Helper to write a scheme BOM + monthly + optional vendor PK
    def _write_scheme_tab(sc, tab_name, tab_color, extra_note=""):
        ws = wb.create_sheet(_safe_sheet_name(tab_name))
        ws.sheet_properties.tabColor = tab_color
        ws.views.sheetView[0].showGridLines = True
        k = sc["kpis"]
        style_banner(ws, 1, 13, f"{sc['name']}（{sc['arch']}）— 全年PUE={k['pue']:.4f} | 原水WUE={k['wue_raw']:.4f} | 12h峰值水={k.get('max_12h_water',0):.1f}m³", True)
        style_legend_bar(ws, 2, 13, f"运行模式：{s.get('standby_mode','冷备')} (均载{s.get('eff_unit_lr',1.0)*100:.0f}%) | 工况分布：{' / '.join(f'{mk}:{mv}h' for mk,mv in k['mode_counts'].items())} {extra_note}")
        eh = ["序号", "设备名称", "设计需求", "单位", "单台规格", "单台功率(kW)", "主用", "备用", "总数", "主用总能力", "校核状态", "参考单价(万)", "投资估算(万)"]
        for ci, h in enumerate(eh, 1):
            c = ws.cell(4, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
        r = 5
        for it in sc["equip_main"]["items"]:
            vals = [it["idx"], it["name"], it["req"], it["unit"], it["spec"], it["pwr"], it["main"], it["bak"], it["tot"], it["cap"], it["status"], it["price"], it["capex"]]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
                c.alignment = ALIGN_LEFT if ci == 2 else (ALIGN_CENTER if ci in (1, 4, 11) else ALIGN_RIGHT)
            r += 1
        ws.cell(r, 2, "主设备小计").font = FONT_BOLD; ws.cell(r, 6, sc["equip_main"]["total_pwr"]).font = FONT_BOLD; ws.cell(r, 9, sc["equip_main"]["total_cnt"]).font = FONT_BOLD; ws.cell(r, 13, sc["equip_main"]["total_capex"]).font = FONT_BOLD
        for ci in range(1, 14): ws.cell(r, ci).fill = FILL_TOTAL; ws.cell(r, ci).border = BORDER_TOTAL
        r += 2
        style_banner(ws, r, 13, "配套辅助水处理系统同步选型")
        r += 1
        for ci, h in enumerate(eh, 1):
            c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
        r += 1
        for it in sc["equip_wt"]["items"]:
            vals = [it["idx"], it["name"], it["req"], it["unit"], it["spec"], it["pwr"], it["main"], it["bak"], it["tot"], it["cap"], it["status"], it["price"], it["capex"]]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
                c.alignment = ALIGN_LEFT if ci == 2 else (ALIGN_CENTER if ci in (1, 4, 11) else ALIGN_RIGHT)
            r += 1
        ws.cell(r, 2, "水处理系统小计").font = FONT_BOLD; ws.cell(r, 6, sc["equip_wt"]["total_pwr"]).font = FONT_BOLD; ws.cell(r, 9, sc["equip_wt"]["total_cnt"]).font = FONT_BOLD; ws.cell(r, 13, sc["equip_wt"]["total_capex"]).font = FONT_BOLD
        for ci in range(1, 14): ws.cell(r, ci).fill = FILL_TOTAL; ws.cell(r, ci).border = BORDER_TOTAL

        if sc.get("vendor_pk"):
            r += 2
            style_banner(ws, r, 13, "四组参考机型同工况 PK（参考机型A / B / C / D · 冷备 vs 热备对比）")
            r += 1
            vh = ["参考机型", "冷备年均COP", "冷备全年PUE", "热备年均COP", "热备全年PUE", "热备降PUE收益", "当前选中"]
            for ci, h in enumerate(vh, 1):
                c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
            r += 1
            for vp in sc["vendor_pk"]:
                vals = [vp["vendor"], vp["cop_cold"], vp["pue_cold"], vp["cop_hot"], vp["pue_hot"], vp["hot_delta"], "✓ 当前" if vp["active"] else ""]
                for ci, v in enumerate(vals, 1):
                    c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_BOLD if vp["active"] else FONT_DATA
                    c.alignment = ALIGN_CENTER if ci in (1, 7) else ALIGN_RIGHT
                    if ci in (3, 5): c.fill = FILL_GREEN
                r += 1

        set_col_widths(ws, {1: 8, 2: 36, 3: 13, 4: 11, 5: 12, 6: 13, 7: 10, 8: 9, 9: 9, 10: 13, 11: 11, 12: 12, 13: 13})

    _write_scheme_tab(sc5, "13_冷源5_一拖一氟泵SHU", "0284C7")
    _write_scheme_tab(sc6, "14_冷源6_间接蒸发冷IEC", "EA580C", f"| 24h峰值水:{sc6['kpis'].get('max_24h_water',0):.1f}m³")

    # Unified 6-Scheme Overview & V4 Real COP Library
    ws6 = wb.create_sheet("16_六方案总览与V4实测库")
    ws6.sheet_properties.tabColor = "1B365D"
    ws6.views.sheetView[0].showGridLines = True
    style_banner(ws6, 1, 14, f"{cfg.get('project_name','数据中心暖通V4全耦合平台')} — 六大冷源系统全景比选（含一拖一SHU与间接蒸发冷IEC）", True)
    hdrs = ["冷源方案", "架构与工况", "全年PUE", "峰/谷PUE", "CLF", "原水WUE", "净水WUE", "年总电(GWh)", "年原水(万m³)", "12h峰值水(m³)", "年运行费(万)", "总CAPEX(万)", f"{tco_yr}年TCO(万)", "自动评优"]
    for ci, h in enumerate(hdrs, 1):
        c = ws6.cell(3, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws6.row_dimensions[3].height = 26
    for idx, sc in enumerate(res["schemes"], start=4):
        k = sc["kpis"]
        vals = [sc["name"], sc["arch"], k["pue"], f"{k['pue_max']:.3f}/{k['pue_min']:.3f}", k["clf"], k["wue_raw"], k["wue_net"],
                k["total_gwh"], k["raw_water_wan_m3"], k.get("max_12h_water", 0), k["opex_wan"], k["capex_total_wan"], f"=L{idx}+K{idx}*{tco_yr}", " ".join(k["awards"])]
        for ci, v in enumerate(vals, 1):
            c = ws6.cell(idx, ci, v); c.border = BORDER_THIN; c.font = FONT_BOLD if ci in (1, 3, 6, 13, 14) else FONT_DATA
            if ci in (3, 6, 13): c.fill = FILL_GREEN
            c.alignment = ALIGN_LEFT if ci in (1, 2) else (ALIGN_CENTER if ci in (4, 14) else ALIGN_RIGHT)
            if ci in (3, 5, 6, 7): c.number_format = "0.0000"
            elif ci in (8, 9): c.number_format = "#,##0.00"
            elif ci in (10, 11, 12, 13): c.number_format = "#,##0.0"
        ws6.row_dimensions[idx].height = 22

    # V4 DX 17-point real curve table
    style_banner(ws6, 12, 14, "V4新增实测库 1：水冷 DX 双冷源 17 点水进温实测 COP 曲线（250kW，含压缩机+室内风机）")
    dx_lib = res.get("cop_db", {}).get("dx_dual", {})
    if dx_lib:
        ws6.cell(13, 1, "进水温度(℃)").font = FONT_HEADER; ws6.cell(13, 1).fill = FILL_HEADER; ws6.cell(13, 1).border = BORDER_THIN
        ws6.cell(14, 1, "实测整机COP").font = FONT_HEADER; ws6.cell(14, 1).fill = FILL_HEADER; ws6.cell(14, 1).border = BORDER_THIN
        for ci, (tv, cv) in enumerate(zip(dx_lib["temps"][:13], dx_lib["cops"][:13]), start=2):
            c1 = ws6.cell(13, ci, tv); c1.border = BORDER_THIN; c1.alignment = ALIGN_CENTER; c1.fill = FILL_YELLOW
            c2 = ws6.cell(14, ci, cv); c2.border = BORDER_THIN; c2.alignment = ALIGN_RIGHT; c2.number_format = "0.00"

    ch = BarChart(); ch.type = "col"; ch.style = 10; ch.title = "六大冷源全年加权 PUE 对比"; ch.y_axis.scaling.min = 1.0
    ch.add_data(Reference(ws6, min_col=3, min_row=3, max_row=9), titles_from_data=True)
    ch.set_categories(Reference(ws6, min_col=1, min_row=4, max_row=9)); ch.legend = None; ch.width = 16; ch.height = 9
    ws6.add_chart(ch, "A16")
    set_col_widths(ws6, {1: 24, 2: 30, 3: 11, 4: 13, 5: 10, 6: 11, 7: 10, 8: 11, 9: 11, 10: 12, 11: 12, 12: 12, 13: 13, 14: 22})


def export_full_v3_excel(cfg: dict, weather_obj: dict, res: dict = None) -> bytes:
    """Build complete V4 formula-coupled workbook reflecting current web settings + S5 SHU + S6 IEC + Chief Engineer sheet."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    _build_sheet_01_from_weather(wb, weather_obj)
    build_sheet_02_loads(wb)
    build_sheet_03_s1(wb)
    build_sheet_04_s2(wb)
    build_sheet_05_s3(wb)
    build_sheet_06_s4(wb)
    build_sheet_07_fresh_air(wb)
    build_sheet_08_s1_hourly(wb)
    build_sheet_09_s2_hourly(wb)
    build_sheet_10_s3_hourly(wb)
    build_sheet_11_s4_hourly(wb)
    build_sheet_12_cop_db(wb)
    if res is not None:
        _append_v4_extension_sheets(wb, cfg, res)
        _append_chief_engineer_sheet(wb, res, "15_板换一二次温度与总工提资")
    build_sheet_00_dashboard(wb)

    _apply_cfg_to_full_wb(wb, cfg)

    for ws in wb.worksheets:
        if ws.title in TAB_COLORS:
            ws.sheet_properties.tabColor = TAB_COLORS[ws.title]
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    wb.active = 0
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def export_quick_report_excel(cfg: dict, res: dict) -> bytes:
    """Ultra-fast (<1s) V4 6-Scheme executive comparison report workbook with live summary formulas, 4-vendor PK, BOMs, and native Excel charts."""
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "01_六方案比选总览"
    ws0.sheet_properties.tabColor = "1B365D"
    ws0.views.sheetView[0].showGridLines = True

    s = res["loads"]["summary"]
    w = res["weather"]
    n_sc = len(res["schemes"])
    style_banner(ws0, 1, 14, f"{cfg.get('project_name', '数据中心暖通V4全耦合计算报告')} — 六大冷源方案 PUE/WUE/TCO 全景比选报告", True)
    style_legend_bar(ws0, 2, 14, f"城市：{w['name']} ({w['altitude']}m) | 运行IT：{s['it_running']:,.1f} kW ({s['it_load_ratio']*100:.0f}%) | 模式：{s.get('standby_mode','冷备')} | 液冷机柜整柜IT占比：{s['liq_ratio']*100:.1f}% | 末端校核：{s['status_text']}")

    hdrs = [
        "冷源方案", "当前架构 / 水温工况", "全年PUE", "夏/冬峰值PUE", "制冷因子CLF",
        "原水WUE\n(L/kWh)", "净水WUE", "年总耗电\n(GWh)", "年原水\n(万m³)", "12h峰值水\n(m³)",
        "年电水费\n(万元)", "冷源+水处理\nCAPEX(万)", f"{cfg['params']['tco_years']}年TCO\n(万元)", "自动评优"
    ]
    for ci, h in enumerate(hdrs, 1):
        c = ws0.cell(4, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws0.row_dimensions[4].height = 28

    tco_yr = int(cfg["params"]["tco_years"])
    for idx, sc in enumerate(res["schemes"], start=5):
        k = sc["kpis"]
        row_vals = [
            sc["name"], sc["arch"], k["pue"], f"{k['pue_max']:.3f} / {k['pue_min']:.3f}", k["clf"],
            k["wue_raw"], k["wue_net"], k["total_gwh"], k["raw_water_wan_m3"], k.get("max_12h_water", k["tank_12h_m3"]),
            k["opex_wan"], k["capex_total_wan"], f"=L{idx}+K{idx}*{tco_yr}", " ".join(k["awards"])
        ]
        for ci, v in enumerate(row_vals, 1):
            c = ws0.cell(idx, ci, v); c.border = BORDER_THIN; c.font = FONT_BOLD if ci in (1, 3, 6, 13, 14) else FONT_DATA
            if ci in (3, 6, 13): c.fill = FILL_GREEN
            c.alignment = ALIGN_LEFT if ci in (1, 2) else (ALIGN_CENTER if ci in (4, 14) else ALIGN_RIGHT)
            if ci in (3, 5, 6, 7): c.number_format = "0.0000"
            elif ci in (8, 9): c.number_format = "#,##0.00"
            elif ci in (10, 11, 12, 13): c.number_format = "#,##0.0"
        ws0.row_dimensions[idx].height = 24

    last_sc_row = 4 + n_sc  # row 10 for 6 schemes
    # Monthly PUE comparison block
    m_ban = last_sc_row + 2
    style_banner(ws0, m_ban, 18, "1~12 月六大冷源系统月度 PUE 与原水 WUE 对比汇总")
    mhdrs = [
        "月份", "平均干球(℃)", "平均湿球(℃)", "月IT耗电(MWh)",
        "方案1 PUE", "方案2 PUE", "方案3 PUE", "方案4 PUE", "方案5 PUE", "方案6 PUE",
        "方案1 WUE", "方案2 WUE", "方案3 WUE", "方案4 WUE", "方案5 WUE", "方案6 WUE",
        "最优PUE", "最优WUE"
    ]
    m_hdr_r = m_ban + 1
    for ci, h in enumerate(mhdrs, 1):
        c = ws0.cell(m_hdr_r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws0.row_dimensions[m_hdr_r].height = 24
    for m in range(12):
        r = m_hdr_r + 1 + m
        ms = [sc["monthly"][m] for sc in res["schemes"]]
        vals = [
            m + 1, ms[0]["avg_tdb"], ms[0]["avg_twb"], ms[0]["it_mwh"],
            *[x["pue"] for x in ms],
            *[x["wue"] for x in ms],
            f"=MIN(E{r}:J{r})", f"=MIN(K{r}:P{r})"
        ]
        for ci, v in enumerate(vals, 1):
            c = ws0.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
            c.alignment = ALIGN_CENTER if ci == 1 else ALIGN_RIGHT
            if ci in (2, 3): c.number_format = "0.0"
            elif ci == 4: c.number_format = "#,##0.0"
            elif ci >= 5: c.number_format = "0.0000"
        ws0.row_dimensions[r].height = 19

    # Native Charts
    chart_r = m_hdr_r + 15
    ch1 = BarChart(); ch1.type = "col"; ch1.style = 10; ch1.title = "六大冷源全年加权 PUE 对比"; ch1.y_axis.scaling.min = 1.0
    ch1.add_data(Reference(ws0, min_col=3, min_row=4, max_row=last_sc_row), titles_from_data=True)
    ch1.set_categories(Reference(ws0, min_col=1, min_row=5, max_row=last_sc_row)); ch1.legend = None; ch1.width = 16; ch1.height = 9
    ws0.add_chart(ch1, f"A{chart_r}")

    ch2 = LineChart(); ch2.style = 12; ch2.title = "1~12 月六大冷源月度 PUE 趋势"
    ch2.add_data(Reference(ws0, min_col=5, max_col=10, min_row=m_hdr_r, max_row=m_hdr_r + 12), titles_from_data=True)
    ch2.set_categories(Reference(ws0, min_col=1, min_row=m_hdr_r + 1, max_row=m_hdr_r + 12)); ch2.width = 20; ch2.height = 9
    ws0.add_chart(ch2, f"H{chart_r}")

    set_col_widths(ws0, {1: 24, 2: 30, 3: 11, 4: 13, 5: 11, 6: 11, 7: 11, 8: 11, 9: 11, 10: 12, 11: 12, 12: 12, 13: 13, 14: 22, 15: 11, 16: 11, 17: 11, 18: 11})

    # Sheet 2: Rooms & Terminal Check
    ws2 = wb.create_sheet("02_机房负荷与末端校核")
    ws2.sheet_properties.tabColor = "2563EB"
    style_banner(ws2, 1, 16, "机房区空调负荷与风/液末端满足校核明细表", True)
    r_hdrs = ["楼层", "机房名称", "面积(㎡)", "总IT(kW)", "液冷IT(kW)", "风冷IT(kW)", "风冷所需冷负荷(kW)", "总冷负荷(kW)",
              "风冷末端", "主/备(台)", "风冷配置冷量(kW)", "风冷校核比", "风冷判定", "CDU主/备", "CDU配置冷量(kW)", "CDU判定"]
    for ci, h in enumerate(r_hdrs, 1):
        c = ws2.cell(3, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws2.row_dimensions[3].height = 26
    for idx, rm in enumerate(res["loads"]["rooms"], start=4):
        vals = [
            rm["floor"], rm["name"], rm["area"], rm["it_tot"], rm["it_liq"], rm["it_wind"], rm["q_wind_req"], rm["q_tot"],
            f"{rm['ac_type']}({rm['ac_cap']}kW)", f"{rm['ac_m']}+{rm['ac_b']}", rm["ac_cap_tot"], rm["ac_ratio"], rm["ac_status"],
            f"{rm['cdu_m']}+{rm['cdu_b']}", rm["cdu_cap_tot"], rm["cdu_status"]
        ]
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(idx, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
            c.alignment = ALIGN_CENTER if ci in (1, 9, 10, 13, 14, 16) else (ALIGN_LEFT if ci == 2 else ALIGN_RIGHT)
            if ci in (13, 16) and isinstance(v, str):
                if v.startswith("✓"): c.fill = FILL_GREEN; c.font = FONT_OK
                elif v.startswith("⚠"): c.fill = FILL_RED; c.font = FONT_WARN
    set_col_widths(ws2, {1: 8, 2: 20, 3: 10, 4: 11, 5: 11, 6: 11, 7: 14, 8: 12, 9: 20, 10: 10, 11: 14, 12: 10, 13: 16, 14: 10, 15: 14, 16: 16})

    # Sheets 3~8: All 6 Cold Source Equipment + Water Treatment BOMs + Vendor PK
    for idx_s, sc in enumerate(res["schemes"], start=3):
        short = sc["name"].split("：")[1] if "：" in sc["name"] else sc["name"]
        ws = wb.create_sheet(_safe_sheet_name(f"0{idx_s}_{short}"))
        ws.sheet_properties.tabColor = "0D9488"
        style_banner(ws, 1, 13, f"{sc['name']}（{sc['arch']}）— 主设备与辅助水处理选型清单", True)
        eh = ["序号", "设备名称", "设计需求", "单位", "单台规格", "单台功率(kW)", "主用", "备用", "总数", "主用总能力", "校核状态", "参考单价(万)", "投资估算(万)"]
        for ci, h in enumerate(eh, 1):
            c = ws.cell(3, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
        r = 4
        for it in sc["equip_main"]["items"]:
            vals = [it["idx"], it["name"], it["req"], it["unit"], it["spec"], it["pwr"], it["main"], it["bak"], it["tot"], it["cap"], it["status"], it["price"], it["capex"]]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
                c.alignment = ALIGN_LEFT if ci == 2 else (ALIGN_CENTER if ci in (1, 4, 11) else ALIGN_RIGHT)
            r += 1
        ws.cell(r, 2, "主设备小计").font = FONT_BOLD; ws.cell(r, 6, sc["equip_main"]["total_pwr"]).font = FONT_BOLD; ws.cell(r, 9, sc["equip_main"]["total_cnt"]).font = FONT_BOLD; ws.cell(r, 13, sc["equip_main"]["total_capex"]).font = FONT_BOLD
        for ci in range(1, 14): ws.cell(r, ci).fill = FILL_TOTAL; ws.cell(r, ci).border = BORDER_TOTAL
        r += 2
        style_banner(ws, r, 13, "配套辅助水处理系统（超滤UF / 软化水 / RO纯水 / 智能加药 / 旁滤 / 定压补水 / 12h水池）同步选型")
        r += 1
        for ci, h in enumerate(eh, 1):
            c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
        r += 1
        for it in sc["equip_wt"]["items"]:
            vals = [it["idx"], it["name"], it["req"], it["unit"], it["spec"], it["pwr"], it["main"], it["bak"], it["tot"], it["cap"], it["status"], it["price"], it["capex"]]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_DATA
                c.alignment = ALIGN_LEFT if ci == 2 else (ALIGN_CENTER if ci in (1, 4, 11) else ALIGN_RIGHT)
            r += 1
        ws.cell(r, 2, "水处理系统小计").font = FONT_BOLD; ws.cell(r, 6, sc["equip_wt"]["total_pwr"]).font = FONT_BOLD; ws.cell(r, 9, sc["equip_wt"]["total_cnt"]).font = FONT_BOLD; ws.cell(r, 13, sc["equip_wt"]["total_capex"]).font = FONT_BOLD
        for ci in range(1, 14): ws.cell(r, ci).fill = FILL_TOTAL; ws.cell(r, ci).border = BORDER_TOTAL

        if sc.get("vendor_pk"):
            r += 2
            if "pue_cold" in sc["vendor_pk"][0]:
                style_banner(ws, r, 13, "四组参考机型同工况比选（冷备 vs 热备对比）")
                r += 1
                for ci, h in enumerate(["参考机型", "冷备年均COP", "冷备PUE", "热备年均COP", "热备PUE", "热备降PUE", "状态"], 1):
                    c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
                r += 1
                for vp in sc["vendor_pk"]:
                    for ci, v in enumerate([vp["vendor"], vp["cop_cold"], vp["pue_cold"], vp["cop_hot"], vp["pue_hot"], vp["hot_delta"], "✓ 当前" if vp["active"] else ""], 1):
                        c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_BOLD if vp["active"] else FONT_DATA
                    r += 1
            else:
                style_banner(ws, r, 13, "多联氟泵五组参考机型同工况实测 PK")
                r += 1
                for ci, h in enumerate(["厂家/机型", "年均COP", "全年PUE", "CLF", "状态"], 1):
                    c = ws.cell(r, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
                r += 1
                for vp in sc["vendor_pk"]:
                    for ci, v in enumerate([vp["vendor"], vp["avg_cop"], vp["pue"], vp["clf"], "✓ 当前" if vp["active"] else ""], 1):
                        c = ws.cell(r, ci, v); c.border = BORDER_THIN; c.font = FONT_BOLD if vp["active"] else FONT_DATA
                    r += 1
        set_col_widths(ws, {1: 6, 2: 36, 3: 13, 4: 10, 5: 11, 6: 12, 7: 8, 8: 8, 9: 8, 10: 13, 11: 11, 12: 12, 13: 13})

    _append_chief_engineer_sheet(wb, res, "09_板换一二次温度与总工提资")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
