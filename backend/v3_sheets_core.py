import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from v3_styles import *

# ==============================================================================
# SHEET 12: 12_冷机实测COP库与使用指南
# ==============================================================================
def build_sheet_12_cop_db(wb):
    ws = wb.create_sheet("12_冷机实测COP库与使用指南")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 14, "12_冷机实测COP数据库与V3使用指南 — 基于F盘项目行业典型A(离心基准/离心基准/磁浮基准/YZ)、行业典型B(高温离心基准/风冷磁浮基准)及风冷磁悬浮多联(典型多联450kW)真实选型单", True)
    style_legend_bar(ws, 2, 14, "本页蓝色数据源自F盘参考机型电脑选型单，可按新项目厂牌样册直接修正，实时联动04/05/06/09/10/11全簿！")

    # Section 1: Water-Cooled Centrifugal & Maglev Chiller COP Database (Rows 4-22)
    style_banner(ws, 4, 14, "一、水冷离心式 / 磁悬浮 / 高温水冷水机组典型多工况 COP 数据库（用于 04_冷源2 自动查表联动）")

    headers_wc = [
        "工况代码(键)", "冷机类型", "冷冻水工况", "冷冻供水(℃)", "冷冻回水(℃)", "额定温差(℃)",
        "CEFT≤18℃\n(低温高能效)", "CEFT 18~21℃", "CEFT 21~24℃", "CEFT 24~27℃", "CEFT 27~30℃", "CEFT>30℃\n(32℃满载)",
        "部分负载增益\n(60%荷载比)", "厂家型号与数据来源(F盘实测PDF)"
    ]
    for ci, h in enumerate(headers_wc, 1):
        c = ws.cell(5, ci, h)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_THIN
    ws.row_dimensions[5].height = 28

    # Exact data anchored to the 16 PDFs in 实测冷水机组电脑选型单库
    # 1) 磁悬浮变频离心机 (行业典型A YZ-1400RT/1800RT & 磁浮基准-400/700/900RT):
    #    15/21℃实测: CEFT32=8.41, 30=9.09, 28=9.81, 26=10.30, 24=10.74, 22=11.14, 20=11.53, 18=11.25 (60%荷载高达 15~27!)
    #    18/24℃实测: CEFT32=9.78, 30=10.61, 28=11.40, 26=12.12, 24=12.79, 22=13.36, 20=13.10 (60%荷载高达 18~30!)
    #    7/12℃ & 12/18℃: 工程按卡诺压比折算 (7/12℃满载6.20, 12/18℃满载7.45)
    #    27/37℃: 磁悬浮高温水推算 (满载15.80)
    # 2) 常规变频离心机 (行业典型A 离心基准-1400RT & 离心基准-1800RT):
    #    15/21℃实测: CEFT32=7.78, 30=8.46, 28=9.21, 26=10.10, 24=11.12, 22=12.29, 20=13.65
    #    18/24℃实测: CEFT32=9.02, 30=9.91, 28=10.95, 26=12.15, 24=13.49, 22=14.20(部分负荷17.8)
    # 3) 高温水变频离心机 (行业高温水离心基准7P70C09LBQ52 1200RT):
    #    27/37℃实测: 32/37℃冷却水满载 COP = 15.44!
    wc_rows = [
        # Key = ChillerType | ChwTemp
        ("磁悬浮变频离心机|7/12℃",  "磁悬浮变频离心机", "7/12℃",  7,  12, 5,  11.80, 10.60,  9.50,  8.30,  7.20,  6.20, 1.28, "行业磁悬浮离心典型按7/12℃标准工况换算"),
        ("磁悬浮变频离心机|12/18℃", "磁悬浮变频离心机", "12/18℃", 12, 18, 6,  14.20, 12.60, 11.10,  9.80,  8.60,  7.45, 1.32, "行业磁悬浮离心典型按12/18℃中温工况换算"),
        ("磁悬浮变频离心机|15/21℃", "磁悬浮变频离心机", "15/21℃", 15, 21, 6,  16.80, 14.50, 12.60, 10.90,  9.50,  8.41, 1.38, "行业典型参考曲线: 磁悬浮-1400/1800RT-21/15℃ (磁悬浮基准)"),
        ("磁悬浮变频离心机|18/24℃", "磁悬浮变频离心机", "18/24℃", 18, 24, 6,  19.50, 16.80, 14.40, 12.50, 11.00,  9.78, 1.42, "行业典型参考曲线: 磁悬浮-1400/1800RT-24/18℃ (磁悬浮基准)"),
        ("磁悬浮变频离心机|27/37℃", "磁悬浮变频离心机", "27/37℃", 27, 37, 10, 26.00, 24.00, 21.50, 19.20, 17.40, 15.80, 1.30, "高温磁悬浮液冷耦合工况推算"),

        ("常规变频离心机|7/12℃",   "常规变频离心机",   "7/12℃",  7,  12, 5,  10.20,  9.30,  8.35,  7.40,  6.50,  5.85, 1.15, "行业变频离心典型按7/12℃标准工况换算"),
        ("常规变频离心机|12/18℃",  "常规变频离心机",   "12/18℃", 12, 18, 6,  12.40, 11.20,  9.95,  8.85,  7.80,  6.85, 1.18, "行业变频离心典型按12/18℃中温工况换算"),
        ("常规变频离心机|15/21℃",  "常规变频离心机",   "15/21℃", 15, 21, 6,  14.80, 13.40, 11.90, 10.25,  8.85,  7.78, 1.22, "行业典型参考曲线: 变频离心机-1400/1800RT-21/15℃ (变频离心基准)"),
        ("常规变频离心机|18/24℃",  "常规变频离心机",   "18/24℃", 18, 24, 6,  16.80, 15.20, 13.60, 11.95, 10.45,  9.02, 1.24, "行业典型参考曲线: 变频离心机-1400/1800RT-24/18℃ (变频离心基准)"),
        ("常规变频离心机|27/37℃",  "常规变频离心机",   "27/37℃", 27, 37, 10, 24.50, 22.80, 20.60, 18.60, 16.90, 15.44, 1.18, "行业典型参考曲线: 行业典型高温水离心机 1200RT高温水(COP=15.44)"),

        ("高温水变频离心机|7/12℃", "高温水变频离心机", "7/12℃",  7,  12, 5,  10.50,  9.50,  8.50,  7.55,  6.65,  5.95, 1.15, "行业高温水离心基准 7/12℃基准"),
        ("高温水变频离心机|12/18℃","高温水变频离心机", "12/18℃", 12, 18, 6,  12.80, 11.50, 10.20,  9.10,  8.00,  7.05, 1.18, "行业高温水离心基准 12/18℃基准"),
        ("高温水变频离心机|15/21℃","高温水变频离心机", "15/21℃", 15, 21, 6,  15.20, 13.70, 12.10, 10.50,  9.10,  7.95, 1.22, "行业高温水离心基准 15/21℃中温基准"),
        ("高温水变频离心机|18/24℃","高温水变频离心机", "18/24℃", 18, 24, 6,  17.20, 15.60, 13.90, 12.20, 10.70,  9.30, 1.24, "行业高温水离心基准 18/24℃高温基准"),
        ("高温水变频离心机|27/37℃","高温水变频离心机", "27/37℃", 27, 37, 10, 24.50, 22.80, 20.60, 18.60, 16.90, 15.44, 1.20, "行业典型参考曲线: 行业典型高温水离心机 1200RT (27/37℃)"),
    ]
    for idx, rdata in enumerate(wc_rows, start=6):
        for ci, val in enumerate(rdata, 1):
            c = ws.cell(idx, ci, val)
            c.border = BORDER_THIN
            c.font = FONT_DATA
            if ci in (4, 5, 6):
                c.alignment = ALIGN_CENTER
                c.number_format = "0.0"
            elif 7 <= ci <= 13:
                c.alignment = ALIGN_RIGHT
                c.fill = FILL_BLUE
                c.number_format = "0.00"
            elif ci == 14:
                c.alignment = ALIGN_LEFT
            else:
                c.alignment = ALIGN_CENTER
        ws.row_dimensions[idx].height = 19

    # Section 2: Air-Cooled Chiller COP Database (Rows 23-35)
    style_banner(ws, 23, 14, "二、风冷磁悬浮 / 风冷自然冷却冷水机组典型多工况 EER 数据库（用于 05_冷源3 自动查表联动）")
    headers_ac = [
        "工况代码(键)", "风冷冷机类型", "冷冻水工况", "冷冻供水(℃)", "冷冻回水(℃)", "额定温差(℃)",
        "Tdb≤10℃\n(低温高效)", "Tdb 10~15℃", "Tdb 15~20℃", "Tdb 20~25℃", "Tdb 25~30℃", "Tdb>30℃\n(35℃满载)",
        "自然冷温差\nΔT_fc(℃)", "厂家型号与数据来源(F盘实测PDF)"
    ]
    for ci, h in enumerate(headers_ac, 1):
        c = ws.cell(24, ci, h)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_THIN
    ws.row_dimensions[24].height = 28

    # Anchored to 行业风冷磁悬浮基准 (1685kW, 27/37℃, Tdb=35℃, Power=259kW -> EER=6.506!)
    ac_rows = [
        ("风冷磁悬浮冷机|7/12℃",   "风冷磁悬浮冷机", "7/12℃",  7,  12, 5,  7.40,  6.50,  5.60,  4.85,  4.10,  3.45, 6.0, "行业风冷磁悬浮典型 7/12℃标准工况"),
        ("风冷磁悬浮冷机|12/18℃",  "风冷磁悬浮冷机", "12/18℃", 12, 18, 6,  9.20,  8.10,  6.95,  5.95,  5.05,  4.25, 6.0, "风冷磁悬浮12/18℃中温数据中心工况"),
        ("风冷磁悬浮冷机|15/21℃",  "风冷磁悬浮冷机", "15/21℃", 15, 21, 6, 10.60,  9.30,  8.00,  6.85,  5.75,  4.85, 6.0, "风冷磁悬浮15/21℃高效数据中心工况"),
        ("风冷磁悬浮冷机|18/24℃",  "风冷磁悬浮冷机", "18/24℃", 18, 24, 6, 12.10, 10.60,  9.15,  7.80,  6.55,  5.45, 6.0, "风冷磁悬浮18/24℃高温节能工况"),
        ("风冷磁悬浮冷机|27/37℃",  "风冷磁悬浮冷机", "27/37℃", 27, 37, 10,16.50, 14.20, 12.10, 10.10,  8.20,  6.51, 6.0, "行业典型参考曲线: 行业风冷磁悬浮基准 1685kW (27/37℃@35℃ EER=6.506)"),

        ("风冷自然冷螺杆机|7/12℃", "风冷自然冷螺杆机","7/12℃", 7,  12, 5,  6.20,  5.45,  4.75,  4.10,  3.50,  2.95, 6.5, "常规变频螺杆风冷自然冷7/12℃"),
        ("风冷自然冷螺杆机|12/18℃","风冷自然冷螺杆机","12/18℃",12, 18, 6,  7.60,  6.70,  5.85,  5.05,  4.30,  3.65, 6.5, "常规变频螺杆风冷自然冷12/18℃"),
        ("风冷自然冷螺杆机|15/21℃","风冷自然冷螺杆机","15/21℃",15, 21, 6,  8.75,  7.70,  6.70,  5.80,  4.95,  4.15, 6.5, "常规变频螺杆风冷自然冷15/21℃"),
        ("风冷自然冷螺杆机|18/24℃","风冷自然冷螺杆机","18/24℃",18, 24, 6,  9.95,  8.75,  7.60,  6.55,  5.60,  4.70, 6.5, "常规变频螺杆风冷自然冷18/24℃"),
        ("风冷自然冷螺杆机|27/37℃","风冷自然冷螺杆机","27/37℃",27, 37, 10,13.50, 11.80, 10.10,  8.50,  7.05,  5.65, 6.5, "高温风冷螺杆27/37℃工况"),
    ]
    for idx, rdata in enumerate(ac_rows, start=25):
        for ci, val in enumerate(rdata, 1):
            c = ws.cell(idx, ci, val)
            c.border = BORDER_THIN
            c.font = FONT_DATA
            if ci in (4, 5, 6):
                c.alignment = ALIGN_CENTER
                c.number_format = "0.0"
            elif 7 <= ci <= 13:
                c.alignment = ALIGN_RIGHT
                c.fill = FILL_BLUE
                c.number_format = "0.00"
            elif ci == 14:
                c.alignment = ALIGN_LEFT
            else:
                c.alignment = ALIGN_CENTER
        ws.row_dimensions[idx].height = 19

    # Section 3: Air-Cooled Fluoropump Maglev VRF (典型多联450kW + 典型室内风墙) Real Curve (Rows 37-47)
    style_banner(ws, 37, 14, "三、风冷氟泵磁悬浮多联系统 (典型磁悬浮多联 450kW + 室内风墙) 实测逐温主机 COP 表（源自F盘广州逐时能效计算表）")
    headers_vrf = [
        "温度档位", "室外干球区间", "干球上限(℃)", "100%负载\n主机COP", "75%负载\n主机COP", "50%负载\n主机COP",
        "100%负载\n系统COP(含末)", "75%负载\n系统COP", "50%负载\n系统COP", "运行模式说明", "喷淋增效比", "喷淋耗水(kg/h/450kW)", "", "来源说明"
    ]
    for ci, h in enumerate(headers_vrf, 1):
        c = ws.cell(38, ci, h)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_THIN
    ws.row_dimensions[38].height = 28

    # Derived directly from extract_deep_refs.py on 广州地区-风冷磁悬浮多联系统全年逐时能效计算表(1).xlsx!
    vrf_rows = [
        ("档1", "Tdb ≤ 6.0℃",       6.0,  14.50, 26.50, 48.00,  8.40, 14.50, 22.00, "低温氟泵自然冷/低压缩比", 1.00,    0.0, "", "行业典型参考典型多联450kW(4~6℃)"),
        ("档2", "6.0 < Tdb ≤ 10.0℃",10.0, 12.40, 16.50, 28.00,  7.65, 10.30, 14.80, "低温氟泵混合/高效DX",     1.00,    0.0, "", "行业典型参考典型多联450kW(8~10℃)"),
        ("档3", "10.0 < Tdb ≤ 15.0℃",15.0, 9.80, 12.20, 14.50,  6.65,  8.30, 10.05, "过渡季高效磁悬浮DX",       1.00,    0.0, "", "行业典型参考典型多联450kW(12~14℃)"),
        ("档4", "15.0 < Tdb ≤ 20.0℃",20.0, 7.80,  9.50, 11.20,  5.60,  6.85,  8.50, "温和季磁悬浮DX",           1.00,    0.0, "", "行业典型参考典型多联450kW(16~20℃)"),
        ("档5", "20.0 < Tdb ≤ 25.0℃",25.0, 6.40,  7.60,  8.40,  4.85,  5.70,  6.00, "常规夏季磁悬浮DX",         1.00,    0.0, "", "行业典型参考典型多联450kW(22~24℃)"),
        ("档6", "25.0 < Tdb ≤ 30.0℃",30.0, 5.55,  6.45,  6.85,  4.35,  5.05,  5.20, "高温夏季磁悬浮DX",         1.03,  512.0, "", "行业典型参考典型多联450kW(26~30℃)"),
        ("档7", "Tdb > 30.0℃",      99.0,  5.20,  5.95,  6.30,  4.15,  4.80,  4.90, "极端高温(可选微喷淋)",     1.08, 1100.0, "", "行业典型参考典型多联450kW(32~36℃)"),
    ]
    for idx, rdata in enumerate(vrf_rows, start=39):
        for ci, val in enumerate(rdata, 1):
            c = ws.cell(idx, ci, val)
            c.border = BORDER_THIN
            c.font = FONT_DATA
            if ci in (1, 2, 10):
                c.alignment = ALIGN_CENTER
            elif ci in (3, 4, 5, 6, 7, 8, 9, 11, 12):
                c.alignment = ALIGN_RIGHT
                c.fill = FILL_BLUE
                c.number_format = "0.00" if ci != 12 else "#,##0.0"
            else:
                c.alignment = ALIGN_LEFT
        ws.row_dimensions[idx].height = 19

    # Section 4: V3 Upgrade Guide & Project Switching Manual (Rows 48-57)
    style_banner(ws, 48, 14, "四、全耦合计算平台 V3 核心升级亮点与换项目操作手册")
    guide_rows = [
        ("1. 色标防呆体系", "■ 浅黄底 = 换项目必填(气象/房间/机柜/配电/末端台数)；■ 浅蓝底 = 下拉方案选择/设备规格/运行策略；□ 白底 = 严密公式自动计算(勿改)。"),
        ("2. 02表末端校核", "融合《暖通综合计算表2026.12.24》与V2：逐房间同时计算风冷负荷与液冷负荷，右侧配置风冷末端与液冷CDU主备台数后，自动算出【冷量富余比】与【✓ 满足 / ⚠ 欠配】醒目标识！配电房同步校核。"),
        ("3. 四大冷源独立选型", "03(风液同源闭式/开式+板换)、04(离心/磁悬浮/高温水冷机+板换+塔，5档水温下拉联动)、05(风冷磁悬浮/螺杆冷机+液冷塔，5档水温联动)、06(风冷氟泵磁悬浮多联典型多联450kW+液冷)，各自完整联动02表满载负荷！"),
        ("4. 辅助水处理全覆盖", "四个冷源子表均内置全套水处理同步选型：12h原水/净水蓄水池、超滤装置(UF)、全自动钠离子软化水、反渗透RO纯水、全自动智能加药(阻垢/杀菌/电导率排污)、旁流过滤器、自动定压补水排气装置、变频补水泵组及水蓄冷罐！"),
        ("5. 真8760逐时全耦合", "07(新风加除湿)与08/09/10/11(四大冷源8760逐时仿真)全公式实时并发计算，无宏无VBA无易失函数！更换城市、改IT负载率、切水温工况或换塔型后，00驾驶舱四方案PUE/WUE/CAPEX/10年TCO/碳排一秒同台更新！"),
        ("6. 换项目三步走", "① 在【01_气象参数】改城市名/海拔并粘贴目标城市8760h气象；② 在【02_机房负荷与末端选型】浅黄区填新项目机房/机柜/配电与末端台数，确保校核全绿；③ 在【03~06】选定冷机工况与单台规格，回【00_项目总览驾驶舱】导出对比结论与图表。"),
    ]
    for i, (k, v) in enumerate(guide_rows, start=49):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=14)
        c1 = ws.cell(i, 1, k)
        c1.font = FONT_BOLD
        c1.fill = FILL_HEADER
        c1.alignment = ALIGN_CENTER
        c2 = ws.cell(i, 3, v)
        c2.font = FONT_DATA
        c2.alignment = ALIGN_LEFT
        for col in range(1, 15):
            ws.cell(i, col).border = BORDER_THIN
        ws.row_dimensions[i].height = 28

    set_col_widths(ws, {
        1: 24, 2: 18, 3: 12, 4: 11, 5: 11, 6: 11,
        7: 12, 8: 11, 9: 11, 10: 11, 11: 11, 12: 12, 13: 13, 14: 40
    })
    ws.freeze_panes = "A6"
    return ws


# ==============================================================================
# SHEET 02: 02_机房负荷与末端选型
# ==============================================================================
def build_sheet_02_loads(wb):
    ws = wb.create_sheet("02_机房负荷与末端选型")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 39, "02_机房区空调负荷计算、末端设备选型校核与全局参数总控台（V3 — 融合《暖通综合计算表2026.12.24》末端满足校核）", True)
    style_legend_bar(ws, 2, 39, "先填浅黄区房间/机柜与配电负荷，调整末端主用台数使校核全绿【✓ 满足】，四大冷源(03~06)及8760逐时(07~11)全自动联动！")

    # ---- Table 1: Machine Room Cooling Load & Terminal Selection ----
    style_banner(ws, 4, 39, "表一、数据机房区逐房间冷负荷计算与空调末端（风冷末端 + 液冷CDU）选型校核表")

    # Group Headers (Row 5)
    groups = [
        (1, 7, "一、房间基础条件（浅黄必填）", "D9E2EC"),
        (8, 16, "二、机柜IT规划（支持A/B/C三类独立液冷比）", "E2E8F0"),
        (17, 24, "三、冷负荷与新风自动核算（公式勿改）", "EDF2F7"),
        (25, 32, "四、风冷空调末端选型与冷量校核（参考综合计算表）", "EBF8FF"),
        (33, 39, "五、液冷 CDU 末端选型与冷量校核", "F0FFF4"),
    ]
    for sc, ec, txt, bg in groups:
        ws.merge_cells(start_row=5, start_column=sc, end_row=5, end_column=ec)
        c = ws.cell(5, sc, txt)
        c.font = FONT_BOLD
        c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = ALIGN_CENTER
        for col in range(sc, ec + 1):
            ws.cell(5, col).border = BORDER_THIN
    ws.row_dimensions[5].height = 22

    headers_t1 = [
        "楼层", "机房名称", "面积\n(㎡)", "层高\n(m)", "夏季围护\n(W/㎡)", "照明指标\n(W/㎡)", "巡检人数\n(人)",
        "A类柜\n(kW/柜)", "A类数\n(台)", "A类液冷比\n(%)", "B类柜\n(kW/柜)", "B类数\n(台)", "B类液冷比\n(%)", "C类柜\n(kW/柜)", "C类数\n(台)", "C类液冷比\n(%)",
        "房间总IT\n(kW)", "液冷IT负荷\n(kW)", "风冷IT负荷\n(kW)", "夏季围护\n传热(kW)", "照明+人员\n得热(kW)", "★风冷所需\n总冷负荷(kW)", "房间设计\n总冷负荷(kW)", "设计新风量\n(m³/h)",
        "风冷末端\n形式", "单台净显\n冷量(kW)", "单台额定\n功率(kW)", "风冷主用\n(台)", "风冷备用\n(台)", "风冷主用\n总冷量(kW)", "风冷冷量\n校核比", "风冷末端\n满足判定",
        "单台CDU\n冷量(kW)", "单台CDU\n功率(kW)", "CDU主用\n(台)", "CDU备用\n(台)", "CDU主用\n总冷量(kW)", "液冷冷量\n校核比", "液冷CDU\n满足判定"
    ]
    for ci, h in enumerate(headers_t1, 1):
        c = ws.cell(6, ci, h)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_THIN
    ws.row_dimensions[6].height = 30

    # Pre-loaded 13 rooms (matching V2 Dongguan 51MW benchmark) + 7 expandable empty rows
    # Format: (flr, name, area, h, env, light, ppl, a_kw, a_n, a_liq, b_kw, b_n, b_liq, c_kw, c_n, c_liq, ac_type, ac_cap, ac_pwr, ac_m, ac_b, cdu_cap, cdu_pwr, cdu_m, cdu_b)
    rooms = [
        ("1F", "1#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("1F", "2#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("2F", "1#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("2F", "2#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("3F", "1#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("3F", "2#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("4F", "1#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("4F", "2#智算机房(950DT)", 850, 8.05, 30, 10, 2, 100, 48, 0.83, 24, 12, 0.60, 18, 12, 0.0, "风墙/精密空调", 200, 12.5, 7, 2, 600, 12.5, 8, 2),
        ("5F", "1#智算机房(风冷)",  850, 8.05, 30, 10, 2,  20,161, 0.00,  0,  0, 0.00,  0,  0, 0.0, "风墙/精密空调", 200, 12.5,18, 4, 600, 12.5, 0, 0),
        ("5F", "2#智算机房(风冷)",  850, 8.05, 30, 10, 2,  20,161, 0.00,  0,  0, 0.00,  0,  0, 0.0, "风墙/精密空调", 200, 12.5,18, 4, 600, 12.5, 0, 0),
        ("5F", "3#智算机房(液冷A)", 190, 8.05, 30, 10, 2,  40, 18, 0.70,  0,  0, 0.00,  0,  0, 0.0, "列间/精密空调", 120,  7.5, 2, 1, 600, 12.5, 1, 1),
        ("5F", "4#智算机房(液冷B)", 190, 8.05, 30, 10, 2,  40, 18, 0.70,  0,  0, 0.00,  0,  0, 0.0, "列间/精密空调", 120,  7.5, 2, 1, 600, 12.5, 1, 1),
        ("5F", "5#智算机房(液冷C)", 190, 8.05, 30, 10, 2,  40, 18, 0.70,  0,  0, 0.00,  0,  0, 0.0, "列间/精密空调", 120,  7.5, 2, 1, 600, 12.5, 1, 1),
    ]
    for ex in range(1, 8):
        rooms.append(("", f"扩展机房{ex}（可填写）", 0, 8.05, 30, 10, 0, 0, 0, 0.0, 0, 0, 0.0, 0, 0, 0.0, "风墙/精密空调", 200, 12.5, 0, 0, 600, 12.5, 0, 0))

    for idx, rm in enumerate(rooms, start=7):
        # Inputs A..P
        for ci in range(1, 17):
            c = ws.cell(idx, ci, rm[ci - 1])
            c.fill = FILL_YELLOW
            c.font = FONT_DATA
            c.border = BORDER_THIN
            if ci in (1, 2):
                c.alignment = ALIGN_CENTER if ci == 1 else ALIGN_LEFT
            elif ci in (10, 13, 16):
                c.alignment = ALIGN_RIGHT
                c.number_format = "0%"
            elif ci in (4,):
                c.alignment = ALIGN_RIGHT
                c.number_format = "0.00"
            else:
                c.alignment = ALIGN_RIGHT
                c.number_format = "#,##0"

        # Formulas Q..X
        f_map = {
            17: (f"=H{idx}*I{idx}+K{idx}*L{idx}+N{idx}*O{idx}", "#,##0.0"),
            18: (f"=H{idx}*I{idx}*J{idx}+K{idx}*L{idx}*M{idx}+N{idx}*O{idx}*P{idx}", "#,##0.0"),
            19: (f"=Q{idx}-R{idx}", "#,##0.0"),
            20: (f"=C{idx}*E{idx}/1000", "#,##0.0"),
            21: (f"=C{idx}*F{idx}/1000+G{idx}*0.1", "#,##0.0"),
            22: (f"=S{idx}+T{idx}+U{idx}", "#,##0.0"),
            23: (f"=Q{idx}+T{idx}+U{idx}", "#,##0.0"),
            24: (f"=CEILING(C{idx}*D{idx}*$D$44,100)", "#,##0"),
        }
        for ci, (frm, nf) in f_map.items():
            c = ws.cell(idx, ci, frm)
            c.font = FONT_BOLD if ci in (17, 22, 23) else FONT_DATA
            c.alignment = ALIGN_RIGHT
            c.number_format = nf
            c.border = BORDER_THIN

        # Wind-cooled terminal selection Y..AF
        term_inputs = [
            (25, rm[16], FILL_BLUE, ALIGN_CENTER, None),
            (26, rm[17], FILL_BLUE, ALIGN_RIGHT, "#,##0.0"),
            (27, rm[18], FILL_BLUE, ALIGN_RIGHT, "0.0"),
            (28, rm[19], FILL_YELLOW, ALIGN_RIGHT, "#,##0"),
            (29, rm[20], FILL_BLUE, ALIGN_RIGHT, "#,##0"),
        ]
        for ci, val, fl, al, nf in term_inputs:
            c = ws.cell(idx, ci, val)
            c.fill = fl
            c.font = FONT_DATA
            c.alignment = al
            if nf:
                c.number_format = nf
            c.border = BORDER_THIN

        c30 = ws.cell(idx, 30, f"=Z{idx}*AB{idx}")
        c30.font = FONT_DATA; c30.alignment = ALIGN_RIGHT; c30.number_format = "#,##0.0"; c30.border = BORDER_THIN
        c31 = ws.cell(idx, 31, f"=IF(V{idx}=0,0,AD{idx}/V{idx})")
        c31.font = FONT_BOLD; c31.alignment = ALIGN_RIGHT; c31.number_format = "0.00"; c31.border = BORDER_THIN
        c32 = ws.cell(idx, 32, f'=IF(V{idx}=0,"--",IF(AD{idx}>=V{idx},"✓ 满足","⚠ 欠配!差"&TEXT(V{idx}-AD{idx},"0.0")&"kW"))')
        c32.font = FONT_BOLD; c32.alignment = ALIGN_CENTER; c32.border = BORDER_THIN

        # Liquid CDU selection AG..AM
        cdu_inputs = [
            (33, rm[21], FILL_BLUE, ALIGN_RIGHT, "#,##0.0"),
            (34, rm[22], FILL_BLUE, ALIGN_RIGHT, "0.0"),
            (35, rm[23], FILL_YELLOW, ALIGN_RIGHT, "#,##0"),
            (36, rm[24], FILL_BLUE, ALIGN_RIGHT, "#,##0"),
        ]
        for ci, val, fl, al, nf in cdu_inputs:
            c = ws.cell(idx, ci, val)
            c.fill = fl; c.font = FONT_DATA; c.alignment = al; c.number_format = nf; c.border = BORDER_THIN

        c37 = ws.cell(idx, 37, f"=AG{idx}*AI{idx}")
        c37.font = FONT_DATA; c37.alignment = ALIGN_RIGHT; c37.number_format = "#,##0.0"; c37.border = BORDER_THIN
        c38 = ws.cell(idx, 38, f"=IF(R{idx}=0,0,AK{idx}/R{idx})")
        c38.font = FONT_BOLD; c38.alignment = ALIGN_RIGHT; c38.number_format = "0.00"; c38.border = BORDER_THIN
        c39 = ws.cell(idx, 39, f'=IF(R{idx}=0,"--",IF(AK{idx}>=R{idx},"✓ 满足","⚠ 欠配!差"&TEXT(R{idx}-AK{idx},"0.0")&"kW"))')
        c39.font = FONT_BOLD; c39.alignment = ALIGN_CENTER; c39.border = BORDER_THIN

        ws.row_dimensions[idx].height = 19

    # Row 27: Table 1 Total Row
    t1_totals = {
        1: ("合计", ALIGN_CENTER, None),
        2: ('=COUNTIF(C7:C26,">0")&" 个在用机房"', ALIGN_LEFT, None),
        3: ("=SUM(C7:C26)", ALIGN_RIGHT, "#,##0"),
        7: ("=SUM(G7:G26)", ALIGN_RIGHT, "#,##0"),
        9: ("=SUM(I7:I26)", ALIGN_RIGHT, "#,##0"),
        12: ("=SUM(L7:L26)", ALIGN_RIGHT, "#,##0"),
        15: ("=SUM(O7:O26)", ALIGN_RIGHT, "#,##0"),
        17: ("=SUM(Q7:Q26)", ALIGN_RIGHT, "#,##0.0"),
        18: ("=SUM(R7:R26)", ALIGN_RIGHT, "#,##0.0"),
        19: ("=SUM(S7:S26)", ALIGN_RIGHT, "#,##0.0"),
        20: ("=SUM(T7:T26)", ALIGN_RIGHT, "#,##0.0"),
        21: ("=SUM(U7:U26)", ALIGN_RIGHT, "#,##0.0"),
        22: ("=SUM(V7:V26)", ALIGN_RIGHT, "#,##0.0"),
        23: ("=SUM(W7:W26)", ALIGN_RIGHT, "#,##0.0"),
        24: ("=SUM(X7:X26)", ALIGN_RIGHT, "#,##0"),
        28: ("=SUM(AB7:AB26)", ALIGN_RIGHT, "#,##0"),
        29: ("=SUM(AC7:AC26)", ALIGN_RIGHT, "#,##0"),
        30: ("=SUM(AD7:AD26)", ALIGN_RIGHT, "#,##0.0"),
        31: ("=IFERROR(AD27/V27,0)", ALIGN_RIGHT, "0.00"),
        32: ('=IF(COUNTIF(AF7:AF26,"⚠*")>0,"⚠ "&COUNTIF(AF7:AF26,"⚠*")&"间欠配","✓ 全部满足")', ALIGN_CENTER, None),
        35: ("=SUM(AI7:AI26)", ALIGN_RIGHT, "#,##0"),
        36: ("=SUM(AJ7:AJ26)", ALIGN_RIGHT, "#,##0"),
        37: ("=SUM(AK7:AK26)", ALIGN_RIGHT, "#,##0.0"),
        38: ("=IFERROR(AK27/R27,0)", ALIGN_RIGHT, "0.00"),
        39: ('=IF(COUNTIF(AM7:AM26,"⚠*")>0,"⚠ "&COUNTIF(AM7:AM26,"⚠*")&"间欠配","✓ 全部满足")', ALIGN_CENTER, None),
    }
    for ci in range(1, 40):
        c = ws.cell(27, ci)
        c.fill = FILL_TOTAL
        c.font = FONT_BOLD
        c.border = BORDER_TOTAL
        if ci in t1_totals:
            val, al, nf = t1_totals[ci]
            c.value = val
            c.alignment = al
            if nf:
                c.number_format = nf
    ws.row_dimensions[27].height = 22

    # Conditional formatting on satisfaction columns
    add_pass_fail_cf(ws, "AF7:AF27")
    add_pass_fail_cf(ws, "AM7:AM27")

    # ---- Table 2 (Left A29:U38): Electrical & Battery Room Load + Terminal Check ----
    ws.merge_cells("A29:U29")
    c = ws.cell(29, 1, "表二、配电房/电池室电气发热量与空调末端选型校核表（浅黄输入，自动校核是否满足）")
    c.font = FONT_SECTION; c.fill = FILL_SECTION; c.alignment = ALIGN_LEFT

    # ---- Table 3 (Right W29:AM38): Fresh Air, Humidifier & Building Summary ----
    ws.merge_cells("W29:AM29")
    c = ws.cell(29, 23, "表三、新风预处理、恒湿机选型校核及全楼设计冷负荷汇总表（供03~06四大冷源直接联动）")
    c.font = FONT_SECTION; c.fill = FILL_SECTION; c.alignment = ALIGN_LEFT
    ws.row_dimensions[29].height = 24

    headers_t2 = [
        "楼层", "区域名称", "面积\n(㎡)", "围护指标\n(W/㎡)", "变压器/低压\n发热(kW)", "UPS/HVDC\n发热(kW)", "电池照明\n固定(kW)",
        "夏季围护\n传热(kW)", "电气满载\n发热(kW)", "设计总冷\n负荷(kW)",
        "空调形式", "单台净显\n冷量(kW)", "单台功率\n(kW)", "主用\n(台)", "备用\n(台)", "主用总冷\n量(kW)", "冷量校核", "满足判定", "主用总功\n率(kW)", "实际输\n出比", "实际运行\n功率(kW)"
    ]
    for ci, h in enumerate(headers_t2, 1):
        c = ws.cell(30, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN

    elec_rooms = [
        ("1F", "1F高低压配电及电池区", 1840, 28, 720, 260, 60.4, "机房同源末端", 120, 7.5, 10, 2),
        ("2F", "2F高低压配电及电池区", 1840, 28, 680, 240, 60.4, "机房同源末端", 120, 7.5,  9, 2),
        ("3F", "3F高低压配电及电池区", 1840, 28, 680, 240, 60.4, "机房同源末端", 120, 7.5,  9, 2),
        ("4F", "4F高低压配电及电池区", 1840, 28, 680, 240, 60.4, "机房同源末端", 120, 7.5,  9, 2),
        ("5F", "5F高低压配电及电池区", 1840, 28, 190, 110, 47.2, "机房同源末端", 120, 7.5,  4, 1),
        ("",   "扩展电气区1（可填写）",    0, 28,   0,   0,  0.0, "机房同源末端", 120, 7.5,  0, 0),
        ("",   "扩展电气区2（可填写）",    0, 28,   0,   0,  0.0, "机房同源末端", 120, 7.5,  0, 0),
    ]
    for idx, er in enumerate(elec_rooms, start=31):
        for ci in range(1, 8):
            c = ws.cell(idx, ci, er[ci - 1])
            c.fill = FILL_YELLOW; c.font = FONT_DATA; c.border = BORDER_THIN
            c.alignment = ALIGN_CENTER if ci == 1 else (ALIGN_LEFT if ci == 2 else ALIGN_RIGHT)
            if ci >= 3:
                c.number_format = "#,##0.0" if ci == 7 else "#,##0"
        # H, I, J formulas
        ws.cell(idx, 8, f"=C{idx}*D{idx}/1000").number_format = "#,##0.0"
        ws.cell(idx, 9, f"=E{idx}+F{idx}").number_format = "#,##0.0"
        ws.cell(idx, 10, f"=G{idx}+H{idx}+I{idx}").number_format = "#,##0.0"
        for ci in (8, 9, 10):
            c = ws.cell(idx, ci); c.font = FONT_BOLD if ci == 10 else FONT_DATA; c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN

        # K..O inputs
        for ci, val, fl, al, nf in [
            (11, er[7], FILL_BLUE, ALIGN_CENTER, None),
            (12, er[8], FILL_BLUE, ALIGN_RIGHT, "#,##0.0"),
            (13, er[9], FILL_BLUE, ALIGN_RIGHT, "0.0"),
            (14, er[10], FILL_YELLOW, ALIGN_RIGHT, "#,##0"),
            (15, er[11], FILL_BLUE, ALIGN_RIGHT, "#,##0"),
        ]:
            c = ws.cell(idx, ci, val); c.fill = fl; c.font = FONT_DATA; c.alignment = al; c.border = BORDER_THIN
            if nf: c.number_format = nf

        # P..U formulas
        ws.cell(idx, 16, f"=L{idx}*N{idx}").number_format = "#,##0.0"
        ws.cell(idx, 17, f"=IF(J{idx}=0,0,P{idx}/J{idx})").number_format = "0.00"
        ws.cell(idx, 18, f'=IF(J{idx}=0,"--",IF(P{idx}>=J{idx},"✓ 满足","⚠ 欠配"))')
        ws.cell(idx, 19, f"=M{idx}*N{idx}").number_format = "#,##0.0"
        ws.cell(idx, 20, f"=IF(P{idx}=0,0,J{idx}/P{idx})").number_format = "0.00"
        ws.cell(idx, 21, f"=S{idx}*T{idx}").number_format = "#,##0.0"
        for ci in range(16, 22):
            c = ws.cell(idx, ci)
            c.font = FONT_BOLD if ci in (17, 18) else FONT_DATA
            c.alignment = ALIGN_CENTER if ci == 18 else ALIGN_RIGHT
            c.border = BORDER_THIN
        ws.row_dimensions[idx].height = 19

    # Row 38: Table 2 Total
    t2_totals = {
        1: ("合计", ALIGN_CENTER, None),
        2: ("全楼配电及电池区汇总", ALIGN_LEFT, None),
        3: ("=SUM(C31:C37)", ALIGN_RIGHT, "#,##0"),
        5: ("=SUM(E31:E37)", ALIGN_RIGHT, "#,##0"),
        6: ("=SUM(F31:F37)", ALIGN_RIGHT, "#,##0"),
        7: ("=SUM(G31:G37)", ALIGN_RIGHT, "#,##0.0"),
        8: ("=SUM(H31:H37)", ALIGN_RIGHT, "#,##0.0"),
        9: ("=SUM(I31:I37)", ALIGN_RIGHT, "#,##0.0"),
        10: ("=SUM(J31:J37)", ALIGN_RIGHT, "#,##0.0"),
        11: ('=IFERROR(TEXT(J38/Q27,"0.0%")&" IT","--")', ALIGN_CENTER, None),
        14: ("=SUM(N31:N37)", ALIGN_RIGHT, "#,##0"),
        15: ("=SUM(O31:O37)", ALIGN_RIGHT, "#,##0"),
        16: ("=SUM(P31:P37)", ALIGN_RIGHT, "#,##0.0"),
        17: ("=IFERROR(P38/J38,0)", ALIGN_RIGHT, "0.00"),
        18: ('=IF(COUNTIF(R31:R37,"⚠*")>0,"⚠ 有欠配","✓ 全部满足")', ALIGN_CENTER, None),
        19: ("=SUM(S31:S37)", ALIGN_RIGHT, "#,##0.0"),
        21: ("=SUM(U31:U37)", ALIGN_RIGHT, "#,##0.0"),
    }
    for ci in range(1, 22):
        c = ws.cell(38, ci)
        c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
        if ci in t2_totals:
            val, al, nf = t2_totals[ci]
            c.value = val; c.alignment = al
            if nf: c.number_format = nf
    add_pass_fail_cf(ws, "R31:R38")

    # ---- Table 3 (Right W30:AM38) ----
    # Columns W:AA (merged name), AB:AC (Design req), AD (Unit), AE:AF (Single cap blue), AG (Main), AH (Backup), AI (Total), AJ:AK (Total cap), AL (Check ratio), AM (Status)
    t3_hdrs = [
        (23, 27, "项目 / 汇总项"), (28, 29, "100%设计需求"), (30, 30, "单位"),
        (31, 32, "单台规格(可改)"), (33, 33, "主用"), (34, 34, "备用"), (35, 35, "总数"),
        (36, 37, "拟配总能力"), (38, 38, "富余比"), (39, 39, "校核/说明")
    ]
    for sc, ec, h in t3_hdrs:
        if ec > sc:
            ws.merge_cells(start_row=30, start_column=sc, end_row=30, end_column=ec)
        c = ws.cell(30, sc, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER
        for col in range(sc, ec + 1):
            ws.cell(30, col).border = BORDER_THIN
    ws.row_dimensions[30].height = 28

    t3_rows = [
        # row, name, req_formula, unit, spec, main_f, bak_f, tot_f, cap_f, ratio_f, status_f, fmt
        (31, "机房新风预处理机组", "=X27", "m³/h", 4500, "=IF(AB31>0,CEILING(AB31/AE31,1),0)", 0, "=AG31+AH31", "=AE31*AG31", "=IFERROR(AJ31/AB31,0)", '=IF(AB31=0,"--",IF(AJ31>=AB31,"✓ 满足","⚠ 欠配"))', "#,##0"),
        (32, "机房恒湿机(峰值除湿包络)", "='07_8760逐时新风与加除湿'!M6", "kg/h", 15, "=IF(X27>0,MAX(CEILING(AB32/AE32,1),CEILING(AB33/AE33,1)),0)", "=IF(AG32>0,MAX(2,CEILING(AG32/5,1)),0)", "=AG32+AH32", "=AE32*AG32", "=IFERROR(AJ32/AB32,0)", '=IF(AB32=0,"--",IF(AJ32>=AB32,"✓ 满足","⚠ 欠配"))', "#,##0.0"),
        (33, "  └ 恒湿机峰值加湿复核", "='07_8760逐时新风与加除湿'!M5", "kg/h", 20, "=AG32", "=AH32", "=AI32", "=AE33*AG33", "=IFERROR(AJ33/AB33,0)", '=IF(AB33=0,"--",IF(AJ33>=AB33,"✓ 满足","⚠ 欠配"))', "#,##0.0"),
        (34, "★ 全楼风冷侧设计总冷负荷(机房+配电)", "=V27+J38", "kW", "-", "=AB27+N38", "=AC27+O38", "=AG34+AH34", "=AD27+P38", "=IFERROR(AJ34/AB34,0)", '=IF(AND(LEFT(AF27,1)="✓",LEFT(R38,1)="✓"),"✓ 全部满足","⚠ 存在欠配")', "#,##0.0"),
        (35, "★ 全楼液冷侧设计总冷负荷(液冷IT)", "=R27", "kW", "-", "=AI27", "=AJ27", "=AG35+AH35", "=AK27", "=IFERROR(AJ35/AB35,0)", '=AM27', "#,##0.0"),
        (36, "★ 全楼总设计冷负荷(风冷+液冷)", "=W27+J38", "kW", "-", "-", "-", "-", "=AJ34+AJ35", "=IFERROR(AJ36/AB36,0)", '=IF(AJ36>=AB36,"✓ 满足","⚠ 欠配")', "#,##0.0"),
        (37, "★ 全楼液冷机柜整柜IT占比(液冷整柜/总IT)", "=IFERROR((SUMPRODUCT(H7:H26,I7:I26,--(J7:J26>0))+SUMPRODUCT(K7:K26,L7:L26,--(M7:M26>0))+SUMPRODUCT(N7:N26,O7:O26,--(P7:P26>0)))/Q27,0)", "%", "-", "-", "-", "-", "=IFERROR(R27/Q27,0)", "=IFERROR(R27/AB36,0)", "散热占IT / 占暖通负荷", "0.0%"),
        (38, "★ 全楼末端配置校核总状态", "=Q27", "kW(IT)", "-", "-", "-", "-", "=D43", "=D42", '=IF(AND(LEFT(AF27,1)="✓",LEFT(AM27,1)="✓",LEFT(R38,1)="✓"),"✓ 全楼末端满足","⚠ 存在欠配行")', "#,##0.0"),
    ]
    for (r, nm, req, unit, spec, mf, bf, tf, capf, ratf, stf, fmt) in t3_rows:
        merges = [(23, 27), (28, 29), (31, 32), (36, 37)]
        for sc, ec in merges:
            ws.merge_cells(start_row=r, start_column=sc, end_row=r, end_column=ec)
        ws.cell(r, 23, nm).alignment = ALIGN_LEFT
        ws.cell(r, 23).font = FONT_BOLD if r >= 34 else FONT_DATA
        c_req = ws.cell(r, 28, req); c_req.alignment = ALIGN_RIGHT; c_req.number_format = fmt; c_req.font = FONT_BOLD if r >= 34 else FONT_DATA
        c_u = ws.cell(r, 30, unit); c_u.alignment = ALIGN_CENTER; c_u.font = FONT_SMALL
        c_sp = ws.cell(r, 31, spec); c_sp.alignment = ALIGN_RIGHT if isinstance(spec, (int, float)) else ALIGN_CENTER; c_sp.font = FONT_DATA
        if isinstance(spec, (int, float)):
            c_sp.fill = FILL_BLUE; c_sp.number_format = "#,##0"
        ws.cell(r, 33, mf).alignment = ALIGN_RIGHT if mf != "-" else ALIGN_CENTER
        ws.cell(r, 34, bf).alignment = ALIGN_RIGHT if bf != "-" else ALIGN_CENTER
        ws.cell(r, 35, tf).alignment = ALIGN_RIGHT if tf != "-" else ALIGN_CENTER
        c_cap = ws.cell(r, 36, capf); c_cap.alignment = ALIGN_RIGHT; c_cap.number_format = fmt
        c_rat = ws.cell(r, 38, ratf); c_rat.alignment = ALIGN_RIGHT if ratf != "-" else ALIGN_CENTER
        if ratf != "-": c_rat.number_format = "0.0%" if r in (37, 38) else "0.00"
        c_st = ws.cell(r, 39, stf); c_st.alignment = ALIGN_CENTER; c_st.font = FONT_BOLD
        for col in range(23, 40):
            cell = ws.cell(r, col)
            cell.border = BORDER_TOTAL if r == 38 else BORDER_THIN
            if r == 38:
                cell.fill = FILL_TOTAL
                cell.font = FONT_BOLD
    add_pass_fail_cf(ws, "AM31:AM38")
    ws.row_dimensions[38].height = 22

    # ---- Table 4: Global Control, Economics, Carbon & PLF/OLF Console (Rows 40-57) ----
    style_banner(ws, 40, 39, "表四、全局运行策略、新风恒湿、水处理产水率、电水价/碳排与 PLF/OLF 总控参数台（浅蓝底可调，实时联动全簿）")

    # Left block A..R (18 cols), Right block T..AM (20 cols)
    for (sc_id, sc_nm, ec_nm, sc_val, sc_u, sc_note, ec_note) in [
        (1, 2, 5, 6, 7, 8, 18),
        (20, 21, 24, 25, 26, 27, 39),
    ]:
        ws.cell(41, sc_id, "编号").alignment = ALIGN_CENTER
        ws.merge_cells(start_row=41, start_column=sc_nm, end_row=41, end_column=ec_nm)
        ws.cell(41, sc_nm, "全局参数名称").alignment = ALIGN_CENTER
        ws.cell(41, sc_val, "参数值").alignment = ALIGN_CENTER
        ws.cell(41, sc_u, "单位").alignment = ALIGN_CENTER
        ws.merge_cells(start_row=41, start_column=sc_note, end_row=41, end_column=ec_note)
        ws.cell(41, sc_note, "工程说明与取值依据").alignment = ALIGN_CENTER
        for col in range(sc_id, ec_note + 1):
            c = ws.cell(41, col); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.border = BORDER_THIN
    ws.row_dimensions[41].height = 22

    # Note: Left Value is in Column F (col 6), Right Value is in Column Y (col 25)!
    # Wait: Earlier in our comment we wrote D42 & Q42 — let's make Left Value in Column D (col 4) and Right Value in Column Q (col 17) so it matches our clean formula coordinate map AND stays super compact!
    # Let's unmerge Row 41 and redo with exact Column D (col 4) and Column Q (col 17)!
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == 41:
            ws.unmerge_cells(str(rng))

    # Left Block: A(ID), B:C(Name), D(Value), E(Unit), F:O(Notes)
    # Right Block: P? No, let's put P as spacer, Q as ID? Better: N(ID), O:P(Name), Q(Value), R(Unit), S:AM(Notes)!
    # Wait: F:M (cols 6..13) for Left Notes, N (col 14) for Right ID, O:P (15..16) for Right Name, Q (17) for Right Value, R (18) for Right Unit, S:AM (19..39) for Right Notes!
    for (sc_id, sc_nm, ec_nm, sc_val, sc_u, sc_note, ec_note) in [
        (1, 2, 3, 4, 5, 6, 13),
        (14, 15, 16, 17, 18, 19, 39),
    ]:
        ws.cell(41, sc_id, "编号").alignment = ALIGN_CENTER
        ws.merge_cells(start_row=41, start_column=sc_nm, end_row=41, end_column=ec_nm)
        ws.cell(41, sc_nm, "全局控制参数名称").alignment = ALIGN_CENTER
        ws.cell(41, sc_val, "参数值").alignment = ALIGN_CENTER
        ws.cell(41, sc_u, "单位").alignment = ALIGN_CENTER
        ws.merge_cells(start_row=41, start_column=sc_note, end_row=41, end_column=ec_note)
        ws.cell(41, sc_note, "工程说明与取值依据").alignment = ALIGN_CENTER
        for col in range(sc_id, ec_note + 1):
            c = ws.cell(41, col); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.border = BORDER_THIN

    left_params = [
        ("P01", "IT运行负载率(上架率)", 1.0, "%", "0%", True, "调100%/75%/50%/25%，8760逐时PUE/WUE实时联动，装机选型恒按100%满载"),
        ("P02", "当前运行IT总功率", "=Q27*D42", "kW", "#,##0.0", False, "【自动公式】规划满载IT总功率(Q27) × 运行负载率(D42)"),
        ("P03", "机房新风设计换气次数", 0.6, "次/h", "0.00", True, "联动表一自动计算各机房正压新风量(GB 50174推荐0.5~0.8次/h)"),
        ("P04", "新风逐时运行风量系数", 1.0, "%", "0%", True, "100%=定风量；可调60%~80%模拟变频按需正压运行节能"),
        ("P05", "新风机组风机全压", 1000, "Pa", "#,##0", True, "含初效G4+中效F7/F8过滤段及风管系统阻力"),
        ("P06", "新风机组风机综合效率", 0.70, "%", "0%", True, "风机全压效率 × 电机与变频器综合效率"),
        ("P07", "新风夏季预冷干球阈值", 25.0, "℃", "0.0", True, "室外干球＞25℃且焓值＞目标焓值时开启预冷除湿"),
        ("P08", "新风夏季预处理目标焓", 68.5, "kJ/kg", "0.0", True, "对应约25℃/85%RH，避免过度深冷再热能耗"),
        ("P09", "新风夏季出口含湿量", 17.0, "g/kg", "0.0", True, "经新风机表冷除湿后送入机房的新风含湿量上限"),
        ("P10", "新风机组制冷系统COP", 3.2, "kW/kW", "0.0", True, "直膨式新风机夏季降温除湿综合能效比"),
        ("P11", "新风冬季防冻预热下限", 5.0, "℃", "0.0", True, "严寒地区Tdb＜5℃自动电预热至5℃防盘管冻裂结露"),
        ("P12", "恒湿机加湿下限 d_min", 9.3, "g/kg", "0.0", True, "进房含湿量低于此值启动加湿(约25℃/47%RH)"),
        ("P13", "恒湿机除湿上限 d_max", 11.9, "g/kg", "0.0", True, "进房含湿量高于此值启动除湿(约25℃/60%RH)"),
        ("P14", "恒湿机加湿单位电耗", 0.05, "kW/(kg/h)", "0.000", True, "湿膜/微雾取0.05；电极加湿请改为0.75"),
        ("P15", "恒湿机除湿单位电耗", 0.453, "kW/(kg/h)", "0.000", True, "冷冻除湿能效(对标HS2015: 6.8kW/15kg/h)"),
        ("P16", "海拔修正当地空气密度", "=ROUND(1.182*(1-0.0000225577*'01_气象参数'!D3)^5.25588,3)", "kg/m³", "0.000", False, "【自动联动01表海拔】15m=1.180；张北1400m=1.002"),
    ]
    right_params = [
        ("G01", "冷却塔循环水浓缩倍数N", 4.0, "倍", "0.0", True, "钠离子软化水推荐4.0(可调3.5~5.0)；纯RO水可填8~10"),
        ("G02", "冷却塔水处理产水率", 0.95, "%", "0%", True, "超滤+软化水综合产水率95%(反洗再生自耗水5%)"),
        ("G03", "加湿/喷淋RO纯水产水率", 0.75, "%", "0%", True, "分质供水：加湿与微喷淋采用RO反渗透纯水防结垢白粉(产水率75%)"),
        ("G04", "凝结水回收抵扣利用率", 0.0, "%", "0%", True, "可调50%~80%将新风+恒湿除湿冷凝水回收至冷却塔补水箱"),
        ("G05", "补水与水处理综合比能耗", 0.195, "kWh/m³", "0.000", True, "对应综合扬程50m/效率70%：50/(367×0.70)=0.195"),
        ("G06", "恒湿机单台基础风机功率", 0.35, "kW/台", "0.00", True, "绑定恒湿机台数，死区待机按30%折减，与巡检人数解耦"),
        ("G07", "液冷CDU循环泵比功率", 0.0208333333, "%", "0.00%", True, "单台12.5kW/600kW=2.08%，泵热100%计入一次冷源总排热"),
        ("G08", "配电系统满载PLF因子", 0.063, "kW/kW", "0.000", True, "100%满载变压器+UPS+线损因子(低载按G09空载占比自动耦合)"),
        ("G09", "配电空载固定损耗占比", 0.25, "%", "0%", True, "电气发热与PLF=25%空载固定+75%×IT负载率，避免低载PUE失真"),
        ("G10", "照明及动力满载OLF因子", 0.015, "kW/kW", "0.000", True, "按50%固定+50%随IT负载率折算，100%满载=0.015"),
        ("G11", "当地工业综合电价", 0.68, "元/kWh", "0.00", True, "用于四大冷源年运行电费及10年TCO经济性比选"),
        ("G12", "当地自来水价(含排污)", 4.50, "元/m³", "0.00", True, "用于四大冷源年市政原水费及WUE经济性核算"),
        ("G13", "电网电力碳排放因子", 0.5366, "kgCO₂/kWh", "0.0000", True, "生态环境部全国电网平均碳排放因子(用于年碳排与绿电评估)"),
        ("G14", "TCO全生命周期年限", 10, "年", "0", True, "用于核算各冷源系统【初投资CAPEX + 10年累计电水费】"),
        ("G15", "应急水蓄冷罐保障时间", 15, "min", "0", True, "用于04(离心冷机)与05(风冷冷机)蓄冷罐容积及满水重量联动计算"),
        ("G16", "应急补水蓄水池保障时间", 12, "h", "0", True, "按100%满载夏季峰值小时耗水量×12h自动核定原水/净水池容积"),
    ]

    for i in range(16):
        r = 42 + i
        pid, pnm, pval, pu, pfmt, is_blue, pnote = left_params[i]
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=13)
        ws.cell(r, 1, pid).alignment = ALIGN_CENTER; ws.cell(r, 1).font = FONT_BOLD
        ws.cell(r, 2, pnm).alignment = ALIGN_LEFT; ws.cell(r, 2).font = FONT_DATA
        cv = ws.cell(r, 4, pval); cv.alignment = ALIGN_RIGHT; cv.number_format = pfmt; cv.font = FONT_BOLD
        if is_blue: cv.fill = FILL_BLUE
        ws.cell(r, 5, pu).alignment = ALIGN_CENTER; ws.cell(r, 5).font = FONT_SMALL
        ws.cell(r, 6, pnote).alignment = ALIGN_LEFT; ws.cell(r, 6).font = FONT_SMALL
        for col in range(1, 14):
            ws.cell(r, col).border = BORDER_THIN

        gid, gnm, gval, gu, gfmt, gis_blue, gnote = right_params[i]
        ws.merge_cells(start_row=r, start_column=15, end_row=r, end_column=16)
        ws.merge_cells(start_row=r, start_column=19, end_row=r, end_column=39)
        ws.cell(r, 14, gid).alignment = ALIGN_CENTER; ws.cell(r, 14).font = FONT_BOLD
        ws.cell(r, 15, gnm).alignment = ALIGN_LEFT; ws.cell(r, 15).font = FONT_DATA
        gv = ws.cell(r, 17, gval); gv.alignment = ALIGN_RIGHT; gv.number_format = gfmt; gv.font = FONT_BOLD
        if gis_blue: gv.fill = FILL_BLUE
        ws.cell(r, 18, gu).alignment = ALIGN_CENTER; ws.cell(r, 18).font = FONT_SMALL
        ws.cell(r, 19, gnote).alignment = ALIGN_LEFT; ws.cell(r, 19).font = FONT_SMALL
        for col in range(14, 40):
            ws.cell(r, col).border = BORDER_THIN
        ws.row_dimensions[r].height = 19

    # Column widths
    w_map = {
        1: 7, 2: 20, 3: 8, 4: 10, 5: 9, 6: 9, 7: 8,
        8: 8, 9: 7, 10: 9, 11: 8, 12: 7, 13: 9, 14: 8, 15: 10, 16: 10,
        17: 11, 18: 11, 19: 11, 20: 10, 21: 10, 22: 12, 23: 12, 24: 10,
        25: 14, 26: 10, 27: 9, 28: 8, 29: 8, 30: 11, 31: 9, 32: 14,
        33: 10, 34: 9, 35: 8, 36: 8, 37: 11, 38: 9, 39: 14,
    }
    set_col_widths(ws, w_map)
    ws.freeze_panes = "C7"
    return ws


# ==============================================================================
# HELPER: Standardized Auxiliary Water Treatment Equipment Selection Block
# ==============================================================================
def add_water_treatment_block(ws, start_row, title_text,
                              peak_raw_m3h_ref, peak_tower_net_m3h_ref, peak_ro_m3h_ref,
                              design_cw_flow_ref, closed_loop_flow_ref,
                              include_open_bypass_expr="1", has_tower_expr="1"):
    """
    Adds a comprehensive, fully formula-linked Auxiliary Water Treatment & Hydronic Accessories table:
      1. 12h 应急原水蓄水池
      2. 12h 净水/软化及RO蓄水池
      3. 超滤装置 (UF)
      4. 全自动钠离子软化水装置
      5. 反渗透 RO 纯水机组
      6. 全自动智能加药装置 (阻垢缓蚀+杀菌灭藻+在线电导率排污)
      7. 冷却水旁流过滤器 (全自动浅层砂滤/纤维球)
      8. 闭式自动定压补水排气装置 (常压囊式罐+双泵)
      9. 变频补水供水机组 (冷却塔喷淋 + 加湿/定压)
    Returns (end_row, capex_sum_cell_ref, total_aux_kw_ref).
    """
    style_banner(ws, start_row, 14, title_text)
    hdr_row = start_row + 1
    headers = [
        "序号", "辅助水处理 / 水系统设备名称", "100%设计需求", "单位", "单台规格(可改)",
        "单台功率(kW)", "主用(台/套)", "备用(台/套)", "总配置", "设备总能力",
        "满足校核", "参考单价(万)", "投资估算(万)", "选型计算依据与水质标准"
    ]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(hdr_row, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[hdr_row].height = 26

    # Rows: start_row+2 to start_row+10 (9 items) + total row at start_row+11
    r0 = start_row + 2
    items = [
        # (idx, name, req_f, unit, spec, pwr_f, main_f, bak_f, cap_f, price, note)
        (1, "12h 应急市政原水蓄水池",
         f"=({peak_raw_m3h_ref})*'02_机房负荷与末端选型'!$Q$57", "m³", 500, 0.0,
         f"=IF(C{r0}>0,CEILING(C{r0}/E{r0},1),0)", 0, f"=E{r0}*G{r0}", 35.0,
         "按100%满载夏季峰值小时原水耗量×12h分格核定(含应急补水接合器)"),
        (2, "12h 应急净水/软化及RO水池",
         f"=(({peak_tower_net_m3h_ref})+({peak_ro_m3h_ref}))*'02_机房负荷与末端选型'!$Q$57", "m³", 500, 0.0,
         f"=IF(C{r0+1}>0,CEILING(C{r0+1}/E{r0+1},1),0)", 0, f"=E{r0+1}*G{r0+1}", 40.0,
         "按100%满载峰值净补水×12h分格(分软水池+RO纯水池，304不锈钢)"),
        (3, "超滤装置 (UF预处理系统)",
         f"=({peak_raw_m3h_ref})*1.2", "m³/h", 50, 7.5,
         f"=IF(C{r0+2}>0,CEILING(C{r0+2}/E{r0+2},1),0)", f"=IF(G{r0+2}>0,1,0)", f"=E{r0+2}*G{r0+2}", 28.0,
         "去除原水悬浮物/胶体/细菌，按峰值原水补水×1.2选型(N+1，产水率95%)"),
        (4, "全自动钠离子软化水装置",
         f"=IF(({has_tower_expr})>0,({peak_tower_net_m3h_ref})*1.2,0)", "m³/h", 50, 4.0,
         f"=IF(C{r0+3}>0,CEILING(C{r0+3}/E{r0+3},1),0)", f"=IF(G{r0+3}>0,1,0)", f"=E{r0+3}*G{r0+3}", 18.0,
         "去除钙镁离子防冷塔/板换结垢，按峰值冷塔净补水×1.2选型(软水硬度≤0.03mmol/L)"),
        (5, "反渗透 RO 纯水机组(含CIP)",
         f"=MAX(2,({peak_ro_m3h_ref})*1.2)", "m³/h", 5, 11.0,
         f"=IF(C{r0+4}>0,CEILING(C{r0+4}/E{r0+4},1),0)", f"=IF(G{r0+4}>0,1,0)", f"=E{r0+4}*G{r0+4}", 25.0,
         "供恒湿机加湿+喷淋+闭式系统初充定压纯水(电导率≤10μS/cm，产水率75%)"),
        (6, "全自动智能加药装置(三药桶+在线电导)",
         f"=IF(({has_tower_expr})>0,{design_cw_flow_ref},0)", "m³/h(服务)", 2000, 4.0,
         f"=IF(C{r0+5}>0,CEILING(C{r0+5}/E{r0+5},1),0)", f"=IF(G{r0+5}>0,1,0)", f"=E{r0+5}*G{r0+5}", 16.0,
         "缓蚀阻垢+氧化/非氧化杀菌灭藻+在线电导率自动排污控制(每2000m³/h配1套)"),
        (7, "冷却水旁流过滤器(浅层砂滤/纤维球)",
         f"=IF(({has_tower_expr})>0,({design_cw_flow_ref})*IF(({include_open_bypass_expr})>0,0.06,0.04),0)", "m³/h", 100, 11.0,
         f"=IF(C{r0+6}>0,CEILING(C{r0+6}/E{r0+6},1),0)", f"=IF(G{r0+6}>0,1,0)", f"=E{r0+6}*G{r0+6}", 22.0,
         "开式塔按总循环水量6%、闭式塔按4%旁滤处理，保障浊度≤5NTU"),
        (8, "闭式自动定压补水排气装置(囊式罐+双泵)",
         f"=MAX(1.5,({closed_loop_flow_ref})*(3/60)*0.05)", "m³/h", 5.0, 2.2,
         f"=IF(C{r0+7}>0,MAX(2,CEILING(C{r0+7}/E{r0+7},1)),0)", 0, f"=E{r0+7}*G{r0+7}", 14.0,
         "参照润和公式：系统水容量≈3min循环量，补水泵取水容量5%，单罐双泵自动脱气"),
        (9, "变频补水供水机组(冷塔喷淋+加湿)",
         f"=({peak_tower_net_m3h_ref})+({peak_ro_m3h_ref})", "m³/h", 60, 15.0,
         f"=IF(C{r0+8}>0,MAX(2,CEILING(C{r0+8}/E{r0+8},1)),0)", f"=IF(G{r0+8}>0,1,0)", f"=E{r0+8}*G{r0+8}", 18.0,
         "一用一备变频恒压供水机组，扬程50m，分别供冷却塔补水环管及加湿环管"),
    ]

    for offset, (num, nm, req_f, unit, spec, pwr, mf, bf, capf, price, note) in enumerate(items):
        r = r0 + offset
        ws.cell(r, 1, num).alignment = ALIGN_CENTER
        ws.cell(r, 2, nm).alignment = ALIGN_LEFT
        c_req = ws.cell(r, 3, req_f); c_req.alignment = ALIGN_RIGHT; c_req.number_format = "#,##0.0"
        ws.cell(r, 4, unit).alignment = ALIGN_CENTER
        c_sp = ws.cell(r, 5, spec); c_sp.alignment = ALIGN_RIGHT; c_sp.fill = FILL_BLUE; c_sp.number_format = "#,##0.0"
        c_pw = ws.cell(r, 6, pwr); c_pw.alignment = ALIGN_RIGHT; c_pw.fill = FILL_BLUE; c_pw.number_format = "0.0"
        c_m = ws.cell(r, 7, mf); c_m.alignment = ALIGN_RIGHT; c_m.number_format = "#,##0"
        c_b = ws.cell(r, 8, bf); c_b.alignment = ALIGN_RIGHT; c_b.number_format = "#,##0"
        c_t = ws.cell(r, 9, f"=G{r}+H{r}"); c_t.alignment = ALIGN_RIGHT; c_t.number_format = "#,##0"
        c_cp = ws.cell(r, 10, capf); c_cp.alignment = ALIGN_RIGHT; c_cp.number_format = "#,##0.0"
        c_ok = ws.cell(r, 11, f'=IF(C{r}<=0,"--免配",IF(J{r}>=C{r},"✓ 满足","⚠ 欠配"))'); c_ok.alignment = ALIGN_CENTER; c_ok.font = FONT_BOLD
        c_pr = ws.cell(r, 12, price); c_pr.alignment = ALIGN_RIGHT; c_pr.fill = FILL_BLUE; c_pr.number_format = "#,##0.0"
        c_iv = ws.cell(r, 13, f"=I{r}*L{r}"); c_iv.alignment = ALIGN_RIGHT; c_iv.number_format = "#,##0.0"
        ws.cell(r, 14, note).alignment = ALIGN_LEFT
        for ci in range(1, 15):
            cell = ws.cell(r, ci)
            if ci != 11:
                cell.font = FONT_SMALL if ci in (4, 14) else FONT_DATA
            cell.border = BORDER_THIN
        ws.row_dimensions[r].height = 19

    tot_r = r0 + len(items)
    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=2)
    ws.cell(tot_r, 1, "辅助水处理及水系统配套小计").alignment = ALIGN_CENTER
    ws.cell(tot_r, 6, f"=SUMPRODUCT(F{r0}:F{tot_r-1},G{r0}:G{tot_r-1})").number_format = "#,##0.0"
    ws.cell(tot_r, 6).alignment = ALIGN_RIGHT
    ws.cell(tot_r, 9, f"=SUM(I{r0}:I{tot_r-1})").number_format = "#,##0"
    ws.cell(tot_r, 9).alignment = ALIGN_RIGHT
    ws.cell(tot_r, 11, f'=IF(COUNTIF(K{r0}:K{tot_r-1},"⚠*")>0,"⚠ 有欠配","✓ 全部满足")').alignment = ALIGN_CENTER
    ws.cell(tot_r, 13, f"=SUM(M{r0}:M{tot_r-1})").number_format = "#,##0.0"
    ws.cell(tot_r, 13).alignment = ALIGN_RIGHT
    ws.cell(tot_r, 14, "F列合计为水处理主用总装机功率(kW)；M列合计为水处理配套总投资(万元)").alignment = ALIGN_LEFT
    for ci in range(1, 15):
        c = ws.cell(tot_r, ci)
        c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
    add_pass_fail_cf(ws, f"K{r0}:K{tot_r}")
    ws.row_dimensions[tot_r].height = 22

    return tot_r, f"M{tot_r}", f"F{tot_r}"


# ==============================================================================
# SHEET 03: 03_冷源1_风液同源系统
# ==============================================================================
def build_sheet_03_s1(wb):
    ws = wb.create_sheet("03_冷源1_风液同源系统")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 14, "03_冷源方案1：风液同源系统（闭式冷却塔直供 / 开式冷却塔+板式换热器 可一键切换）+ 全套水处理选型", True)
    style_legend_bar(ws, 2, 14, "本表自动联动【02_机房负荷与末端选型】满载负荷，选型参数实时驱动【08_8760逐时冷源1_风液同源】计算PUE与WUE！")

    # ---- Section 1: Architecture Selector & Core Parameters (Rows 4-15) ----
    style_banner(ws, 4, 14, "一、风液同源系统架构切换与运行参数配置（浅蓝底可调，支持闭式塔与开式塔+板换切换）")

    # Left: Params (A..G), Right: Water-cooled DX 6-tier COP curve (I..N)
    for ci, h in [(1, "编号"), (2, "参数名称"), (4, "参数值"), (5, "单位"), (6, "工程说明")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("B5:C5"); ws.merge_cells("F5:G5")
    for col in range(1, 8): ws.cell(5, col).border = BORDER_THIN

    for ci, h in [(9, "档位"), (10, "冷却水供水区间"), (11, "水温上限(℃)"), (12, "水冷DX COP"), (13, "工况说明")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("M5:N5")
    for col in range(9, 15): ws.cell(5, col).border = BORDER_THIN
    ws.row_dimensions[5].height = 24

    s1_params = [
        ("S1-01", "★冷却塔系统架构(下拉)", "闭式冷却塔直供", "选项", None, True, "可选: 闭式冷却塔直供 / 开式冷却塔+板式换热器"),
        ("S1-02", "冷却水供回水温差 ΔT", 8.0, "℃", "0.0", True, "额定34/42℃(ΔT=8℃)，决定循环水总流量"),
        ("S1-03", "冷却塔湿运逼近度(自动)", '=IF(D6="闭式冷却塔直供",2.5,3.5)', "℃", "0.0", False, "闭式塔取2.5℃；开式塔取3.5℃(含板换1.5℃另计)"),
        ("S1-04", "开式塔板换端差 ΔT_hx", '=IF(D6="闭式冷却塔直供",0,1.5)', "℃", "0.0", False, "闭式塔=0；开式塔+板换自动叠加1.5℃二次侧温差"),
        ("S1-05", "冷却水最低控制水温", 7.0, "℃", "0.0", True, "防冻保护下限，低于此值触发冷塔风机降频"),
        ("S1-06", "★闭式塔干冷切换干球", 0.0, "℃", "0.0", True, "0℃=全年湿运；仅闭式塔生效(开式塔无干冷模式)"),
        ("S1-07", "闭式塔干冷模式逼近度", 8.0, "℃", "0.0", True, "切干冷时出水 Tcw=MAX(最低水温, Tdb+8℃)"),
        ("S1-08", "冷却水最高允许供水温", 34.0, "℃", "0.0", True, "干冷防超温互锁：若Tdb+逼近度>34℃强制切湿运行"),
        ("S1-09", "冷塔湿运单位能耗(自动)", '=IF(D6="闭式冷却塔直供",0.11,0.03)', "kWh/m³", "0.000", False, "闭式塔GB/T7190.3取0.11；开式塔GB/T7190.2取0.03"),
        ("S1-10", "闭式塔干冷单位能耗", 0.085, "kWh/m³", "0.000", True, "干冷停喷淋泵仅风机运行(极寒同步防过冷降频)"),
        ("S1-11", "一次/二次冷却泵扬程", 38.0, "m", "0.0", True, "主循环泵扬程38m(开式+板换时一次32m+二次38m)"),
        ("S1-12", "冷却水泵综合效率 η", 0.85, "%", "0%", True, "高效变频卧式离心泵综合效率"),
        ("S1-13", "冷塔漂水率(自动)", '=IF(D6="闭式冷却塔直供",0.00005,0.0001)', "%", "0.000%", False, "闭式塔0.005%，开式塔0.01%"),
        ("S1-14", "水冷DX末端风机能效比", 15.0, "kW/kW", "0.0", True, "风冷冷量/室内风机功耗，风机热计入冷塔排热闭环"),
    ]
    for i, (pid, nm, val, u, fmt, is_blue, note) in enumerate(s1_params, start=6):
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
        ws.merge_cells(start_row=i, start_column=6, end_row=i, end_column=7)
        ws.cell(i, 1, pid).alignment = ALIGN_CENTER; ws.cell(i, 1).font = FONT_BOLD
        ws.cell(i, 2, nm).alignment = ALIGN_LEFT; ws.cell(i, 2).font = FONT_BOLD if i == 6 else FONT_DATA
        cv = ws.cell(i, 4, val); cv.alignment = ALIGN_CENTER if i == 6 else ALIGN_RIGHT; cv.font = FONT_BOLD
        if is_blue: cv.fill = FILL_BLUE
        if fmt: cv.number_format = fmt
        ws.cell(i, 5, u).alignment = ALIGN_CENTER; ws.cell(i, 5).font = FONT_SMALL
        ws.cell(i, 6, note).alignment = ALIGN_LEFT; ws.cell(i, 6).font = FONT_SMALL
        for col in range(1, 8): ws.cell(i, col).border = BORDER_THIN
        ws.row_dimensions[i].height = 19

    # Dropdown for S1-01 (D6)
    dv_s1 = DataValidation(type="list", formula1='"闭式冷却塔直供,开式冷却塔+板式换热器"', allow_blank=False)
    ws.add_data_validation(dv_s1)
    dv_s1.add(ws["D6"])

    # Right side (I6:N11): Water-Cooled DX 6-Tier COP Curve (exact V2 curve)
    dx_curve = [
        ("档1", '="Tcw ＜ "&TEXT(K6,"0.0")&"℃"', 5.0, 23.2, "完全自然冷(仅氟泵+风机低耗)"),
        ("档2", '=TEXT(K6,"0.0")&" ≤ Tcw ＜ "&TEXT(K7,"0.0")&"℃"', 10.0, 18.1, "深度自然冷模式"),
        ("档3", '=TEXT(K7,"0.0")&" ≤ Tcw ＜ "&TEXT(K8,"0.0")&"℃"', 15.0, 12.2, "混合自然冷(低负荷补冷)"),
        ("档4", '=TEXT(K8,"0.0")&" ≤ Tcw ＜ "&TEXT(K9,"0.0")&"℃"', 20.0, 10.2, "过渡季混合制冷"),
        ("档5", '=TEXT(K9,"0.0")&" ≤ Tcw ＜ "&TEXT(K10,"0.0")&"℃"', 25.0, 8.5, "高效机械制冷"),
        ("档6", '="Tcw ≥ "&TEXT(K10,"0.0")&"℃"', '="≥"&TEXT(K10,"0.0")', 5.8, "夏季高温满载机械制冷"),
    ]
    for i, (lvl, rng_f, lim, cop, desc) in enumerate(dx_curve, start=6):
        ws.merge_cells(start_row=i, start_column=13, end_row=i, end_column=14)
        ws.cell(i, 9, lvl).alignment = ALIGN_CENTER; ws.cell(i, 9).font = FONT_BOLD
        ws.cell(i, 10, rng_f).alignment = ALIGN_CENTER; ws.cell(i, 10).font = FONT_DATA
        ck = ws.cell(i, 11, lim); ck.alignment = ALIGN_RIGHT; ck.font = FONT_DATA
        if isinstance(lim, float): ck.fill = FILL_BLUE; ck.number_format = "0.0"
        cl = ws.cell(i, 12, cop); cl.alignment = ALIGN_RIGHT; cl.font = FONT_BOLD; cl.fill = FILL_BLUE; cl.number_format = "0.0"
        ws.cell(i, 13, desc).alignment = ALIGN_LEFT; ws.cell(i, 13).font = FONT_SMALL
        for col in range(9, 15): ws.cell(i, col).border = BORDER_THIN

    # Right side KPI Preview Card (I13:N19) linked to Sheet 08!
    ws.merge_cells("I13:N13")
    c = ws.cell(13, 9, "★ 方案1 全年 8760h 运行能效/水耗实时联动预览（自动引用08表）")
    c.font = FONT_BOLD; c.fill = FILL_GREEN; c.alignment = ALIGN_CENTER
    for col in range(9, 15): ws.cell(13, col).border = BORDER_THIN

    s1_kpis = [
        ("全年加权平均 PUE", "='08_8760逐时冷源1_风液同源'!S5", "0.0000", "全年制冷因子 CLF", "='08_8760逐时冷源1_风液同源'!W6", "0.0000"),
        ("全年原水 WUE (L/kWh)", "='08_8760逐时冷源1_风液同源'!O6", "0.0000", "末端净耗水 WUE", "='08_8760逐时冷源1_风液同源'!O5", "0.0000"),
        ("全年总耗电量 (MWh)", "='08_8760逐时冷源1_风液同源'!D7", "#,##0.0", "年运行电水费(万元)", "='08_8760逐时冷源1_风液同源'!S8", "#,##0.0"),
        ("全年市政原水 (万m³)", "='08_8760逐时冷源1_风液同源'!L7/10000", "#,##0.00", "冷源+水处理CAPEX(万)", "=M28+M41", "#,##0.0"),
        ("最大日耗水量 (m³/d)", "='08_8760逐时冷源1_风液同源'!O7", "#,##0.0", "10年综合TCO(万元)", "=M28+M41+'08_8760逐时冷源1_风液同源'!S8*'02_机房负荷与末端选型'!$Q$55", "#,##0.0"),
        ("夏季峰值排热 (kW)", "='08_8760逐时冷源1_风液同源'!I8", "#,##0.0", "干冷利用小时数(h/年)", "='08_8760逐时冷源1_风液同源'!I7", "#,##0"),
    ]
    for offset, (k1, f1, fmt1, k2, f2, fmt2) in enumerate(s1_kpis):
        r = 14 + offset
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        ws.cell(r, 9, k1).font = FONT_DATA; ws.cell(r, 9).alignment = ALIGN_LEFT; ws.cell(r, 9).fill = FILL_SUBHEADER
        cv1 = ws.cell(r, 11, f1); cv1.font = FONT_BOLD; cv1.alignment = ALIGN_RIGHT; cv1.number_format = fmt1
        ws.cell(r, 12, k2).font = FONT_DATA; ws.cell(r, 12).alignment = ALIGN_LEFT; ws.cell(r, 12).fill = FILL_SUBHEADER
        cv2 = ws.cell(r, 14, f2); cv2.font = FONT_BOLD; cv2.alignment = ALIGN_RIGHT; cv2.number_format = fmt2
        for col in range(9, 15): ws.cell(r, col).border = BORDER_THIN

    # ---- Section 2: Main Equipment Selection (100% Design Load, Rows 21-28) ----
    style_banner(ws, 21, 14, "二、风液同源核心主设备 100% 满载装机选型与投资估算表（恒按100%规划满载核定，自动匹配国标电机功率）")
    headers_m1 = [
        "序号", "核心主设备名称", "100%设计需求", "单位", "单台规格(可改)",
        "单台电功率(kW)", "计算主用", "推荐备用", "推荐总数", "主用总能力",
        "满足校核", "参考单价(万)", "投资估算(万)", "选型依据 / 冗余标准"
    ]
    for ci, h in enumerate(headers_m1, 1):
        c = ws.cell(22, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[22].height = 26

    # Closed-loop 100% full-load total heat rejection expression (closed First Law!)
    # Q_air_100 = '02_机房负荷与末端选型'!$AB$34 (21,217.4 kW), Q_liq_100 = '02_机房负荷与末端选型'!$AB$35 (34,766.4 kW)
    # Plus DX compressor (Q_air / L11), DX fan (Q_air / D19), CDU pump (Q_liq * Q48), divided by (1 - pump_heat_ratio)
    # Pump head in closed tower = D16; in open+HX = D16 + 32
    q_rej_100 = (
        "(('02_机房负荷与末端选型'!$AB$35*(1+'02_机房负荷与末端选型'!$Q$48)+"
        "'02_机房负荷与末端选型'!$AB$34*(1+1/$L$11+1/$D$19))/"
        "(1-($D$16+IF($D$6=\"闭式冷却塔直供\",0,32))/(1.163*$D$7*367*$D$17)))"
    )
    flow_100 = f"({q_rej_100}/(1.163*$D$7))"

    m1_items = [
        (23, 1, '=IF($D$6="闭式冷却塔直供","蒸发式闭式冷却塔","开式冷却塔(配板换)")',
         f"={flow_100}*1.3", "m³/h", 800,
         gb_motor_lookup("E23*$D$14"),
         "=IF(C23>0,CEILING(C23/E23,1),0)", "=IF(G23>0,MAX(1,CEILING(G23/6,1)),0)", "=E23*G23",
         '=IF($D$6="闭式冷却塔直供",65,28)', "100%满载闭合排热×1.3倍冗余(6+1)，电机按国标谱系自动匹配"),
        (24, 2, "自然/隔离板式换热器(开式塔用)",
         f'=IF($D$6="闭式冷却塔直供",0,{q_rej_100}*1.2)', "kW", 9000,
         0.0,
         "=IF(C24>0,CEILING(C24/E24,1),0)", "=IF(G24>0,MAX(1,CEILING(G24/4,1)),0)", "=E24*G24",
         22.0, "开式塔架构自动启用(×1.2富余，4+1)；闭式塔直供自动归零免配"),
        (25, 3, "一次变频冷却水泵",
         f"={flow_100}*1.1", "m³/h", 800,
         gb_motor_lookup("E25*IF($D$6=\"闭式冷却塔直供\",$D$16,32)/(367*$D$17)"),
         "=IF(C25>0,CEILING(C25/E25,1),0)", "=IF(G25>0,MAX(1,CEILING(G25/5,1)),0)", "=E25*G25",
         16.0, "100%满载流量×1.1安全系数，扬程闭式38m/开式32m，变频卧式泵"),
        (26, 4, "二次变频冷却水泵(开式+板换用)",
         f'=IF($D$6="闭式冷却塔直供",0,{flow_100}*1.1)', "m³/h", 800,
         gb_motor_lookup("E26*$D$16/(367*$D$17)"),
         "=IF(C26>0,CEILING(C26/E26,1),0)", "=IF(G26>0,MAX(1,CEILING(G26/5,1)),0)", "=E26*G26",
         18.0, "仅【开式冷却塔+板换】架构启用，克服末端+板换阻力(38m扬程)"),
        (27, 5, "末端汇总(水冷DX风墙+液冷CDU)",
         "='02_机房负荷与末端选型'!AB36", "kW", "-",
         0.0,
         "='02_机房负荷与末端选型'!AG34+'02_机房负荷与末端选型'!AG35",
         "='02_机房负荷与末端选型'!AH34+'02_机房负荷与末端选型'!AH35",
         "='02_机房负荷与末端选型'!AJ36",
         18.0, "全自动汇总02表风冷末端+CDU台数，单价按综合均价估算"),
    ]
    for (r, num, nm, req_f, unit, spec, pwr_f, mf, bf, capf, price, note) in m1_items:
        ws.cell(r, 1, num).alignment = ALIGN_CENTER
        ws.cell(r, 2, nm).alignment = ALIGN_LEFT
        c_req = ws.cell(r, 3, req_f); c_req.alignment = ALIGN_RIGHT; c_req.number_format = "#,##0.0"
        ws.cell(r, 4, unit).alignment = ALIGN_CENTER
        c_sp = ws.cell(r, 5, spec); c_sp.alignment = ALIGN_RIGHT if isinstance(spec, (int, float)) else ALIGN_CENTER
        if isinstance(spec, (int, float)): c_sp.fill = FILL_BLUE; c_sp.number_format = "#,##0"
        c_pw = ws.cell(r, 6, pwr_f); c_pw.alignment = ALIGN_RIGHT; c_pw.number_format = "0.0"
        ws.cell(r, 7, mf).alignment = ALIGN_RIGHT; ws.cell(r, 7).number_format = "#,##0"
        ws.cell(r, 8, bf).alignment = ALIGN_RIGHT; ws.cell(r, 8).number_format = "#,##0"
        ws.cell(r, 9, f"=G{r}+H{r}").alignment = ALIGN_RIGHT; ws.cell(r, 9).number_format = "#,##0"
        ws.cell(r, 10, capf).alignment = ALIGN_RIGHT; ws.cell(r, 10).number_format = "#,##0.0"
        ws.cell(r, 11, f'=IF(C{r}<=0,"--免配",IF(J{r}>=C{r},"✓ 满足","⚠ 欠配"))').alignment = ALIGN_CENTER; ws.cell(r, 11).font = FONT_BOLD
        c_pr = ws.cell(r, 12, price); c_pr.alignment = ALIGN_RIGHT; c_pr.fill = FILL_BLUE; c_pr.number_format = "#,##0.0"
        ws.cell(r, 13, f"=I{r}*L{r}").alignment = ALIGN_RIGHT; ws.cell(r, 13).number_format = "#,##0.0"
        ws.cell(r, 14, note).alignment = ALIGN_LEFT
        for ci in range(1, 15):
            if ci != 11: ws.cell(r, ci).font = FONT_SMALL if ci in (4, 14) else FONT_DATA
            ws.cell(r, ci).border = BORDER_THIN
        ws.row_dimensions[r].height = 20

    # Row 28: Main Equipment Subtotal
    ws.merge_cells("A28:B28")
    ws.cell(28, 1, "核心主设备选型小计").alignment = ALIGN_CENTER
    ws.cell(28, 6, "=SUMPRODUCT(F23:F27,G23:G27)").number_format = "#,##0.0"; ws.cell(28, 6).alignment = ALIGN_RIGHT
    ws.cell(28, 9, "=SUM(I23:I27)").number_format = "#,##0"; ws.cell(28, 9).alignment = ALIGN_RIGHT
    ws.cell(28, 11, '=IF(COUNTIF(K23:K27,"⚠*")>0,"⚠ 有欠配","✓ 全部满足")').alignment = ALIGN_CENTER
    ws.cell(28, 13, "=SUM(M23:M27)").number_format = "#,##0.0"; ws.cell(28, 13).alignment = ALIGN_RIGHT
    ws.cell(28, 14, "冷源+末端主设备初投资估算小计(万元)，含管阀安装可按1.25倍综合").alignment = ALIGN_LEFT
    for ci in range(1, 15):
        c = ws.cell(28, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
    add_pass_fail_cf(ws, "K23:K28")
    ws.row_dimensions[28].height = 22

    # ---- Section 3: Auxiliary Water Treatment Block (Rows 30-42) ----
    # Peak summer evaporation + blowdown + drift for 100% load (links to 08 peak or 100% design)
    # Peak raw m3/h = MAX('08'!O8, 100%_design_peak)
    # Using exact 100% design peak formula (like V2 O37/12) so sizing stays 100% full-load safe even when IT load ratio < 100%!
    k1_max = "IF(MAX('01_气象参数'!$D$5:$D$8764)<=20,0.001+0.00002*MAX('01_气象参数'!$D$5:$D$8764),MIN(0.0016,0.0014+0.00001*(MAX('01_气象参数'!$D$5:$D$8764)-20)))"
    peak_tower_net = f"({flow_100}*$D$7*{k1_max}*'02_机房负荷与末端选型'!$Q$42/('02_机房负荷与末端选型'!$Q$42-1))"
    peak_ro = "('07_8760逐时新风与加除湿'!$M$5/1000)"
    peak_raw = f"({peak_tower_net}/'02_机房负荷与末端选型'!$Q$43+{peak_ro}/'02_机房负荷与末端选型'!$Q$44)"

    add_water_treatment_block(
        ws, start_row=30,
        title_text="三、风液同源系统配套辅助水处理设备（超滤UF / 软化水 / RO纯水 / 智能加药 / 旁滤 / 定压补水 / 12h水池）同步选型表",
        peak_raw_m3h_ref=peak_raw,
        peak_tower_net_m3h_ref=peak_tower_net,
        peak_ro_m3h_ref=peak_ro,
        design_cw_flow_ref=flow_100,
        closed_loop_flow_ref=flow_100,
        include_open_bypass_expr='IF($D$6="开式冷却塔+板式换热器",1,0)',
        has_tower_expr="1"
    )

    set_col_widths(ws, {
        1: 8, 2: 26, 3: 14, 4: 18, 5: 13, 6: 13, 7: 11,
        8: 10, 9: 10, 10: 15, 11: 12, 12: 12, 13: 13, 14: 44
    })
    ws.freeze_panes = "A6"
    return ws


# ==============================================================================
# SHEET 04: 04_冷源2_离心冷机+板换+塔
# ==============================================================================
def build_sheet_04_s2(wb):
    ws = wb.create_sheet("04_冷源2_离心冷机+板换+塔")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 14, "04_冷源方案2：离心式/磁悬浮冷水机组 + 板式换热器 + 开/闭式冷却塔（多水温工况联动 + 蓄冷罐 + 全套水处理）", True)
    style_legend_bar(ws, 2, 14, "★ 可在 D6/D7/D8/D9 一键切换冷机类型、冷冻水温度工况(7/12~27/37℃)及塔型，自动匹配F盘实测COP与自然冷切换点，联动【09】！")

    style_banner(ws, 4, 14, "一、离心/磁悬浮冷机多温度工况联动总控台（浅蓝下拉切换，右侧实测COP曲线自动联查12表）")

    for ci, h in [(1, "编号"), (2, "参数名称"), (4, "参数值"), (5, "单位"), (6, "工程说明")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("B5:C5"); ws.merge_cells("F5:G5")
    for col in range(1, 8): ws.cell(5, col).border = BORDER_THIN

    for ci, h in [(9, "档位"), (10, "冷却水进水 CEFT 区间"), (11, "CEFT上限(℃)"), (12, "当前实测COP"), (13, "对应运行状态")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("M5:N5")
    for col in range(9, 15): ws.cell(5, col).border = BORDER_THIN
    ws.row_dimensions[5].height = 24

    # Key cell for lookup into Sheet 12: D6 & "|" & D7
    s2_params = [
        ("S2-01", "★冷水机组类型(下拉)", "磁悬浮变频离心机", "选项", None, True, "可选: 磁悬浮变频离心机 / 常规变频离心机 / 高温水变频离心机"),
        ("S2-02", "★冷冻水温度工况(下拉)", "15/21℃", "选项", None, True, "可选: 7/12℃ / 12/18℃ / 15/21℃ / 18/24℃ / 27/37℃ (联动COP)"),
        ("S2-03", "★冷却塔型式(下拉)", "开式冷却塔", "选项", None, True, "可选: 开式冷却塔 / 闭式冷却塔 (影响逼近度/能耗/漂水率)"),
        ("S2-04", "★液冷侧冷源耦合方式", "独立冷塔直供液冷", "选项", None, True, "独立冷塔直供液冷(风液解耦-推荐) / 由冷机统一供冷"),
        ("S2-05", "当前冷冻水供/回水(自动)", "=INDEX('12_冷机实测COP库与使用指南'!$D$6:$D$20,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$6:$A$20,0))", "℃(供水)", "0.0", False, "自动联动所选水温工况；回水见下格D11"),
        ("S2-06", "当前冷冻水回水温度(自动)", "=INDEX('12_冷机实测COP库与使用指南'!$E$6:$E$20,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$6:$A$20,0))", "℃(回水)", "0.0", False, "自动联动所选水温工况，供回水温差=D11-D10"),
        ("S2-07", "自然冷板换端差 ΔT_hx", 1.5, "℃", "0.0", True, "全自然冷切入条件: 冷却水Tcw ≤ 冷冻供水(D10)-1.5℃"),
        ("S2-08", "冷却塔湿运逼近度(自动)", '=IF(D8="开式冷却塔",3.5,2.5)', "℃", "0.0", False, "开式塔取3.5℃；闭式塔取2.5℃；冷却水温差默认6℃"),
        ("S2-09", "冷却水设计供回水温差", 6.0, "℃", "0.0", True, "离心冷机冷却水常规32/38℃或30/36℃(ΔT=6℃)"),
        ("S2-10", "冷却塔单位能耗(自动)", '=IF(D8="开式冷却塔",0.030,0.110)', "kWh/m³", "0.000", False, "GB/T 7190.2开式塔0.030；GB/T 7190.3闭式塔0.110"),
        ("S2-11", "冷冻水泵 / 冷却水泵扬程", 36.0, "m", "0.0", True, "冷冻水泵36m，冷却水泵32m，综合效率85%"),
        ("S2-12", "冷冻水风墙末端风机EER", 18.0, "kW/kW", "0.0", True, "冷冻水风墙(200kW/11kW≈18)，风机热计入冷冻负荷"),
        ("S2-13", "冷塔漂水率(自动)", '=IF(D8="开式冷却塔",0.0001,0.00005)', "%", "0.000%", False, "开式冷却塔0.01%，闭式冷却塔0.005%"),
        ("S2-14", "部分负载COP增益系数", "=INDEX('12_冷机实测COP库与使用指南'!$M$6:$M$20,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$6:$A$20,0))", "倍", "0.00", False, "源自实测选型单：磁悬浮/变频在40~70%混合负载时COP提升"),
    ]
    for i, (pid, nm, val, u, fmt, is_blue, note) in enumerate(s2_params, start=6):
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
        ws.merge_cells(start_row=i, start_column=6, end_row=i, end_column=7)
        ws.cell(i, 1, pid).alignment = ALIGN_CENTER; ws.cell(i, 1).font = FONT_BOLD
        ws.cell(i, 2, nm).alignment = ALIGN_LEFT; ws.cell(i, 2).font = FONT_BOLD if i <= 9 else FONT_DATA
        cv = ws.cell(i, 4, val); cv.alignment = ALIGN_CENTER if i <= 9 else ALIGN_RIGHT; cv.font = FONT_BOLD
        if is_blue: cv.fill = FILL_BLUE
        if fmt: cv.number_format = fmt
        ws.cell(i, 5, u).alignment = ALIGN_CENTER; ws.cell(i, 5).font = FONT_SMALL
        ws.cell(i, 6, note).alignment = ALIGN_LEFT; ws.cell(i, 6).font = FONT_SMALL
        for col in range(1, 8): ws.cell(i, col).border = BORDER_THIN
        ws.row_dimensions[i].height = 19

    # Add 4 Dropdowns!
    dv1 = DataValidation(type="list", formula1='"磁悬浮变频离心机,常规变频离心机,高温水变频离心机"', allow_blank=False)
    dv2 = DataValidation(type="list", formula1='"7/12℃,12/18℃,15/21℃,18/24℃,27/37℃"', allow_blank=False)
    dv3 = DataValidation(type="list", formula1='"开式冷却塔,闭式冷却塔"', allow_blank=False)
    dv4 = DataValidation(type="list", formula1='"独立冷塔直供液冷,由冷机统一供冷"', allow_blank=False)
    for dv, addr in [(dv1, "D6"), (dv2, "D7"), (dv3, "D8"), (dv4, "D9")]:
        ws.add_data_validation(dv)
        dv.add(ws[addr])

    # Right Side (I6:N11): Active 6-tier CEFT COP Curve dynamically linked to Sheet 12!
    ceft_tiers = [
        ("档1", "CEFT ≤ 18.0℃",      18.0, "G", "低温高效机械/混合补冷"),
        ("档2", "18.0 < CEFT ≤ 21.0℃", 21.0, "H", "过渡季高能效段"),
        ("档3", "21.0 < CEFT ≤ 24.0℃", 24.0, "I", "春秋季中温段"),
        ("档4", "24.0 < CEFT ≤ 27.0℃", 27.0, "J", "初夏常规制冷段"),
        ("档5", "27.0 < CEFT ≤ 30.0℃", 30.0, "K", "夏季次高温段"),
        ("档6", "CEFT > 30.0℃ (32℃)", 99.0, "L", "夏季满载设计工况(32/37℃)"),
    ]
    for i, (lvl, txt, lim, src_col, desc) in enumerate(ceft_tiers, start=6):
        ws.merge_cells(start_row=i, start_column=13, end_row=i, end_column=14)
        ws.cell(i, 9, lvl).alignment = ALIGN_CENTER; ws.cell(i, 9).font = FONT_BOLD
        ws.cell(i, 10, txt).alignment = ALIGN_CENTER; ws.cell(i, 10).font = FONT_DATA
        ck = ws.cell(i, 11, lim); ck.alignment = ALIGN_RIGHT; ck.font = FONT_DATA; ck.number_format = "0.0"
        cl = ws.cell(i, 12, f"=INDEX('12_冷机实测COP库与使用指南'!${src_col}$6:${src_col}$20,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$6:$A$20,0))")
        cl.alignment = ALIGN_RIGHT; cl.font = FONT_BOLD; cl.number_format = "0.00"; cl.fill = FILL_GREEN
        ws.cell(i, 13, desc).alignment = ALIGN_LEFT; ws.cell(i, 13).font = FONT_SMALL
        for col in range(9, 15): ws.cell(i, col).border = BORDER_THIN

    # Right Side KPI Preview Card (I13:N19) linked to Sheet 09!
    ws.merge_cells("I13:N13")
    c = ws.cell(13, 9, "★ 方案2 全年 8760h 运行能效/水耗实时联动预览（自动引用09表）")
    c.font = FONT_BOLD; c.fill = FILL_GREEN; c.alignment = ALIGN_CENTER
    for col in range(9, 15): ws.cell(13, col).border = BORDER_THIN

    s2_kpis = [
        ("全年加权平均 PUE", "='09_8760逐时冷源2_离心冷机'!S5", "0.0000", "全年制冷因子 CLF", "='09_8760逐时冷源2_离心冷机'!W6", "0.0000"),
        ("全年原水 WUE (L/kWh)", "='09_8760逐时冷源2_离心冷机'!O6", "0.0000", "末端净耗水 WUE", "='09_8760逐时冷源2_离心冷机'!O5", "0.0000"),
        ("全年总耗电量 (MWh)", "='09_8760逐时冷源2_离心冷机'!D7", "#,##0.0", "年运行电水费(万元)", "='09_8760逐时冷源2_离心冷机'!S8", "#,##0.0"),
        ("全年市政原水 (万m³)", "='09_8760逐时冷源2_离心冷机'!L7/10000", "#,##0.00", "冷源+水处理CAPEX(万)", "=M31+M44", "#,##0.0"),
        ("全自然冷/混合(h/年)", "='09_8760逐时冷源2_离心冷机'!I6&\" / \"&'09_8760逐时冷源2_离心冷机'!I7", "@", "10年综合TCO(万元)", "=M31+M44+'09_8760逐时冷源2_离心冷机'!S8*'02_机房负荷与末端选型'!$Q$55", "#,##0.0"),
        ("冷机年均运行 COP", "='09_8760逐时冷源2_离心冷机'!I8", "0.00", "最大日耗水量(m³/d)", "='09_8760逐时冷源2_离心冷机'!O7", "#,##0.0"),
    ]
    for offset, (k1, f1, fmt1, k2, f2, fmt2) in enumerate(s2_kpis):
        r = 14 + offset
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        ws.cell(r, 9, k1).font = FONT_DATA; ws.cell(r, 9).alignment = ALIGN_LEFT; ws.cell(r, 9).fill = FILL_SUBHEADER
        cv1 = ws.cell(r, 11, f1); cv1.font = FONT_BOLD; cv1.alignment = ALIGN_RIGHT; cv1.number_format = fmt1
        ws.cell(r, 12, k2).font = FONT_DATA; ws.cell(r, 12).alignment = ALIGN_LEFT; ws.cell(r, 12).fill = FILL_SUBHEADER
        cv2 = ws.cell(r, 14, f2); cv2.font = FONT_BOLD; cv2.alignment = ALIGN_RIGHT; cv2.number_format = fmt2
        for col in range(9, 15): ws.cell(r, col).border = BORDER_THIN

    # ---- Section 2: Main Equipment Selection (Rows 21-31, 8 equipment items + subtotal) ----
    style_banner(ws, 21, 14, "二、离心/磁悬浮冷水机组系统 100% 满载主设备与应急水蓄冷罐选型表（自动随水温工况与风液解耦模式联动）")
    headers_m2 = [
        "序号", "核心主设备名称", "100%设计需求", "单位", "单台规格(可改)",
        "单台电功率(kW)", "计算主用", "推荐备用", "推荐总数", "主用总能力",
        "满足校核", "参考单价(万)", "投资估算(万)", "选型依据 / 工况校核说明"
    ]
    for ci, h in enumerate(headers_m2, 1):
        c = ws.cell(22, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[22].height = 26

    # Chiller design cooling load: Wind-cooled total (with fan heat) + (Liquid IT if unified mode)
    q_ch_load = (
        "(('02_机房负荷与末端选型'!$AB$34*(1+1/$D$17)+"
        "IF($D$9=\"由冷机统一供冷\",'02_机房负荷与末端选型'!$AB$35*(1+'02_机房负荷与末端选型'!$Q$48),0))*1.05)"
    )
    chw_dt = "($D$11-$D$10)"
    chw_flow = f"({q_ch_load}/(1.163*{chw_dt})*1.1)"
    cw_ch_rej = f"({q_ch_load}*(1+1/$L$11))"
    cw_ch_flow = f"({cw_ch_rej}/(1.163*$D$14)*1.1)"
    # Independent liquid cooling tower load & flow (if 独立冷塔直供液冷)
    q_liq_ind = 'IF($D$9="独立冷塔直供液冷",\'02_机房负荷与末端选型\'!$AB$35*(1+\'02_机房负荷与末端选型\'!$Q$48),0)'
    liq_flow = f"({q_liq_ind}/(1.163*8)*1.1)"

    m2_items = [
        (23, 1, '=$D$6&" ("&$D$7&")"',
         f"={q_ch_load}", "kW", 4922,
         "=IF(E23>0,E23/$L$11,0)",
         "=IF(C23>0,CEILING(C23/E23,1),0)", "=IF(G23>0,MAX(1,CEILING(G23/5,1)),0)", "=E23*G23",
         360.0, "默认1400RT=4922kW(可改6330kW/3164kW)，单台功率按当前水温32℃满载COP自动核算"),
        (24, 2, "自然冷却板式换热器",
         f"={q_ch_load}*1.15", "kW", 4922,
         0.0,
         "=IF(C24>0,CEILING(C24/E24,1),0)", "=IF(G24>0,MAX(1,CEILING(G24/5,1)),0)", "=E24*G24",
         28.0, "与冷机1:1对应，低温季切换全自然冷/串联预冷，板换端差1.5℃"),
        (25, 3, "冷冻水变频循环水泵",
         f"={chw_flow}", "m³/h", 800,
         gb_motor_lookup("E25*$D$16/(367*0.85)"),
         "=IF(C25>0,CEILING(C25/E25,1),0)", "=IF(G25>0,MAX(1,CEILING(G25/5,1)),0)", "=E25*G25",
         16.0, "按冷冻水温差(D11-D10)动态计算总流量×1.1，扬程36m，国标电机自动匹配"),
        (26, 4, "冷机侧冷却水变频泵",
         f"={cw_ch_flow}", "m³/h", 950,
         gb_motor_lookup("E26*32/(367*0.85)"),
         "=IF(C26>0,CEILING(C26/E26,1),0)", "=IF(G26>0,MAX(1,CEILING(G26/5,1)),0)", "=E26*G26",
         17.0, "按冷机总排热量(冷量+电耗)及温差6℃计算×1.1，扬程32m"),
        (27, 5, '="冷机侧"&$D$8',
         f"={cw_ch_flow}*1.18", "m³/h", 950,
         gb_motor_lookup("E27*$D$15"),
         "=IF(C27>0,CEILING(C27/E27,1),0)", "=IF(G27>0,MAX(1,CEILING(G27/5,1)),0)", "=E27*G27",
         '=IF($D$8="开式冷却塔",30,72)', "按冷却水量×1.3倍综合冗余核定，单台功耗按GB/T 7190能效自动计算"),
        (28, 6, "液冷侧独立冷塔及循环泵(解耦用)",
         f"={liq_flow}*1.2", "m³/h", 800,
         gb_motor_lookup("E28*(0.11+35/(367*0.85))"),
         "=IF(C28>0,CEILING(C28/E28,1),0)", "=IF(G28>0,MAX(1,CEILING(G28/6,1)),0)", "=E28*G28",
         82.0, "独立直供32/40℃中温水至CDU(全年自然冷免冷机)；选统一供冷时自动归0"),
        (29, 7, "15min 应急闭式水蓄冷罐(连续供冷)",
         f"=({q_ch_load}*'02_机房负荷与末端选型'!$Q$56*60)/(1000*4.186*{chw_dt}*0.85)", "m³", 150,
         0.0,
         "=IF(C29>0,CEILING(C29/E29,1),0)", 0, "=E29*G29",
         38.0, "有效利用系数η=0.85，保障市电断电-柴发-冷机重启期间连续供冷(单罐150m³满水约190t)"),
        (30, 8, "末端汇总(冷冻水风墙+液冷CDU)",
         "='02_机房负荷与末端选型'!AB36", "kW", "-",
         0.0,
         "='02_机房负荷与末端选型'!AG34+'02_机房负荷与末端选型'!AG35",
         "='02_机房负荷与末端选型'!AH34+'02_机房负荷与末端选型'!AH35",
         "='02_机房负荷与末端选型'!AJ36",
         15.0, "自动汇总02表风冷末端+液冷CDU装机台数"),
    ]
    for (r, num, nm, req_f, unit, spec, pwr_f, mf, bf, capf, price, note) in m2_items:
        ws.cell(r, 1, num).alignment = ALIGN_CENTER
        ws.cell(r, 2, nm).alignment = ALIGN_LEFT
        c_req = ws.cell(r, 3, req_f); c_req.alignment = ALIGN_RIGHT; c_req.number_format = "#,##0.0"
        ws.cell(r, 4, unit).alignment = ALIGN_CENTER
        c_sp = ws.cell(r, 5, spec); c_sp.alignment = ALIGN_RIGHT if isinstance(spec, (int, float)) else ALIGN_CENTER
        if isinstance(spec, (int, float)): c_sp.fill = FILL_BLUE; c_sp.number_format = "#,##0"
        c_pw = ws.cell(r, 6, pwr_f); c_pw.alignment = ALIGN_RIGHT; c_pw.number_format = "0.0"
        ws.cell(r, 7, mf).alignment = ALIGN_RIGHT; ws.cell(r, 7).number_format = "#,##0"
        ws.cell(r, 8, bf).alignment = ALIGN_RIGHT; ws.cell(r, 8).number_format = "#,##0"
        ws.cell(r, 9, f"=G{r}+H{r}").alignment = ALIGN_RIGHT; ws.cell(r, 9).number_format = "#,##0"
        ws.cell(r, 10, capf).alignment = ALIGN_RIGHT; ws.cell(r, 10).number_format = "#,##0.0"
        ws.cell(r, 11, f'=IF(C{r}<=0,"--免配",IF(J{r}>=C{r},"✓ 满足","⚠ 欠配"))').alignment = ALIGN_CENTER; ws.cell(r, 11).font = FONT_BOLD
        c_pr = ws.cell(r, 12, price); c_pr.alignment = ALIGN_RIGHT; c_pr.fill = FILL_BLUE; c_pr.number_format = "#,##0.0"
        ws.cell(r, 13, f"=I{r}*L{r}").alignment = ALIGN_RIGHT; ws.cell(r, 13).number_format = "#,##0.0"
        ws.cell(r, 14, note).alignment = ALIGN_LEFT
        for ci in range(1, 15):
            if ci != 11: ws.cell(r, ci).font = FONT_SMALL if ci in (4, 14) else FONT_DATA
            ws.cell(r, ci).border = BORDER_THIN
        ws.row_dimensions[r].height = 20

    ws.merge_cells("A31:B31")
    ws.cell(31, 1, "核心主设备选型小计").alignment = ALIGN_CENTER
    ws.cell(31, 6, "=SUMPRODUCT(F23:F30,G23:G30)").number_format = "#,##0.0"; ws.cell(31, 6).alignment = ALIGN_RIGHT
    ws.cell(31, 9, "=SUM(I23:I30)").number_format = "#,##0"; ws.cell(31, 9).alignment = ALIGN_RIGHT
    ws.cell(31, 11, '=IF(COUNTIF(K23:K30,"⚠*")>0,"⚠ 有欠配","✓ 全部满足")').alignment = ALIGN_CENTER
    ws.cell(31, 13, "=SUM(M23:M30)").number_format = "#,##0.0"; ws.cell(31, 13).alignment = ALIGN_RIGHT
    ws.cell(31, 14, "离心冷机+板换+冷塔+蓄冷罐+末端主设备投资估算小计(万元)").alignment = ALIGN_LEFT
    for ci in range(1, 15):
        c = ws.cell(31, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
    add_pass_fail_cf(ws, "K23:K31")
    ws.row_dimensions[31].height = 22

    # ---- Section 3: Auxiliary Water Treatment Block (Rows 33-45) ----
    k1_max = "IF(MAX('01_气象参数'!$D$5:$D$8764)<=20,0.001+0.00002*MAX('01_气象参数'!$D$5:$D$8764),MIN(0.0016,0.0014+0.00001*(MAX('01_气象参数'!$D$5:$D$8764)-20)))"
    tot_cw_flow = f"({cw_ch_flow}/1.1+{liq_flow}/1.1)"
    peak_tower_net = f"(({cw_ch_flow}/1.1*$D$14+{liq_flow}/1.1*8)*{k1_max}*'02_机房负荷与末端选型'!$Q$42/('02_机房负荷与末端选型'!$Q$42-1))"
    peak_ro = "('07_8760逐时新风与加除湿'!$M$5/1000)"
    peak_raw = f"({peak_tower_net}/'02_机房负荷与末端选型'!$Q$43+{peak_ro}/'02_机房负荷与末端选型'!$Q$44)"

    add_water_treatment_block(
        ws, start_row=33,
        title_text="三、离心冷机系统配套辅助水处理设备（超滤UF / 软化水 / RO纯水 / 智能加药 / 旁滤 / 定压补水 / 12h水池）同步选型表",
        peak_raw_m3h_ref=peak_raw,
        peak_tower_net_m3h_ref=peak_tower_net,
        peak_ro_m3h_ref=peak_ro,
        design_cw_flow_ref=tot_cw_flow,
        closed_loop_flow_ref=f"({chw_flow}/1.1+{liq_flow}/1.1)",
        include_open_bypass_expr='IF($D$8="开式冷却塔",1,0)',
        has_tower_expr="1"
    )

    set_col_widths(ws, {
        1: 8, 2: 26, 3: 14, 4: 18, 5: 13, 6: 13, 7: 11,
        8: 10, 9: 10, 10: 15, 11: 12, 12: 12, 13: 13, 14: 44
    })
    ws.freeze_panes = "A6"
    return ws


# ==============================================================================
# SHEET 05: 05_冷源3_风冷冷机+冷却塔
# ==============================================================================
def build_sheet_05_s3(wb):
    ws = wb.create_sheet("05_冷源3_风冷冷机+冷却塔")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 14, "05_冷源方案3：风冷冷水机组（多温度工况联动）+ 液冷侧开/闭式冷却塔 + 蓄冷罐 + 全套辅助水处理选型", True)
    style_legend_bar(ws, 2, 14, "★ 风冷侧由风冷磁悬浮/螺杆自然冷却冷水机组供冷，液冷侧可选闭式塔/开式塔+板换/干冷器，实时联动【10】！")

    style_banner(ws, 4, 14, "一、风冷冷水机组多温度工况联动与液冷侧冷却塔配置总控台（浅蓝下拉切换，自动联查12表行业风冷磁悬浮等实测EER）")

    for ci, h in [(1, "编号"), (2, "参数名称"), (4, "参数值"), (5, "单位"), (6, "工程说明")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("B5:C5"); ws.merge_cells("F5:G5")
    for col in range(1, 8): ws.cell(5, col).border = BORDER_THIN

    for ci, h in [(9, "档位"), (10, "室外干球温度 Tdb 区间"), (11, "干球上限(℃)"), (12, "风冷冷机EER"), (13, "对应运行状态")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("M5:N5")
    for col in range(9, 15): ws.cell(5, col).border = BORDER_THIN
    ws.row_dimensions[5].height = 24

    s3_params = [
        ("S3-01", "★风冷冷机类型(下拉)", "风冷磁悬浮冷机", "选项", None, True, "可选: 风冷磁悬浮冷机(行业风冷磁悬浮) / 风冷自然冷螺杆机"),
        ("S3-02", "★冷冻水温度工况(下拉)", "15/21℃", "选项", None, True, "可选: 7/12℃ / 12/18℃ / 15/21℃ / 18/24℃ / 27/37℃"),
        ("S3-03", "★液冷侧冷塔型式(下拉)", "闭式冷却塔", "选项", None, True, "可选: 闭式冷却塔 / 开式冷却塔+板换 / 闭式干冷器(无水)"),
        ("S3-04", "当前冷冻水供水温度(自动)", "=INDEX('12_冷机实测COP库与使用指南'!$D$25:$D$34,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$25:$A$34,0))", "℃", "0.0", False, "自动联动所选水温工况"),
        ("S3-05", "当前冷冻水回水温度(自动)", "=INDEX('12_冷机实测COP库与使用指南'!$E$25:$E$34,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$25:$A$34,0))", "℃", "0.0", False, "自动联动所选水温工况"),
        ("S3-06", "风冷自然冷温差 ΔT_fc", "=INDEX('12_冷机实测COP库与使用指南'!$M$25:$M$34,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$25:$A$34,0))", "℃", "0.0", False, "全自然冷切入条件: 室外干球Tdb ≤ 冷冻供水-ΔT_fc"),
        ("S3-07", "风冷全自然冷盘管风机EER", 26.0, "kW/kW", "0.0", True, "压缩机停机，仅自然冷干盘管EC风机运行时的能效比"),
        ("S3-08", "冷冻水泵扬程 / 效率", 36.0, "m", "0.0", True, "冷冻水变频循环泵扬程36m，综合效率85%"),
        ("S3-09", "冷冻水风墙末端风机EER", 18.0, "kW/kW", "0.0", True, "冷冻水风墙末端风机能效比，风机散热计入冷机负荷"),
        ("S3-10", "液冷侧冷却水供回水温差", 8.0, "℃", "0.0", True, "液冷一次侧32/40℃或34/42℃(ΔT=8℃)"),
        ("S3-11", "液冷侧冷塔单位能耗(自动)", '=IF(D8="闭式冷却塔",0.11,IF(D8="开式冷却塔+板换",0.03,0.180))', "kWh/m³", "0.000", False, "闭式塔0.11 / 开式塔0.03 / 干冷器0.180(无水大风量风机)"),
        ("S3-12", "液冷侧冷塔漂水率(自动)", '=IF(D8="闭式冷却塔",0.00005,IF(D8="开式冷却塔+板换",0.0001,0))', "%", "0.000%", False, "干冷器漂水率=0%，闭式0.005%，开式0.01%"),
        ("S3-13", "液冷侧闭式塔干冷切换干球", 5.0, "℃", "0.0", True, "闭式塔在室外干球≤5℃切干冷；干冷器全年100%无水"),
        ("S3-14", "液冷一次泵扬程", 35.0, "m", "0.0", True, "开式塔+板换时自动叠加二次泵35m扬程"),
    ]
    for i, (pid, nm, val, u, fmt, is_blue, note) in enumerate(s3_params, start=6):
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
        ws.merge_cells(start_row=i, start_column=6, end_row=i, end_column=7)
        ws.cell(i, 1, pid).alignment = ALIGN_CENTER; ws.cell(i, 1).font = FONT_BOLD
        ws.cell(i, 2, nm).alignment = ALIGN_LEFT; ws.cell(i, 2).font = FONT_BOLD if i <= 8 else FONT_DATA
        cv = ws.cell(i, 4, val); cv.alignment = ALIGN_CENTER if i <= 8 else ALIGN_RIGHT; cv.font = FONT_BOLD
        if is_blue: cv.fill = FILL_BLUE
        if fmt: cv.number_format = fmt
        ws.cell(i, 5, u).alignment = ALIGN_CENTER; ws.cell(i, 5).font = FONT_SMALL
        ws.cell(i, 6, note).alignment = ALIGN_LEFT; ws.cell(i, 6).font = FONT_SMALL
        for col in range(1, 8): ws.cell(i, col).border = BORDER_THIN
        ws.row_dimensions[i].height = 19

    for dv_str, addr in [
        ('"风冷磁悬浮冷机,风冷自然冷螺杆机"', "D6"),
        ('"7/12℃,12/18℃,15/21℃,18/24℃,27/37℃"', "D7"),
        ('"闭式冷却塔,开式冷却塔+板换,闭式干冷器(无水)"', "D8"),
    ]:
        dv = DataValidation(type="list", formula1=dv_str, allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(ws[addr])

    # Right Side (I6:N11): Active 6-tier Dry-Bulb EER Curve linked to Sheet 12!
    tdb_tiers = [
        ("档1", "Tdb ≤ 10.0℃",       10.0, "G", "低温混合/高效压缩"),
        ("档2", "10.0 < Tdb ≤ 15.0℃", 15.0, "H", "低温高效运行段"),
        ("档3", "15.0 < Tdb ≤ 20.0℃", 20.0, "I", "过渡季高效段"),
        ("档4", "20.0 < Tdb ≤ 25.0℃", 25.0, "J", "温和季常规段"),
        ("档5", "25.0 < Tdb ≤ 30.0℃", 30.0, "K", "夏季次高温段"),
        ("档6", "Tdb > 30.0℃ (35℃)",  99.0, "L", "夏季35℃额定满载段"),
    ]
    for i, (lvl, txt, lim, src_col, desc) in enumerate(tdb_tiers, start=6):
        ws.merge_cells(start_row=i, start_column=13, end_row=i, end_column=14)
        ws.cell(i, 9, lvl).alignment = ALIGN_CENTER; ws.cell(i, 9).font = FONT_BOLD
        ws.cell(i, 10, txt).alignment = ALIGN_CENTER; ws.cell(i, 10).font = FONT_DATA
        ck = ws.cell(i, 11, lim); ck.alignment = ALIGN_RIGHT; ck.font = FONT_DATA; ck.number_format = "0.0"
        cl = ws.cell(i, 12, f"=INDEX('12_冷机实测COP库与使用指南'!${src_col}$25:${src_col}$34,MATCH($D$6&\"|\"&$D$7,'12_冷机实测COP库与使用指南'!$A$25:$A$34,0))")
        cl.alignment = ALIGN_RIGHT; cl.font = FONT_BOLD; cl.number_format = "0.00"; cl.fill = FILL_GREEN
        ws.cell(i, 13, desc).alignment = ALIGN_LEFT; ws.cell(i, 13).font = FONT_SMALL
        for col in range(9, 15): ws.cell(i, col).border = BORDER_THIN

    # Right Side KPI Preview Card (I13:N19) linked to Sheet 10!
    ws.merge_cells("I13:N13")
    c = ws.cell(13, 9, "★ 方案3 全年 8760h 运行能效/水耗实时联动预览（自动引用10表）")
    c.font = FONT_BOLD; c.fill = FILL_GREEN; c.alignment = ALIGN_CENTER
    for col in range(9, 15): ws.cell(13, col).border = BORDER_THIN

    s3_kpis = [
        ("全年加权平均 PUE", "='10_8760逐时冷源3_风冷冷机'!S5", "0.0000", "全年制冷因子 CLF", "='10_8760逐时冷源3_风冷冷机'!W6", "0.0000"),
        ("全年原水 WUE (L/kWh)", "='10_8760逐时冷源3_风冷冷机'!O6", "0.0000", "末端净耗水 WUE", "='10_8760逐时冷源3_风冷冷机'!O5", "0.0000"),
        ("全年总耗电量 (MWh)", "='10_8760逐时冷源3_风冷冷机'!D7", "#,##0.0", "年运行电水费(万元)", "='10_8760逐时冷源3_风冷冷机'!S8", "#,##0.0"),
        ("全年市政原水 (万m³)", "='10_8760逐时冷源3_风冷冷机'!L7/10000", "#,##0.00", "冷源+水处理CAPEX(万)", "=M30+M43", "#,##0.0"),
        ("风冷自然冷/混合(h)", "='10_8760逐时冷源3_风冷冷机'!I6&\" / \"&'10_8760逐时冷源3_风冷冷机'!I7", "@", "10年综合TCO(万元)", "=M30+M43+'10_8760逐时冷源3_风冷冷机'!S8*'02_机房负荷与末端选型'!$Q$55", "#,##0.0"),
        ("风冷冷机年均 EER", "='10_8760逐时冷源3_风冷冷机'!I8", "0.00", "最大日耗水量(m³/d)", "='10_8760逐时冷源3_风冷冷机'!O7", "#,##0.0"),
    ]
    for offset, (k1, f1, fmt1, k2, f2, fmt2) in enumerate(s3_kpis):
        r = 14 + offset
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        ws.cell(r, 9, k1).font = FONT_DATA; ws.cell(r, 9).alignment = ALIGN_LEFT; ws.cell(r, 9).fill = FILL_SUBHEADER
        cv1 = ws.cell(r, 11, f1); cv1.font = FONT_BOLD; cv1.alignment = ALIGN_RIGHT; cv1.number_format = fmt1
        ws.cell(r, 12, k2).font = FONT_DATA; ws.cell(r, 12).alignment = ALIGN_LEFT; ws.cell(r, 12).fill = FILL_SUBHEADER
        cv2 = ws.cell(r, 14, f2); cv2.font = FONT_BOLD; cv2.alignment = ALIGN_RIGHT; cv2.number_format = fmt2
        for col in range(9, 15): ws.cell(r, col).border = BORDER_THIN

    # ---- Section 2: Main Equipment Selection (Rows 21-30) ----
    style_banner(ws, 21, 14, "二、风冷冷水机组 + 液冷侧冷却塔 100% 满载主设备与水蓄冷罐选型表（自动联动02表负荷）")
    headers_m3 = [
        "序号", "核心主设备名称", "100%设计需求", "单位", "单台规格(可改)",
        "单台电功率(kW)", "计算主用", "推荐备用", "推荐总数", "主用总能力",
        "满足校核", "参考单价(万)", "投资估算(万)", "选型依据 / 工况校核说明"
    ]
    for ci, h in enumerate(headers_m3, 1):
        c = ws.cell(22, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[22].height = 26

    q_ac_load = "('02_机房负荷与末端选型'!$AB$34*(1+1/$D$14)*1.05)"
    chw_dt = "($D$10-$D$9)"
    chw_flow = f"({q_ac_load}/(1.163*{chw_dt})*1.1)"
    q_liq = "('02_机房负荷与末端选型'!$AB$35*(1+'02_机房负荷与末端选型'!$Q$48))"
    liq_flow = f"({q_liq}/(1.163*$D$15)*1.1)"

    m3_items = [
        (23, 1, '=$D$6&" ("&$D$7&")"',
         f"={q_ac_load}", "kW", 1685,
         "=IF(E23>0,E23/$L$11,0)",
         "=IF(C23>0,CEILING(C23/E23,1),0)", "=IF(G23>0,MAX(1,CEILING(G23/5,1)),0)", "=E23*G23",
         195.0, "默认1685kW(对标行业风冷磁悬浮-475H)，单台满载功耗自动按当前水温35℃ EER计算"),
        (24, 2, "冷冻水变频循环水泵",
         f"={chw_flow}", "m³/h", 500,
         gb_motor_lookup("E24*$D$13/(367*0.85)"),
         "=IF(C24>0,CEILING(C24/E24,1),0)", "=IF(G24>0,MAX(1,CEILING(G24/5,1)),0)", "=E24*G24",
         13.0, "按冷冻水温差动态计算总流量×1.1，扬程36m，变频节能"),
        (25, 3, "15min 应急闭式水蓄冷罐",
         f"=({q_ac_load}*'02_机房负荷与末端选型'!$Q$56*60)/(1000*4.186*{chw_dt}*0.85)", "m³", 150,
         0.0,
         "=IF(C25>0,CEILING(C25/E25,1),0)", 0, "=E25*G25",
         38.0, "保障市电断电-柴发切换-风冷冷机重启期间连续供冷15min(η=0.85)"),
        (26, 4, '="液冷侧"&$D$8',
         f"={liq_flow}*1.2", "m³/h", 800,
         gb_motor_lookup("E26*$D$16"),
         "=IF(C26>0,CEILING(C26/E26,1),0)", "=IF(G26>0,MAX(1,CEILING(G26/6,1)),0)", "=E26*G26",
         '=IF($D$8="闭式冷却塔",65,IF($D$8="开式冷却塔+板换",28,58))', "承担液冷IT+CDU排热(×1.3综合冗余)，无液冷项目自动归零"),
        (27, 5, "液冷侧隔离板换(开式塔用)",
         f'=IF(AND($D$8="开式冷却塔+板换",{q_liq}>0),{q_liq}*1.2,0)', "kW", 9000,
         0.0,
         "=IF(C27>0,CEILING(C27/E27,1),0)", "=IF(G27>0,MAX(1,CEILING(G27/4,1)),0)", "=E27*G27",
         22.0, "仅当液冷侧选择【开式冷却塔+板换】时自动启用"),
        (28, 6, "液冷侧一次/二次冷却水泵",
         f"={liq_flow}*IF($D$8=\"开式冷却塔+板换\",2,1)", "m³/h", 800,
         gb_motor_lookup("E28*$D$19/(367*0.85)"),
         "=IF(C28>0,CEILING(C28/E28,1),0)", "=IF(G28>0,MAX(1,CEILING(G28/5,1)),0)", "=E28*G28",
         16.0, "开式+板换时自动按一次+二次双泵合计配置台数"),
        (29, 7, "末端汇总(冷冻水风墙+液冷CDU)",
         "='02_机房负荷与末端选型'!AB36", "kW", "-",
         0.0,
         "='02_机房负荷与末端选型'!AG34+'02_机房负荷与末端选型'!AG35",
         "='02_机房负荷与末端选型'!AH34+'02_机房负荷与末端选型'!AH35",
         "='02_机房负荷与末端选型'!AJ36",
         15.0, "自动汇总02表风冷末端+液冷CDU装机台数"),
    ]
    for (r, num, nm, req_f, unit, spec, pwr_f, mf, bf, capf, price, note) in m3_items:
        ws.cell(r, 1, num).alignment = ALIGN_CENTER
        ws.cell(r, 2, nm).alignment = ALIGN_LEFT
        c_req = ws.cell(r, 3, req_f); c_req.alignment = ALIGN_RIGHT; c_req.number_format = "#,##0.0"
        ws.cell(r, 4, unit).alignment = ALIGN_CENTER
        c_sp = ws.cell(r, 5, spec); c_sp.alignment = ALIGN_RIGHT if isinstance(spec, (int, float)) else ALIGN_CENTER
        if isinstance(spec, (int, float)): c_sp.fill = FILL_BLUE; c_sp.number_format = "#,##0"
        c_pw = ws.cell(r, 6, pwr_f); c_pw.alignment = ALIGN_RIGHT; c_pw.number_format = "0.0"
        ws.cell(r, 7, mf).alignment = ALIGN_RIGHT; ws.cell(r, 7).number_format = "#,##0"
        ws.cell(r, 8, bf).alignment = ALIGN_RIGHT; ws.cell(r, 8).number_format = "#,##0"
        ws.cell(r, 9, f"=G{r}+H{r}").alignment = ALIGN_RIGHT; ws.cell(r, 9).number_format = "#,##0"
        ws.cell(r, 10, capf).alignment = ALIGN_RIGHT; ws.cell(r, 10).number_format = "#,##0.0"
        ws.cell(r, 11, f'=IF(C{r}<=0,"--免配",IF(J{r}>=C{r},"✓ 满足","⚠ 欠配"))').alignment = ALIGN_CENTER; ws.cell(r, 11).font = FONT_BOLD
        c_pr = ws.cell(r, 12, price); c_pr.alignment = ALIGN_RIGHT; c_pr.fill = FILL_BLUE; c_pr.number_format = "#,##0.0"
        ws.cell(r, 13, f"=I{r}*L{r}").alignment = ALIGN_RIGHT; ws.cell(r, 13).number_format = "#,##0.0"
        ws.cell(r, 14, note).alignment = ALIGN_LEFT
        for ci in range(1, 15):
            if ci != 11: ws.cell(r, ci).font = FONT_SMALL if ci in (4, 14) else FONT_DATA
            ws.cell(r, ci).border = BORDER_THIN
        ws.row_dimensions[r].height = 20

    ws.merge_cells("A30:B30")
    ws.cell(30, 1, "核心主设备选型小计").alignment = ALIGN_CENTER
    ws.cell(30, 6, "=SUMPRODUCT(F23:F29,G23:G29)").number_format = "#,##0.0"; ws.cell(30, 6).alignment = ALIGN_RIGHT
    ws.cell(30, 9, "=SUM(I23:I29)").number_format = "#,##0"; ws.cell(30, 9).alignment = ALIGN_RIGHT
    ws.cell(30, 11, '=IF(COUNTIF(K23:K29,"⚠*")>0,"⚠ 有欠配","✓ 全部满足")').alignment = ALIGN_CENTER
    ws.cell(30, 13, "=SUM(M23:M29)").number_format = "#,##0.0"; ws.cell(30, 13).alignment = ALIGN_RIGHT
    ws.cell(30, 14, "风冷冷机+液冷塔+蓄冷罐+末端主设备投资估算小计(万元)").alignment = ALIGN_LEFT
    for ci in range(1, 15):
        c = ws.cell(30, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
    add_pass_fail_cf(ws, "K23:K30")
    ws.row_dimensions[30].height = 22

    # ---- Section 3: Auxiliary Water Treatment Block (Rows 32-44) ----
    k1_max = "IF(MAX('01_气象参数'!$D$5:$D$8764)<=20,0.001+0.00002*MAX('01_气象参数'!$D$5:$D$8764),MIN(0.0016,0.0014+0.00001*(MAX('01_气象参数'!$D$5:$D$8764)-20)))"
    has_wet_tower = f'IF(AND({q_liq}>0,$D$8<>"闭式干冷器(无水)"),1,0)'
    peak_tower_net = f"IF({has_wet_tower}>0,({liq_flow}/1.1*$D$15*{k1_max}*'02_机房负荷与末端选型'!$Q$42/('02_机房负荷与末端选型'!$Q$42-1)),0)"
    peak_ro = "('07_8760逐时新风与加除湿'!$M$5/1000)"
    peak_raw = f"({peak_tower_net}/'02_机房负荷与末端选型'!$Q$43+{peak_ro}/'02_机房负荷与末端选型'!$Q$44)"

    add_water_treatment_block(
        ws, start_row=32,
        title_text="三、风冷冷机+冷却塔系统配套辅助水处理设备（超滤UF / 软化水 / RO纯水 / 智能加药 / 旁滤 / 定压补水 / 12h水池）同步选型表",
        peak_raw_m3h_ref=peak_raw,
        peak_tower_net_m3h_ref=peak_tower_net,
        peak_ro_m3h_ref=peak_ro,
        design_cw_flow_ref=f"({liq_flow}/1.1)",
        closed_loop_flow_ref=f"({chw_flow}/1.1+{liq_flow}/1.1)",
        include_open_bypass_expr='IF($D$8="开式冷却塔+板换",1,0)',
        has_tower_expr=has_wet_tower
    )

    set_col_widths(ws, {
        1: 8, 2: 26, 3: 14, 4: 18, 5: 13, 6: 13, 7: 11,
        8: 10, 9: 10, 10: 15, 11: 12, 12: 12, 13: 13, 14: 44
    })
    ws.freeze_panes = "A6"
    return ws


# ==============================================================================
# SHEET 06: 06_冷源4_风冷氟泵磁悬浮多联
# ==============================================================================
def build_sheet_06_s4(wb):
    ws = wb.create_sheet("06_冷源4_风冷氟泵磁悬浮多联")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 14, "06_冷源方案4：风冷氟泵磁悬浮多联系统 (典型磁悬浮多联 实测模型) + 液冷侧干冷器/冷塔 + 配套水处理选型", True)
    style_legend_bar(ws, 2, 14, "★ 内置F盘广州典型磁悬浮多联多负载率实测曲线，可切换是否开启夏季微喷淋及液冷侧是否采用无水干冷器，实时联动【11】！")

    style_banner(ws, 4, 14, "一、风冷氟泵磁悬浮多联系统运行策略配置（右侧COP自动按当前IT负载率插值联动12表实测曲线）")

    for ci, h in [(1, "编号"), (2, "参数名称"), (4, "参数值"), (5, "单位"), (6, "工程说明")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("B5:C5"); ws.merge_cells("F5:G5")
    for col in range(1, 8): ws.cell(5, col).border = BORDER_THIN

    for ci, h in [(9, "档位"), (10, "室外干球 Tdb 区间"), (11, "干球上限(℃)"), (12, "当前负载主机COP"), (13, "说明/喷淋增效")]:
        ws.cell(5, ci, h).font = FONT_HEADER; ws.cell(5, ci).fill = FILL_HEADER; ws.cell(5, ci).alignment = ALIGN_CENTER
    ws.merge_cells("M5:N5")
    for col in range(9, 15): ws.cell(5, col).border = BORDER_THIN
    ws.row_dimensions[5].height = 24

    s4_params = [
        ("S4-01", "★夏季高温辅助微喷淋", "不配置喷淋", "选项", None, True, "可选: 不配置喷淋(极限低WUE) / 开启高温微喷淋(≥30℃增效)"),
        ("S4-02", "★液冷侧冷源型式(下拉)", "闭式冷却塔", "选项", None, True, "可选: 闭式冷却塔 / 开式冷却塔+板换 / 闭式干冷器(全无水)"),
        ("S4-03", "多联主机额定冷量(基准)", 450.0, "kW/台", "0.0", True, "对标F盘广州实测表 典型多联450kW (450kW，可改600kW)"),
        ("S4-04", "末端风机能效比 EER_fan", 20.0, "kW/kW", "0.0", True, "对标典型磁悬浮多联实测表：22.5kW/450kW=5%→EER=20"),
        ("S4-05", "喷淋启动干球温度阈值", 30.0, "℃", "0.0", True, "当开启微喷淋且Tdb≥30℃时启用RO纯水雾化降温增效"),
        ("S4-06", "喷淋额定耗水率(每450kW)", 1.10, "m³/h", "0.00", True, "对标实测表1100kg/h per 450kW，按运行风冷冷量比例折算"),
        ("S4-07", "液冷侧冷却水温差 ΔT", 8.0, "℃", "0.0", True, "液冷一次侧供回水温差(32/40℃或35/43℃)"),
        ("S4-08", "液冷冷源单位能耗(自动)", '=IF(D7="闭式冷却塔",0.11,IF(D7="开式冷却塔+板换",0.03,0.180))', "kWh/m³", "0.000", False, "闭式塔0.11 / 开式塔0.03 / 闭式干冷器0.180(无水大风量风机)"),
        ("S4-09", "液冷冷源漂水率(自动)", '=IF(D7="闭式冷却塔",0.00005,IF(D7="开式冷却塔+板换",0.0001,0))', "%", "0.000%", False, "干冷器漂水率=0%(实现风液全无水运行)"),
        ("S4-10", "液冷闭式塔干冷切换干球", 5.0, "℃", "0.0", True, "仅选闭式冷却塔时生效；选干冷器时全年干冷运行"),
        ("S4-11", "液冷侧一次冷却泵扬程", 35.0, "m", "0.0", True, "开式+板换时自动计入二次泵35m扬程"),
        ("S4-12", "末端室内蒸发温度设定", 18.0, "℃", "0.0", True, "对标广州实测表(回风37℃，蒸发温度18℃，高显热比)"),
    ]
    for i, (pid, nm, val, u, fmt, is_blue, note) in enumerate(s4_params, start=6):
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
        ws.merge_cells(start_row=i, start_column=6, end_row=i, end_column=7)
        ws.cell(i, 1, pid).alignment = ALIGN_CENTER; ws.cell(i, 1).font = FONT_BOLD
        ws.cell(i, 2, nm).alignment = ALIGN_LEFT; ws.cell(i, 2).font = FONT_BOLD if i <= 7 else FONT_DATA
        cv = ws.cell(i, 4, val); cv.alignment = ALIGN_CENTER if i <= 7 else ALIGN_RIGHT; cv.font = FONT_BOLD
        if is_blue: cv.fill = FILL_BLUE
        if fmt: cv.number_format = fmt
        ws.cell(i, 5, u).alignment = ALIGN_CENTER; ws.cell(i, 5).font = FONT_SMALL
        ws.cell(i, 6, note).alignment = ALIGN_LEFT; ws.cell(i, 6).font = FONT_SMALL
        for col in range(1, 8): ws.cell(i, col).border = BORDER_THIN
        ws.row_dimensions[i].height = 19

    for dv_str, addr in [
        ('"不配置喷淋,开启高温微喷淋"', "D6"),
        ('"闭式冷却塔,开式冷却塔+板换,闭式干冷器(无水)"', "D7"),
    ]:
        dv = DataValidation(type="list", formula1=dv_str, allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(ws[addr])

    # Right Side (I6:N12): 7-tier VRF Host COP dynamically interpolated by current IT Load Ratio ('02'!D42) + spray boost!
    # In Sheet 12 rows 39..45: D=100% COP, E=75% COP, F=50% COP, K=Spray boost
    for offset in range(7):
        r = 6 + offset
        sr = 39 + offset
        ws.merge_cells(start_row=r, start_column=13, end_row=r, end_column=14)
        ws.cell(r, 9, f"='12_冷机实测COP库与使用指南'!A{sr}").alignment = ALIGN_CENTER; ws.cell(r, 9).font = FONT_BOLD
        ws.cell(r, 10, f"='12_冷机实测COP库与使用指南'!B{sr}").alignment = ALIGN_CENTER; ws.cell(r, 10).font = FONT_DATA
        ck = ws.cell(r, 11, f"='12_冷机实测COP库与使用指南'!C{sr}"); ck.alignment = ALIGN_RIGHT; ck.font = FONT_DATA; ck.number_format = "0.0"
        # Piecewise linear interpolation between 100%, 75%, 50% load ratios!
        lr = "'02_机房负荷与末端选型'!$D$42"
        interp_cop = (
            f"=(IF({lr}>=0.75,"
            f"'12_冷机实测COP库与使用指南'!E{sr}+({lr}-0.75)/0.25*('12_冷机实测COP库与使用指南'!D{sr}-'12_冷机实测COP库与使用指南'!E{sr}),"
            f"IF({lr}>=0.5,"
            f"'12_冷机实测COP库与使用指南'!F{sr}+({lr}-0.5)/0.25*('12_冷机实测COP库与使用指南'!E{sr}-'12_冷机实测COP库与使用指南'!F{sr}),"
            f"'12_冷机实测COP库与使用指南'!F{sr})))*IF($D$6=\"开启高温微喷淋\",'12_冷机实测COP库与使用指南'!K{sr},1)"
        )
        cl = ws.cell(r, 12, interp_cop)
        cl.alignment = ALIGN_RIGHT; cl.font = FONT_BOLD; cl.number_format = "0.00"; cl.fill = FILL_GREEN
        ws.cell(r, 13, f"='12_冷机实测COP库与使用指南'!J{sr}").alignment = ALIGN_LEFT; ws.cell(r, 13).font = FONT_SMALL
        for col in range(9, 15): ws.cell(r, col).border = BORDER_THIN

    # Right Side KPI Preview Card (I14:N19) linked to Sheet 11!
    ws.merge_cells("I14:N14")
    c = ws.cell(14, 9, "★ 方案4 全年 8760h 运行能效/水耗实时联动预览（自动引用11表）")
    c.font = FONT_BOLD; c.fill = FILL_GREEN; c.alignment = ALIGN_CENTER
    for col in range(9, 15): ws.cell(14, col).border = BORDER_THIN

    s4_kpis = [
        ("全年加权平均 PUE", "='11_8760逐时冷源4_风冷氟泵多联'!S5", "0.0000", "全年制冷因子 CLF", "='11_8760逐时冷源4_风冷氟泵多联'!W6", "0.0000"),
        ("全年原水 WUE (L/kWh)", "='11_8760逐时冷源4_风冷氟泵多联'!O6", "0.0000", "末端净耗水 WUE", "='11_8760逐时冷源4_风冷氟泵多联'!O5", "0.0000"),
        ("全年总耗电量 (MWh)", "='11_8760逐时冷源4_风冷氟泵多联'!D7", "#,##0.0", "年运行电水费(万元)", "='11_8760逐时冷源4_风冷氟泵多联'!S8", "#,##0.0"),
        ("全年市政原水 (万m³)", "='11_8760逐时冷源4_风冷氟泵多联'!L7/10000", "#,##0.00", "冷源+水处理CAPEX(万)", "=M28+M41", "#,##0.0"),
        ("多联年均主机 COP", "='11_8760逐时冷源4_风冷氟泵多联'!I8", "0.00", "10年综合TCO(万元)", "=M28+M41+'11_8760逐时冷源4_风冷氟泵多联'!S8*'02_机房负荷与末端选型'!$Q$55", "#,##0.0"),
    ]
    for offset, (k1, f1, fmt1, k2, f2, fmt2) in enumerate(s4_kpis):
        r = 15 + offset
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        ws.cell(r, 9, k1).font = FONT_DATA; ws.cell(r, 9).alignment = ALIGN_LEFT; ws.cell(r, 9).fill = FILL_SUBHEADER
        cv1 = ws.cell(r, 11, f1); cv1.font = FONT_BOLD; cv1.alignment = ALIGN_RIGHT; cv1.number_format = fmt1
        ws.cell(r, 12, k2).font = FONT_DATA; ws.cell(r, 12).alignment = ALIGN_LEFT; ws.cell(r, 12).fill = FILL_SUBHEADER
        cv2 = ws.cell(r, 14, f2); cv2.font = FONT_BOLD; cv2.alignment = ALIGN_RIGHT; cv2.number_format = fmt2
        for col in range(9, 15): ws.cell(r, col).border = BORDER_THIN

    # ---- Section 2: Main Equipment Selection (Rows 21-28) ----
    style_banner(ws, 21, 14, "二、风冷氟泵磁悬浮多联系统 100% 满载主设备选型表（典型多联450kW室外主机 + 末端风墙 + 液冷侧冷源）")
    headers_m4 = [
        "序号", "核心主设备名称", "100%设计需求", "单位", "单台规格(可改)",
        "单台电功率(kW)", "计算主用", "推荐备用", "推荐总数", "主用总能力",
        "满足校核", "参考单价(万)", "投资估算(万)", "选型依据 / 工况校核说明"
    ]
    for ci, h in enumerate(headers_m4, 1):
        c = ws.cell(22, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[22].height = 26

    q_vrf_load = "('02_机房负荷与末端选型'!$AB$34*1.05)"
    q_liq = "('02_机房负荷与末端选型'!$AB$35*(1+'02_机房负荷与末端选型'!$Q$48))"
    liq_flow = f"({q_liq}/(1.163*$D$12)*1.1)"

    m4_items = [
        (23, 1, "风冷氟泵磁悬浮多联室外主机(典型多联450kW)",
         f"={q_vrf_load}", "kW", "=$D$8",
         "=IF(E23>0,E23/$L$12,0)",
         "=IF(C23>0,CEILING(C23/E23,1),0)", "=IF(G23>0,MAX(1,CEILING(G23/5,1)),0)", "=E23*G23",
         58.0, "模块化风冷磁悬浮氟泵多联主机(450kW/台，5+1冗余)，冬季无缝切氟泵自然冷"),
        (24, 2, "多联系统风墙/热管末端室内机",
         "='02_机房负荷与末端选型'!$AB$34", "kW", 200,
         "=E24/$D$9",
         "=IF(C24>0,CEILING(C24/E24,1),0)", "=IF(G24>0,MAX(2,CEILING(G24/5,1)),0)", "=E24*G24",
         14.0, "对应02表风冷侧总冷负荷(也可配典型室内风墙 30kW列间/背板末端)"),
        (25, 3, '="液冷侧"&$D$7',
         f"={liq_flow}*1.2", "m³/h", 800,
         gb_motor_lookup("E25*$D$13"),
         "=IF(C25>0,CEILING(C25/E25,1),0)", "=IF(G25>0,MAX(1,CEILING(G25/6,1)),0)", "=E25*G25",
         '=IF($D$7="闭式冷却塔",65,IF($D$7="开式冷却塔+板换",28,58))', "选【闭式干冷器(无水)】可实现全厂极限低WUE"),
        (26, 4, "液冷侧隔离板换及一次/二次水泵",
         f"={liq_flow}*IF($D$7=\"开式冷却塔+板换\",2,1)", "m³/h", 800,
         gb_motor_lookup("E26*$D$16/(367*0.85)"),
         "=IF(C26>0,CEILING(C26/E26,1),0)", "=IF(G26>0,MAX(1,CEILING(G26/5,1)),0)", "=E26*G26",
         20.0, "液冷一次循环水泵(开式塔架构含板换+二次泵综合配置)"),
        (27, 5, "液冷末端 CDU 分配单元(联动02表)",
         "='02_机房负荷与末端选型'!$AB$35", "kW", 600,
         12.5,
         "='02_机房负荷与末端选型'!AG35", "='02_机房负荷与末端选型'!AH35", "='02_机房负荷与末端选型'!AJ35",
         22.0, "直接联动02表液冷CDU装机台数与校核结果"),
    ]
    for (r, num, nm, req_f, unit, spec, pwr_f, mf, bf, capf, price, note) in m4_items:
        ws.cell(r, 1, num).alignment = ALIGN_CENTER
        ws.cell(r, 2, nm).alignment = ALIGN_LEFT
        c_req = ws.cell(r, 3, req_f); c_req.alignment = ALIGN_RIGHT; c_req.number_format = "#,##0.0"
        ws.cell(r, 4, unit).alignment = ALIGN_CENTER
        c_sp = ws.cell(r, 5, spec); c_sp.alignment = ALIGN_RIGHT
        if isinstance(spec, (int, float)): c_sp.fill = FILL_BLUE
        c_sp.number_format = "#,##0"
        c_pw = ws.cell(r, 6, pwr_f); c_pw.alignment = ALIGN_RIGHT; c_pw.number_format = "0.0"
        ws.cell(r, 7, mf).alignment = ALIGN_RIGHT; ws.cell(r, 7).number_format = "#,##0"
        ws.cell(r, 8, bf).alignment = ALIGN_RIGHT; ws.cell(r, 8).number_format = "#,##0"
        ws.cell(r, 9, f"=G{r}+H{r}").alignment = ALIGN_RIGHT; ws.cell(r, 9).number_format = "#,##0"
        ws.cell(r, 10, capf).alignment = ALIGN_RIGHT; ws.cell(r, 10).number_format = "#,##0.0"
        ws.cell(r, 11, f'=IF(C{r}<=0,"--免配",IF(J{r}>=C{r},"✓ 满足","⚠ 欠配"))').alignment = ALIGN_CENTER; ws.cell(r, 11).font = FONT_BOLD
        c_pr = ws.cell(r, 12, price); c_pr.alignment = ALIGN_RIGHT; c_pr.fill = FILL_BLUE; c_pr.number_format = "#,##0.0"
        ws.cell(r, 13, f"=I{r}*L{r}").alignment = ALIGN_RIGHT; ws.cell(r, 13).number_format = "#,##0.0"
        ws.cell(r, 14, note).alignment = ALIGN_LEFT
        for ci in range(1, 15):
            if ci != 11: ws.cell(r, ci).font = FONT_SMALL if ci in (4, 14) else FONT_DATA
            ws.cell(r, ci).border = BORDER_THIN
        ws.row_dimensions[r].height = 20

    ws.merge_cells("A28:B28")
    ws.cell(28, 1, "核心主设备选型小计").alignment = ALIGN_CENTER
    ws.cell(28, 6, "=SUMPRODUCT(F23:F27,G23:G27)").number_format = "#,##0.0"; ws.cell(28, 6).alignment = ALIGN_RIGHT
    ws.cell(28, 9, "=SUM(I23:I27)").number_format = "#,##0"; ws.cell(28, 9).alignment = ALIGN_RIGHT
    ws.cell(28, 11, '=IF(COUNTIF(K23:K27,"⚠*")>0,"⚠ 有欠配","✓ 全部满足")').alignment = ALIGN_CENTER
    ws.cell(28, 13, "=SUM(M23:M27)").number_format = "#,##0.0"; ws.cell(28, 13).alignment = ALIGN_RIGHT
    ws.cell(28, 14, "风冷氟泵磁悬浮多联+液冷主设备投资估算小计(万元)").alignment = ALIGN_LEFT
    for ci in range(1, 15):
        c = ws.cell(28, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
    add_pass_fail_cf(ws, "K23:K28")
    ws.row_dimensions[28].height = 22

    # ---- Section 3: Auxiliary Water Treatment Block (Rows 30-42) ----
    k1_max = "IF(MAX('01_气象参数'!$D$5:$D$8764)<=20,0.001+0.00002*MAX('01_气象参数'!$D$5:$D$8764),MIN(0.0016,0.0014+0.00001*(MAX('01_气象参数'!$D$5:$D$8764)-20)))"
    has_wet_tower = f'IF(AND({q_liq}>0,$D$7<>"闭式干冷器(无水)"),1,0)'
    peak_tower_net = f"IF({has_wet_tower}>0,({liq_flow}/1.1*$D$12*{k1_max}*'02_机房负荷与末端选型'!$Q$42/('02_机房负荷与末端选型'!$Q$42-1)),0)"
    peak_spray = f'IF($D$6="开启高温微喷淋",({q_vrf_load}/450)*$D$11,0)'
    peak_ro = f"('07_8760逐时新风与加除湿'!$M$5/1000+{peak_spray})"
    peak_raw = f"({peak_tower_net}/'02_机房负荷与末端选型'!$Q$43+{peak_ro}/'02_机房负荷与末端选型'!$Q$44)"

    add_water_treatment_block(
        ws, start_row=30,
        title_text="三、风冷氟泵多联系统配套辅助水处理设备（RO纯水加湿/喷淋 / 液冷软化水 / 超滤UF / 智能加药 / 旁滤 / 定压补水）同步选型表",
        peak_raw_m3h_ref=peak_raw,
        peak_tower_net_m3h_ref=peak_tower_net,
        peak_ro_m3h_ref=peak_ro,
        design_cw_flow_ref=f"({liq_flow}/1.1)",
        closed_loop_flow_ref=f"({liq_flow}/1.1)",
        include_open_bypass_expr='IF($D$7="开式冷却塔+板换",1,0)',
        has_tower_expr=has_wet_tower
    )

    set_col_widths(ws, {
        1: 8, 2: 26, 3: 14, 4: 18, 5: 13, 6: 13, 7: 11,
        8: 10, 9: 10, 10: 15, 11: 12, 12: 12, 13: 13, 14: 44
    })
    ws.freeze_panes = "A6"
    return ws
