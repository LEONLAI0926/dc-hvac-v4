import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, Reference
from v3_styles import *

S01 = "'01_气象参数'"
S02 = "'02_机房负荷与末端选型'"
S03 = "'03_冷源1_风液同源系统'"
S04 = "'04_冷源2_离心冷机+板换+塔'"
S05 = "'05_冷源3_风冷冷机+冷却塔'"
S06 = "'06_冷源4_风冷氟泵磁悬浮多联'"
S07 = "'07_8760逐时新风与加除湿'"
S08 = "'08_8760逐时冷源1_风液同源'"
S09 = "'09_8760逐时冷源2_离心冷机'"
S10 = "'10_8760逐时冷源3_风冷冷机'"
S11 = "'11_8760逐时冷源4_风冷氟泵多联'"

def choose4(sel_cell, e1, e2, e3, e4):
    """Non-volatile scheme selector formula using IF."""
    return f'IF({sel_cell}="方案1：风液同源系统",{e1},IF({sel_cell}="方案2：离心冷机+板换+塔",{e2},IF({sel_cell}="方案3：风冷冷机+冷却塔",{e3},{e4})))'

def build_sheet_00_dashboard(wb):
    ws = wb.create_sheet("00_项目总览驾驶舱", 0)
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 15, "数据中心暖通负荷 · 末端选型校核 · 四大冷源(风液同源/离心/风冷/氟泵多联) · 8760逐时PUE/WUE/TCO 全耦合计算平台 V3", True)
    style_legend_bar(
        ws, 2, 15,
        f'="  城市："&{S01}!B3&" ("&{S01}!D3&"m) | 运行IT："&TEXT({S02}!D43,"#,##0")&" kW ("&TEXT({S02}!D42,"0%")&") | 液冷整柜IT占比："&TEXT({S02}!AB37,"0.0%")&" (散热占IT "&TEXT({S02}!AJ37,"0.0%")&") | 末端校核："&{S02}!AM38'
    )

    # ---- Section 1: 4 Cold Source Systems Side-by-Side Comparison Matrix (Rows 4-10) ----
    style_banner(ws, 4, 15, "一、四大冷源系统全维度 KPI 同台比选矩阵（四套 8760h 引擎全自动实时联动，无须手动切换即可横向比选）")

    comp_hdrs = [
        "冷源方案名称", "当前架构 / 水温工况", "★全年加权\nPUE", "夏/冬峰值\nPUE", "★全年制冷\n因子CLF",
        "★全年原水\nWUE(L/kWh)", "末端净水\nWUE", "全年总耗电\n(GWh/年)", "全年制冷电\n(GWh/年)",
        "全年原水\n(万m³/年)", "最大日原水\n(m³/d)", "年电+水费\n(万元/年)", "冷源+水处理\nCAPEX(万)",
        "★10年TCO\n(万元)", "自动评优标签"
    ]
    for ci, h in enumerate(comp_hdrs, 1):
        c = ws.cell(5, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[5].height = 30

    schemes = [
        (6, "方案1：风液同源系统",
         f'={S03}!D6&" (ΔT"&{S03}!D7&"℃)"',
         S08, f"={S03}!M28+{S03}!M41"),
        (7, "方案2：离心冷机+板换+塔",
         f'={S04}!D6&" "&{S04}!D7&" / "&{S04}!D8',
         S09, f"={S04}!M31+{S04}!M44"),
        (8, "方案3：风冷冷机+冷却塔",
         f'={S05}!D6&" "&{S05}!D7&" / "&{S05}!D8',
         S10, f"={S05}!M30+{S05}!M43"),
        (9, "方案4：风冷氟泵磁悬浮多联",
         f'="典型多联450kW("&{S06}!D6&") / "&{S06}!D7',
         S11, f"={S06}!M28+{S06}!M41"),
    ]
    for (r, sname, arch_f, hs, capex_f) in schemes:
        ws.cell(r, 1, sname).alignment = ALIGN_LEFT; ws.cell(r, 1).font = FONT_BOLD
        ws.cell(r, 2, arch_f).alignment = ALIGN_LEFT; ws.cell(r, 2).font = FONT_SMALL
        ws.cell(r, 3, f"={hs}!S5").number_format = "0.0000"
        ws.cell(r, 4, f'=TEXT({hs}!S6,"0.000")&" / "&TEXT({hs}!S7,"0.000")')
        ws.cell(r, 5, f"={hs}!W6").number_format = "0.0000"
        ws.cell(r, 6, f"={hs}!O6").number_format = "0.0000"
        ws.cell(r, 7, f"={hs}!O5").number_format = "0.0000"
        ws.cell(r, 8, f"={hs}!D7/1000").number_format = "#,##0.00"
        ws.cell(r, 9, f"={hs}!D6/1000").number_format = "#,##0.00"
        ws.cell(r, 10, f"={hs}!L7/10000").number_format = "#,##0.00"
        ws.cell(r, 11, f"={hs}!O7").number_format = "#,##0.0"
        ws.cell(r, 12, f"={hs}!S8").number_format = "#,##0.0"
        ws.cell(r, 13, capex_f).number_format = "#,##0.0"
        ws.cell(r, 14, f"=M{r}+L{r}*{S02}!$Q$55").number_format = "#,##0.0"
        # Auto-award tags (Lowest PUE / Lowest WUE / Lowest 10Y TCO)
        ws.cell(r, 15, (
            f'=TRIM(IF(C{r}=MIN($C$6:$C$9),"🏆最低PUE ","")'
            f'&IF(F{r}=MIN($F$6:$F$9),"💧最低WUE ","")'
            f'&IF(N{r}=MIN($N$6:$N$9),"💰最低TCO",""))'
        ))
        for ci in range(1, 16):
            c = ws.cell(r, ci)
            c.border = BORDER_THIN
            if ci in (3, 6, 14):
                c.font = FONT_BOLD; c.alignment = ALIGN_RIGHT; c.fill = FILL_GREEN
            elif ci in (4, 15):
                c.font = FONT_BOLD if ci == 15 else FONT_SMALL; c.alignment = ALIGN_CENTER
                if ci == 15: c.fill = FILL_SUBHEADER
            elif ci not in (1, 2):
                c.font = FONT_DATA; c.alignment = ALIGN_RIGHT
        ws.row_dimensions[r].height = 24

    # Row 10: Quick Insight / Best Summary Bar
    ws.merge_cells("A10:B10")
    ws.cell(10, 1, "★ 四方案最优指标极值").alignment = ALIGN_CENTER; ws.cell(10, 1).font = FONT_BOLD
    ws.cell(10, 3, "=MIN(C6:C9)").number_format = "0.0000"
    ws.cell(10, 4, '=TEXT(MAX(C6:C9)-MIN(C6:C9),"0.0000")&" 差值"').alignment = ALIGN_CENTER
    ws.cell(10, 5, "=MIN(E6:E9)").number_format = "0.0000"
    ws.cell(10, 6, "=MIN(F6:F9)").number_format = "0.0000"
    ws.cell(10, 7, "=MIN(G6:G9)").number_format = "0.0000"
    ws.cell(10, 8, "=MIN(H6:H9)").number_format = "#,##0.00"
    ws.cell(10, 9, "=MIN(I6:I9)").number_format = "#,##0.00"
    ws.cell(10, 10, "=MIN(J6:J9)").number_format = "#,##0.00"
    ws.cell(10, 11, "=MIN(K6:K9)").number_format = "#,##0.0"
    ws.cell(10, 12, "=MIN(L6:L9)").number_format = "#,##0.0"
    ws.cell(10, 13, "=MIN(M6:M9)").number_format = "#,##0.0"
    ws.cell(10, 14, "=MIN(N6:N9)").number_format = "#,##0.0"
    ws.cell(10, 15, '=INDEX(A6:A9,MATCH(MIN(N6:N9),N6:N9,0))').alignment = ALIGN_CENTER
    for ci in range(1, 16):
        c = ws.cell(10, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
        if ci not in (1, 2, 4, 15): c.alignment = ALIGN_RIGHT
    ws.row_dimensions[10].height = 22

    # ---- Section 2: Active Primary Scheme Detailed Breakdown (Rows 12-23) ----
    ws.merge_cells("A12:B12")
    ws.cell(12, 1, "二、主选方案深度拆解（下拉切换）：").font = FONT_SECTION; ws.cell(12, 1).fill = FILL_SECTION; ws.cell(12, 1).alignment = ALIGN_LEFT
    ws.merge_cells("C12:E12")
    sel_c = ws.cell(12, 3, "方案1：风液同源系统")
    sel_c.font = FONT_BOLD; sel_c.fill = FILL_BLUE; sel_c.alignment = ALIGN_CENTER
    ws.merge_cells("F12:O12")
    ws.cell(12, 6, "  ◀ 切换左侧下拉框，下方能耗拆解表、水耗拆解表与月度明细立即切换至所选冷源方案（不改变上方四方案同台比选）").font = FONT_SECTION
    ws.cell(12, 6).fill = FILL_SECTION; ws.cell(12, 6).alignment = ALIGN_LEFT
    for col in range(1, 16): ws.cell(12, col).border = BORDER_THIN
    ws.row_dimensions[12].height = 24

    dv_main = DataValidation(type="list", formula1='"方案1：风液同源系统,方案2：离心冷机+板换+塔,方案3：风冷冷机+冷却塔,方案4：风冷氟泵磁悬浮多联"', allow_blank=False)
    ws.add_data_validation(dv_main)
    dv_main.add(ws["C12"])

    # Left Table (A13:G23): 9-Item PUE Breakdown
    for ci, h in [(1, "主选方案能耗分项"), (3, "年耗电(MWh)"), (4, "平均功率(kW)"), (5, "占总电耗"), (6, "PUE贡献"), (7, "说明")]:
        c = ws.cell(13, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER
    ws.merge_cells("A13:B13")
    for col in range(1, 8): ws.cell(13, col).border = BORDER_THIN

    # Right Table (I13:O23): Water, Air Handling, Carbon & Economics Breakdown
    for ci, h in [(9, "水耗 / 新风 / 经济与碳排分项"), (12, "全年核算量"), (13, "单位"), (14, "占比 / 峰值"), (15, "WUE/指标说明")]:
        c = ws.cell(13, ci, h); c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER
    ws.merge_cells("I13:K13")
    for col in range(9, 16): ws.cell(13, col).border = BORDER_THIN
    ws.row_dimensions[13].height = 24

    SC = "$C$12"
    pue_rows = [
        (14, "1. IT设备总能耗", f"={S02}!D43*8760/1000", "主负载基准(运行IT×8760h)"),
        (15, "2. 冷源主机 / 压机", f"={choose4(SC, f'{S08}!L8771', f'{S09}!L8771', f'{S10}!L8771', f'{S11}!L8771')}/1000", "DX压机/离心冷机/风冷冷机/多联主机"),
        (16, "3. 机房空调末端风机", f"={choose4(SC, f'{S08}!M8771', f'{S09}!M8771', f'{S10}!M8771', f'{S11}!M8771')}/1000", "风墙/精密空调室内风机"),
        (17, "4. 冷却塔 / 干冷器", f"={choose4(SC, f'{S08}!N8771', f'{S09}!N8771', f'{S10}!N8771', f'{S11}!N8771')}/1000", "冷塔风机喷淋或干冷器风机"),
        (18, "5. 一次/二次/冷冻泵", f"={choose4(SC, f'{S08}!O8771', f'{S09}!O8771', f'{S10}!O8771', f'{S11}!O8771')}/1000", "含变频部分负载降扬程"),
        (19, "6. 液冷 CDU 循环泵", f"={choose4(SC, f'{S08}!P8771', f'{S09}!P8771', f'{S10}!P8771', f'{S11}!P8771')}/1000", "散热已闭环计入冷源排热"),
        (20, "7. 新风+恒湿+补水泵", f"={choose4(SC, f'{S08}!Q8771', f'{S09}!Q8771', f'{S10}!Q8771', f'{S11}!Q8771')}/1000", "含严寒防冻预热与水处理泵"),
        (21, "8. 配电+照明动力(PLF+OLF)", f"={choose4(SC, f'{S08}!S8771', f'{S09}!S8771', f'{S10}!S8771', f'{S11}!S8771')}/1000", "空载固定+负载耦合损耗"),
        (22, "★ 合计 / 全年加权PUE", "=SUM(C14:C21)", "全耦合 8760h 真实加权 PUE"),
    ]
    for (r, lbl, ef, note) in pue_rows:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 1, lbl).alignment = ALIGN_LEFT
        ws.cell(r, 3, ef).number_format = "#,##0.0"
        ws.cell(r, 4, f"=C{r}*1000/8760").number_format = "#,##0.0"
        ws.cell(r, 5, f"=IFERROR(C{r}/$C$22,0)").number_format = "0.0%"
        ws.cell(r, 6, f"=IFERROR(C{r}/$C$14,0)").number_format = "0.0000"
        ws.cell(r, 7, note).alignment = ALIGN_LEFT
        for col in range(1, 8):
            c = ws.cell(r, col)
            c.border = BORDER_TOTAL if r == 22 else BORDER_THIN
            c.font = FONT_BOLD if r == 22 else (FONT_SMALL if col == 7 else FONT_DATA)
            if r == 22: c.fill = FILL_TOTAL
            if col in (3, 4, 5, 6): c.alignment = ALIGN_RIGHT
        ws.row_dimensions[r].height = 19

    wue_rows = [
        (14, "1. 全年末端净耗水合计", f"={choose4(SC, f'{S08}!L5', f'{S09}!L5', f'{S10}!L5', f'{S11}!L5')}", "m³/年", "#,##0.0",
         f"=IFERROR(L14/$L$16,0)", "0.0%", f"=IFERROR(L14/$C$14,0)", "0.0000"),
        (15, "2. 分质水处理自耗水(UF/软化/RO)", f"={choose4(SC, f'{S08}!L6', f'{S09}!L6', f'{S10}!L6', f'{S11}!L6')}", "m³/年", "#,##0.0",
         f"=IFERROR(L15/$L$16,0)", "0.0%", f"=IFERROR(L15/$C$14,0)", "0.0000"),
        (16, "★ 3. 全年市政原水总耗水 / WUE", f"={choose4(SC, f'{S08}!L7', f'{S09}!L7', f'{S10}!L7', f'{S11}!L7')}", "m³/年", "#,##0.0",
         "=IF(L16>0,1,0)", "0.0%", f"=IFERROR(L16/$C$14,0)", "0.0000"),
        (17, "4. 最大时 / 最大日市政原水", f"={choose4(SC, f'{S08}!L8', f'{S09}!L8', f'{S10}!L8', f'{S11}!L8')}", "m³/h", "#,##0.00",
         f'="日峰"&TEXT({choose4(SC, f"{S08}!O7", f"{S09}!O7", f"{S10}!O7", f"{S11}!O7")},"#,##0")&"m³"', "@",
         f'="12h池"&TEXT({choose4(SC, f"{S08}!O8", f"{S09}!O8", f"{S10}!O8", f"{S11}!O8")},"#,##0")&"m³"', "@"),
        (18, "5. 全年新风总风量 / 设计新风", f"={S07}!D5", "万m³/年", "#,##0.0",
         f'={S07}!S8&" m³/h"', "@", f'="新风电"&TEXT({S07}!S5/1000,"#,##0")&"MWh"', "@"),
        (19, "6. 全年除湿总量 / 峰值除湿", f"=({S07}!M8771+{S07}!R8771)/1000", "t/年", "#,##0.0",
         f'="峰"&TEXT({S07}!M6,"0.0")&"kg/h"', "@", f'="加湿"&TEXT({S07}!P8771/1000,"#,##0")&"t/年"', "@"),
        (20, "7. 主选方案年运行电费+水费", f"={choose4(SC, f'{S08}!S8', f'{S09}!S8', f'{S10}!S8', f'{S11}!S8')}", "万元/年", "#,##0.0",
         f'="电价"&{S02}!Q52&"元"', "@", f'="水价"&{S02}!Q53&"元"', "@"),
        (21, "8. 主选方案冷源+水处理 CAPEX", f"={choose4(SC, 'M6', 'M7', 'M8', 'M9')}", "万元", "#,##0.0",
         f'="10年TCO"', "@", f"={choose4(SC, 'N6', 'N7', 'N8', 'N9')}", "#,##0.0"),
        (22, "★ 9. 主选方案全年碳排放量", f"={choose4(SC, f'{S08}!W8', f'{S09}!W8', f'{S10}!W8', f'{S11}!W8')}", "tCO₂/年", "#,##0.0",
         f'="因子"&{S02}!Q54', "@", f"=IFERROR(L22/$C$14,0)", "0.000"),
    ]
    for (r, lbl, vf, unit, vfmt, pf, pfmt, wf, wfmt) in wue_rows:
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
        ws.cell(r, 9, lbl).alignment = ALIGN_LEFT
        cv = ws.cell(r, 12, vf); cv.alignment = ALIGN_RIGHT; cv.number_format = vfmt
        cu = ws.cell(r, 13, unit); cu.alignment = ALIGN_CENTER
        cp = ws.cell(r, 14, pf); cp.alignment = ALIGN_RIGHT if pfmt != "@" else ALIGN_CENTER; cp.number_format = pfmt
        cw = ws.cell(r, 15, wf); cw.alignment = ALIGN_RIGHT if wfmt != "@" else ALIGN_CENTER; cw.number_format = wfmt
        for col in range(9, 16):
            c = ws.cell(r, col)
            c.border = BORDER_TOTAL if r == 22 else BORDER_THIN
            c.font = FONT_BOLD if r in (16, 22) else (FONT_SMALL if col == 13 else FONT_DATA)
            if r in (16, 22): c.fill = FILL_TOTAL if r == 22 else FILL_GREEN

    # ---- Section 3: Monthly 1~12 Comparison of All 4 Schemes (Rows 24-38) ----
    style_banner(ws, 24, 15, "三、1~12 月四大冷源系统月度 PUE 与 WUE 全耦合对比汇总表（无填充 = 自动 8760h 月度聚合）")
    m_hdrs = [
        "月份", "平均干球\n(℃)", "平均湿球\n(℃)", "月IT耗电\n(MWh)",
        "方案1\n月PUE", "方案2\n月PUE", "方案3\n月PUE", "方案4\n月PUE",
        "方案1\n月WUE", "方案2\n月WUE", "方案3\n月WUE", "方案4\n月WUE",
        "主选方案\n月总电(MWh)", "主选方案\n月原水(m³)", "月度最优\nPUE方案"
    ]
    for ci, h in enumerate(m_hdrs, 1):
        c = ws.cell(25, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[25].height = 28

    for m in range(1, 13):
        r = 25 + m
        ws.cell(r, 1, m).alignment = ALIGN_CENTER
        ws.cell(r, 2, f"=AVERAGEIFS({S08}!$E$11:$E$8770,{S08}!$C$11:$C$8770,A{r})").number_format = "0.0"
        ws.cell(r, 3, f"=AVERAGEIFS({S08}!$F$11:$F$8770,{S08}!$C$11:$C$8770,A{r})").number_format = "0.0"
        # Monthly IT MWh = hours in month * running IT / 1000
        ws.cell(r, 4, f"=COUNTIF({S08}!$C$11:$C$8770,A{r})*{S02}!$D$43/1000").number_format = "#,##0.0"
        # Monthly PUE for all 4 schemes
        for ci, hs in [(5, S08), (6, S09), (7, S10), (8, S11)]:
            ws.cell(r, ci, f"=IF(D{r}>0,SUMIFS({hs}!$T$11:$T$8770,{hs}!$C$11:$C$8770,A{r})/(D{r}*1000),0)").number_format = "0.0000"
        # Monthly Raw WUE for all 4 schemes
        for ci, hs in [(9, S08), (10, S09), (11, S10), (12, S11)]:
            ws.cell(r, ci, f"=IF(D{r}>0,SUMIFS({hs}!$W$11:$W$8770,{hs}!$C$11:$C$8770,A{r})/D{r},0)").number_format = "0.0000"
        # Active scheme monthly total MWh & raw water m3
        ws.cell(r, 13, f"={choose4(SC, f'SUMIFS({S08}!$T$11:$T$8770,{S08}!$C$11:$C$8770,A{r})', f'SUMIFS({S09}!$T$11:$T$8770,{S09}!$C$11:$C$8770,A{r})', f'SUMIFS({S10}!$T$11:$T$8770,{S10}!$C$11:$C$8770,A{r})', f'SUMIFS({S11}!$T$11:$T$8770,{S11}!$C$11:$C$8770,A{r})')}/1000").number_format = "#,##0.0"
        ws.cell(r, 14, f"={choose4(SC, f'SUMIFS({S08}!$W$11:$W$8770,{S08}!$C$11:$C$8770,A{r})', f'SUMIFS({S09}!$W$11:$W$8770,{S09}!$C$11:$C$8770,A{r})', f'SUMIFS({S10}!$W$11:$W$8770,{S10}!$C$11:$C$8770,A{r})', f'SUMIFS({S11}!$W$11:$W$8770,{S11}!$C$11:$C$8770,A{r})')}").number_format = "#,##0.0"
        ws.cell(r, 15, f'=INDEX({{"方案1：风液同源","方案2：离心冷机","方案3：风冷冷机","方案4：氟泵多联"}},1,MATCH(MIN(E{r}:H{r}),E{r}:H{r},0))').alignment = ALIGN_CENTER
        for ci in range(1, 16):
            c = ws.cell(r, ci); c.border = BORDER_THIN; c.font = FONT_DATA
            if ci not in (1, 15): c.alignment = ALIGN_RIGHT
        ws.row_dimensions[r].height = 19

    # Row 38: Annual Summary Row
    ws.cell(38, 1, "全年加权").alignment = ALIGN_CENTER
    ws.cell(38, 2, f"=AVERAGE({S08}!E11:E8770)").number_format = "0.0"
    ws.cell(38, 3, f"=AVERAGE({S08}!F11:F8770)").number_format = "0.0"
    ws.cell(38, 4, "=SUM(D26:D37)").number_format = "#,##0.0"
    ws.cell(38, 5, "=C6").number_format = "0.0000"
    ws.cell(38, 6, "=C7").number_format = "0.0000"
    ws.cell(38, 7, "=C8").number_format = "0.0000"
    ws.cell(38, 8, "=C9").number_format = "0.0000"
    ws.cell(38, 9, "=F6").number_format = "0.0000"
    ws.cell(38, 10, "=F7").number_format = "0.0000"
    ws.cell(38, 11, "=F8").number_format = "0.0000"
    ws.cell(38, 12, "=F9").number_format = "0.0000"
    ws.cell(38, 13, "=SUM(M26:M37)").number_format = "#,##0.0"
    ws.cell(38, 14, "=SUM(N26:N37)").number_format = "#,##0.0"
    ws.cell(38, 15, '=INDEX(A6:A9,MATCH(MIN(C6:C9),C6:C9,0))').alignment = ALIGN_CENTER
    for ci in range(1, 16):
        c = ws.cell(38, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
        if ci not in (1, 15): c.alignment = ALIGN_RIGHT
    ws.row_dimensions[38].height = 22

    # ---- Section 4: Native Excel Charts (Rows 40-58) ----
    style_banner(ws, 40, 15, "四、四大冷源系统能效 (PUE)、水耗 (WUE)、10年经济性 (TCO) 及月度趋势可视化看板")

    # Chart 1: 4 Schemes Annual PUE Comparison Bar Chart
    ch1 = BarChart()
    ch1.type = "col"
    ch1.style = 10
    ch1.title = "四大冷源方案全年加权 PUE 对比"
    ch1.y_axis.title = "全年 PUE"
    ch1.y_axis.scaling.min = 1.0
    data1 = Reference(ws, min_col=3, min_row=5, max_row=9)
    cats1 = Reference(ws, min_col=1, min_row=6, max_row=9)
    ch1.add_data(data1, titles_from_data=True)
    ch1.set_categories(cats1)
    ch1.legend = None
    ch1.width = 14
    ch1.height = 9
    ws.add_chart(ch1, "A42")

    # Chart 2: 4 Schemes Annual Raw WUE Comparison Bar Chart
    ch2 = BarChart()
    ch2.type = "col"
    ch2.style = 11
    ch2.title = "四大冷源方案全年原水 WUE 对比 (L/kWh)"
    ch2.y_axis.title = "WUE (L/kWh)"
    data2 = Reference(ws, min_col=6, min_row=5, max_row=9)
    ch2.add_data(data2, titles_from_data=True)
    ch2.set_categories(cats1)
    ch2.legend = None
    ch2.width = 14
    ch2.height = 9
    ws.add_chart(ch2, "F42")

    # Chart 3: Monthly PUE Trend Line Chart (All 4 Schemes, Months 1-12)
    ch3 = LineChart()
    ch3.style = 12
    ch3.title = "1~12 月四大冷源系统月度 PUE 曲线趋势对比"
    ch3.y_axis.title = "月度 PUE"
    ch3.x_axis.title = "月份"
    data3 = Reference(ws, min_col=5, max_col=8, min_row=25, max_row=37)
    cats3 = Reference(ws, min_col=1, min_row=26, max_row=37)
    ch3.add_data(data3, titles_from_data=True)
    ch3.set_categories(cats3)
    ch3.width = 16
    ch3.height = 9
    ws.add_chart(ch3, "K42")

    set_col_widths(ws, {
        1: 22, 2: 26, 3: 12, 4: 13, 5: 11, 6: 12, 7: 11,
        8: 12, 9: 12, 10: 12, 11: 12, 12: 12, 13: 13, 14: 13, 15: 22
    })
    ws.freeze_panes = "A6"
    return ws
