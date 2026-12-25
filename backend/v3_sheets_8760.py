import openpyxl
from openpyxl.utils import get_column_letter
from v3_styles import *

S01 = "'01_气象参数'"
S02 = "'02_机房负荷与末端选型'"
S03 = "'03_冷源1_风液同源系统'"
S04 = "'04_冷源2_离心冷机+板换+塔'"
S05 = "'05_冷源3_风冷冷机+冷却塔'"
S06 = "'06_冷源4_风冷氟泵磁悬浮多联'"
S07 = "'07_8760逐时新风与加除湿'"

# ==============================================================================
# SHEET 01: 01_气象参数 (Copy 8760h TMY weather data from V2)
# ==============================================================================
def build_sheet_01_weather(wb, v2_path):
    ws = wb.create_sheet("01_气象参数")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 9, "01_气象参数 — 典型气象年 8760 小时逐时气象输入表（浅黄底直接输入城市/海拔并粘贴新城市8760h气象数据）", True)
    style_legend_bar(ws, 2, 9, "替换范围：B3(城市)、D3(海拔m) 与 A5:I8764(8760h气象数据)")

    # Row 3 meta & physical validation
    v2_wb = openpyxl.load_workbook(v2_path, data_only=True, read_only=True)
    v2_ws = v2_wb["01_气象参数"]
    city = v2_ws["B3"].value or "广州/东莞"
    alt = v2_ws["D3"].value if v2_ws["D3"].value is not None else 15

    meta_cells = [
        (1, "气象城市", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (2, city, FILL_YELLOW, FONT_BOLD, ALIGN_CENTER),
        (3, "海拔高度(m)", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (4, alt, FILL_YELLOW, FONT_BOLD, ALIGN_RIGHT),
        (5, "有效行数", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (6, "=COUNT(D5:D8764)", FILL_WHITE, FONT_BOLD, ALIGN_RIGHT),
        (7, "干/湿球最高(℃)", FILL_HEADER, FONT_BOLD, ALIGN_CENTER),
        (8, '=TEXT(MAX(D5:D8764),"0.0")&" / "&TEXT(MAX(G5:G8764),"0.0")', FILL_WHITE, FONT_BOLD, ALIGN_CENTER),
        (9, '=IF(F3<>8760,"⚠行数≠8760，请检查",IF(ABS(F5-(622*(E5/100)*(0.61078*EXP(17.27*D5/(D5+237.3)))/((101.325*(1-0.0000225577*D3)^5.25588)-(E5/100)*(0.61078*EXP(17.27*D5/(D5+237.3))))))>2.5,"⚠含湿量F列与温湿度不匹配！","✓ 8760h及温湿焓物理校验通过"))', FILL_GREEN, FONT_OK, ALIGN_CENTER),
    ]
    for ci, val, fl, fn, al in meta_cells:
        c = ws.cell(3, ci, val)
        c.fill = fl; c.font = fn; c.alignment = al; c.border = BORDER_THIN
    ws.row_dimensions[3].height = 22

    hdrs = [
        "日期\n(yyyy-mm-dd)", "时刻\n(0~23或1~24)", "小时序号\n(1~8760)",
        "干球温度\n(℃)", "相对湿度\n(%)", "含湿量\n(g/kg)",
        "湿球温度\n(℃)", "露点温度\n(℃)", "空气焓值\n(kJ/kg)"
    ]
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(4, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[4].height = 28

    # Stream 8760 rows efficiently
    row_num = 5
    for row_vals in v2_ws.iter_rows(min_row=5, max_row=8764, min_col=1, max_col=9, values_only=True):
        for ci, val in enumerate(row_vals, 1):
            c = ws.cell(row_num, ci, val)
            if ci == 1:
                c.number_format = "YYYY-MM-DD"
            elif ci in (2, 3):
                c.number_format = "0"
            elif ci == 6:
                c.number_format = "0.00"
            else:
                c.number_format = "0.0"
        row_num += 1
    v2_wb.close()

    set_col_widths(ws, {1: 14, 2: 12, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 30})
    ws.freeze_panes = "A5"
    return ws


# ==============================================================================
# SHEET 07: 07_8760逐时新风与加除湿
# ==============================================================================
def build_sheet_07_fresh_air(wb):
    ws = wb.create_sheet("07_8760逐时新风与加除湿")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, 20, "07_8760逐时新风与加除湿（V3） — 含夏季预冷除湿、冬季严寒防冻预热、海拔密度修正及恒湿机仿真（四冷源共用）", True)
    style_legend_bar(ws, 2, 20, "本页全自动联动【01_气象参数】与【02_机房负荷与末端选型】，输出逐时新风/恒湿电耗与加湿水/冷凝水供08~11引用！")
    style_banner(ws, 3, 20, "一、新风与恒湿机系统全年汇总指标（无填充 = 自动公式）")

    # Summary Block (Rows 5-8), keeping exact V2 coordinates (D5:D8, I5:I8, M5:M8, S5:S8)
    sum_layout = [
        (5, "全年总新风量(万m³)", "=SUM(I11:I8770)/10000", "#,##0.0",
            "新风预冷/预热(h)", '=COUNTIF(J11:J8770,"降温除湿")&"/"&COUNTIF(J11:J8770,"防冻预热")', "@",
            "最大小时加湿量(kg/h)", "=MAX(P11:P8770)", "#,##0.0",
            "新风系统年耗电(kWh)", "=SUM(N11:N8770)", "#,##0.0"),
        (6, "新风预除湿总量(t/年)", "=SUM(M11:M8770)/1000", "#,##0.0",
            "恒湿机加湿小时(h)", '=COUNTIF(O11:O8770,"加湿工况")', "#,##0",
            "最大小时除湿量(kg/h)", "=MAX(R11:R8770)", "#,##0.0",
            "恒湿机系统年耗电(kWh)", "=SUM(T11:T8770)", "#,##0.0"),
        (7, "恒湿机年加湿总量(t/年)", "=SUM(P11:P8770)/1000", "#,##0.0",
            "恒湿机除湿小时(h)", '=COUNTIF(O11:O8770,"除湿工况")', "#,##0",
            "全年凝结水总产量(t/年)", "=SUM(S11:S8770)", "#,##0.0",
            "新风+恒湿合计CLF", f"=IFERROR((SUM(N11:N8770)+SUM(T11:T8770))/({S02}!$D$43*8760),0)", "0.0000"),
        (8, "恒湿机年除湿总量(t/年)", "=SUM(R11:R8770)/1000", "#,##0.0",
            "冬季新风预热电耗(kWh)", "=SUM(L11:L8770)", "#,##0.0",
            "可回收凝结水总量(m³)", f"=SUM(S11:S8770)*{S02}!$Q$45", "#,##0.0",
            "设计新风总风量(m³/h)", f"={S02}!$X$27", "#,##0"),
    ]
    for (r, l1, f1, fmt1, l2, f2, fmt2, l3, f3, fmt3, l4, f4, fmt4) in sum_layout:
        for sc, ec in [(1, 3), (4, 5), (6, 8), (9, 10), (11, 12), (14, 17), (19, 20)]:
            ws.merge_cells(start_row=r, start_column=sc, end_row=r, end_column=ec)
        for col, txt in [(1, l1), (6, l2), (11, l3), (14, l4)]:
            c = ws.cell(r, col, txt); c.font = FONT_DATA; c.fill = FILL_SUBHEADER; c.alignment = ALIGN_LEFT
        for col, frm, fmt in [(4, f1, fmt1), (9, f2, fmt2), (13, f3, fmt3), (19, f4, fmt4)]:
            c = ws.cell(r, col, frm); c.font = FONT_BOLD; c.alignment = ALIGN_RIGHT; c.number_format = fmt
        for col in range(1, 21):
            ws.cell(r, col).border = BORDER_THIN
        ws.row_dimensions[r].height = 20

    hdrs = [
        "序号", "日期", "月份", "时刻", "室外干球\n(℃)", "室外含湿量\n(g/kg)", "室外焓值\n(kJ/kg)", "进房新风含湿\n(g/kg)",
        "逐时新风量\n(m³/h)", "新风机\n运行工况", "新风预冷量\n(kW)", "防冻预热量\n(kW)", "新风预除湿量\n(kg/h)", "新风机总功耗\n(kW)",
        "恒湿机\n运行工况", "逐时加湿量\n(kg/h)", "逐时加湿水量\n(m³/h)", "逐时除湿量\n(kg/h)", "合计凝结水\n(m³/h)", "恒湿机功耗\n(kW)"
    ]
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(10, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[10].height = 28

    # 8760 rows: 11..8770
    for idx in range(8760):
        r = 11 + idx
        wr = 5 + idx
        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, f"={S01}!A{wr}").number_format = "YYYY-MM-DD"
        ws.cell(r, 3, f"=MONTH(B{r})")
        ws.cell(r, 4, f"={S01}!B{wr}")
        ws.cell(r, 5, f"={S01}!D{wr}").number_format = "0.0"
        ws.cell(r, 6, f"={S01}!F{wr}").number_format = "0.00"
        ws.cell(r, 7, f"={S01}!I{wr}").number_format = "0.0"
        ws.cell(r, 8, f'=IF(J{r}="降温除湿",MIN(F{r},{S02}!$D$50),F{r})').number_format = "0.00"
        ws.cell(r, 9, f"={S02}!$X$27*{S02}!$D$45").number_format = "#,##0"
        ws.cell(r, 10, f'=IF(I{r}=0,"停机",IF(AND(E{r}>{S02}!$D$48,G{r}>{S02}!$D$49),"降温除湿",IF(E{r}<{S02}!$D$52,"防冻预热","常规通风")))')
        ws.cell(r, 11, f'=IF(J{r}="降温除湿",I{r}*{S02}!$D$57/3600*(G{r}-{S02}!$D$49),0)').number_format = "0.0"
        ws.cell(r, 12, f'=IF(J{r}="防冻预热",I{r}*{S02}!$D$57*1.005/3600*({S02}!$D$52-E{r}),0)').number_format = "0.0"
        ws.cell(r, 13, f"=MAX(0,(F{r}-H{r})*{S02}!$D$57*I{r}/1000)").number_format = "0.0"
        ws.cell(r, 14, f"=IF(I{r}=0,0,I{r}*{S02}!$D$46/(3600*{S02}!$D$47*1000)+K{r}/{S02}!$D$51+L{r})").number_format = "0.00"
        ws.cell(r, 15, f'=IF(I{r}=0,"停机",IF(H{r}<{S02}!$D$53,"加湿工况",IF(H{r}>{S02}!$D$54,"除湿工况","死区待机")))')
        ws.cell(r, 16, f'=IF(O{r}="加湿工况",({S02}!$D$53-H{r})*{S02}!$D$57*I{r}/1000,0)').number_format = "0.0"
        ws.cell(r, 17, f"=P{r}/1000").number_format = "0.000"
        ws.cell(r, 18, f'=IF(O{r}="除湿工况",(H{r}-{S02}!$D$54)*{S02}!$D$57*I{r}/1000+{S02}!$G$27*0.167,0)').number_format = "0.0"
        ws.cell(r, 19, f"=(M{r}+R{r})/1000").number_format = "0.000"
        ws.cell(r, 20, f'=IF(I{r}=0,0,IF(O{r}="加湿工况",P{r}*{S02}!$D$55+{S02}!$AG$32*{S02}!$Q$47,IF(O{r}="除湿工况",R{r}*{S02}!$D$56+{S02}!$AG$32*{S02}!$Q$47,{S02}!$AG$32*{S02}!$Q$47*0.3)))').number_format = "0.00"

    # Total Row 8771
    ws.cell(8771, 1, "合计")
    for ci in (9, 11, 12, 13, 14, 16, 17, 18, 19, 20):
        col_l = get_column_letter(ci)
        c = ws.cell(8771, ci, f"=SUM({col_l}11:{col_l}8770)")
        c.number_format = "#,##0.0"
    for ci in range(1, 21):
        c = ws.cell(8771, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL

    set_col_widths(ws, {i: 11 for i in range(1, 21)})
    ws.column_dimensions["B"].width = 12
    ws.freeze_panes = "E11"
    return ws


# ==============================================================================
# HELPER: Unified Header & Summary Block for 08 / 09 / 10 / 11
# ==============================================================================
def init_cold_source_8760_sheet(ws, title, subtitle, mode1_lbl, mode1_f, mode2_lbl, mode2_f, feat_lbl, feat_f, col_headers):
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 26, title, True)
    style_legend_bar(ws, 2, 26, subtitle)
    style_banner(ws, 3, 26, "一、全年 PUE / WUE / CLF / 耗水耗电 / 碳排及经济性核心指标总览（全自动公式联动）")

    # 6 non-overlapping KPI blocks across A..Z:
    # Block 1: A:C -> D | Block 2: E:H -> I | Block 3: J:K -> L | Block 4: M:N -> O | Block 5: P:R -> S | Block 6: T:V -> W | X:Z -> note
    rows_meta = [
        (5, "全年IT总耗电(MWh)", f"={S02}!$D$43*8760/1000", "#,##0.0",
            "主机+末端CLF", f"=IFERROR((SUM(L11:L8770)+SUM(M11:M8770))/({S02}!$D$43*8760),0)", "0.0000",
            "末端净耗水(m³)", "=SUM(V11:V8770)", "#,##0.0",
            "★净耗水WUE", f"=IFERROR(L5*1000/({S02}!$D$43*8760),0)", "0.0000",
            "★全年加权PUE", f"=IFERROR(SUM(T11:T8770)/({S02}!$D$43*8760),0)", "0.0000",
            "塔+泵+CDU CLF", f"=IFERROR((SUM(N11:N8770)+SUM(O11:O8770)+SUM(P11:P8770))/({S02}!$D$43*8760),0)", "0.0000"),
        (6, "全年制冷总耗电(MWh)", "=SUM(R11:R8770)/1000", "#,##0.0",
            mode1_lbl, mode1_f, "#,##0",
            "水处理自耗(m³)", "=SUM(W11:W8770)-SUM(V11:V8770)", "#,##0.0",
            "★原水WUE", f"=IFERROR(L7*1000/({S02}!$D$43*8760),0)", "0.0000",
            "最高逐时PUE(夏)", "=MAX(U11:U8770)", "0.0000",
            "★全年总CLF", f"=IFERROR(SUM(R11:R8770)/({S02}!$D$43*8760),0)", "0.0000"),
        (7, "全年总耗电量(MWh)", "=SUM(T11:T8770)/1000", "#,##0.0",
            mode2_lbl, mode2_f, "#,##0",
            "市政原水(m³)", "=SUM(W11:W8770)", "#,##0.0",
            "最大日原水(m³/d)", "=MAX(Y11:Y8770)", "#,##0.0",
            "最低逐时PUE(冬)", "=MIN(U11:U8770)", "0.0000",
            "等效PLF+OLF", f"=IFERROR(SUM(S11:S8770)/({S02}!$D$43*8760),0)", "0.0000"),
        (8, "年均总运行功率(kW)", "=AVERAGE(T11:T8770)", "#,##0.0",
            feat_lbl, feat_f, "#,##0.00",
            "最大时原水(m³/h)", "=MAX(W11:W8770)", "#,##0.00",
            "运行12h原水池", f"=L8*{S02}!$Q$57", "#,##0.0",
            "★年电+水费(万)", f"=(D7*1000*{S02}!$Q$52+L7*{S02}!$Q$53)/10000", "#,##0.0",
            "年碳排(tCO₂)", f"=D7*{S02}!$Q$54", "#,##0.0"),
    ]

    for (r, l1, f1, fmt1, l2, f2, fmt2, l3, f3, fmt3, l4, f4, fmt4, l5, f5, fmt5, l6, f6, fmt6) in rows_meta:
        for sc, ec in [(1, 3), (5, 8), (10, 11), (13, 14), (16, 18), (20, 22), (24, 26)]:
            ws.merge_cells(start_row=r, start_column=sc, end_row=r, end_column=ec)
        for col, txt in [(1, l1), (5, l2), (10, l3), (13, l4), (16, l5), (20, l6)]:
            c = ws.cell(r, col, txt); c.font = FONT_DATA; c.fill = FILL_SUBHEADER; c.alignment = ALIGN_LEFT
        for col, frm, fmt in [(4, f1, fmt1), (9, f2, fmt2), (12, f3, fmt3), (15, f4, fmt4), (19, f5, fmt5), (23, f6, fmt6)]:
            c = ws.cell(r, col, frm); c.font = FONT_BOLD; c.alignment = ALIGN_RIGHT; c.number_format = fmt
            if (r == 5 and col == 19) or (r == 6 and col == 15) or (r == 6 and col == 23):
                c.fill = FILL_GREEN
        ws.cell(r, 24, ["电耗按8760h积分", "分质水处理联动", "动态围护+部分负载", "实时联动00驾驶舱"][r - 5]).font = FONT_SMALL
        ws.cell(r, 24).alignment = ALIGN_CENTER
        for col in range(1, 27):
            ws.cell(r, col).border = BORDER_THIN
        ws.row_dimensions[r].height = 20

    for ci, h in enumerate(col_headers, 1):
        c = ws.cell(10, ci, h)
        c.font = FONT_HEADER; c.fill = FILL_HEADER; c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    ws.row_dimensions[10].height = 30

def finalize_8760_total_row(ws):
    ws.cell(8771, 1, "全年合计/均")
    for ci in (5, 6, 10, 11, 21, 24):
        col_l = get_column_letter(ci)
        c = ws.cell(8771, ci, f"=AVERAGE({col_l}11:{col_l}8770)")
        c.number_format = "0.0000" if ci in (21, 24) else "0.00"
    for ci in (7, 8, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22, 23, 26):
        col_l = get_column_letter(ci)
        c = ws.cell(8771, ci, f"=SUM({col_l}11:{col_l}8770)")
        c.number_format = "#,##0.0"
    ws.cell(8771, 25, "=MAX(Y11:Y8770)").number_format = "#,##0.0"
    for ci in range(1, 27):
        c = ws.cell(8771, ci); c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
    set_col_widths(ws, {i: 11 for i in range(1, 27)})
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["I"].width = 12
    ws.freeze_panes = "E11"


# ==============================================================================
# SHEET 08: 08_8760逐时冷源1_风液同源
# ==============================================================================
def build_sheet_08_s1_hourly(wb):
    ws = wb.create_sheet("08_8760逐时冷源1_风液同源")
    hdrs = [
        "序号", "日期", "月份", "时刻", "室外干球\n(℃)", "室外湿球\n(℃)", "动态围护+配电\n冷负荷(kW)", "风冷侧净冷\n负荷(kW)",
        "冷塔运行\n模式", "末端冷却供水\nTcw(℃)", "水冷DX\n逐时COP", "水冷DX压机\n功耗(kW)", "水冷DX风机\n功耗(kW)",
        "冷却塔风机\n喷淋(kW)", "一/二次冷却\n水泵(kW)", "液冷CDU\n功耗(kW)", "新风+恒湿+\n补水泵(kW)",
        "制冷系统\n总功耗(kW)", "PLF+OLF\n(kW)", "数据中心\n总功耗(kW)", "逐时 PUE",
        "末端净耗水\n(m³/h)", "市政原水\n(m³/h)", "逐时原水WUE\n(L/kWh)", "当日累计原水\n(m³/d)", "冷塔总排热\n(kW)"
    ]
    init_cold_source_8760_sheet(
        ws,
        "08_8760逐时冷源1：风液同源系统 — 闭式塔直供 / 开式塔+板换 闭合热平衡、逐时WUE与PUE仿真",
        "全自动联动【01】【02】【03_冷源1】【07】，切换03表闭式塔/开式+板换架构后8760h瞬时重算！",
        "湿运行小时数(h)", '=COUNTIF(I11:I8770,"湿运行")',
        "干冷运行小时(h)", '=COUNTIF(I11:I8770,"干冷运行")',
        "夏季峰值排热(kW)", "=MAX(Z11:Z8770)",
        hdrs
    )

    for idx in range(8760):
        r = 11 + idx
        wr = 5 + idx
        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, f"={S01}!A{wr}").number_format = "YYYY-MM-DD"
        ws.cell(r, 3, f"=MONTH(B{r})")
        ws.cell(r, 4, f"={S01}!B{wr}")
        ws.cell(r, 5, f"={S01}!D{wr}").number_format = "0.0"
        ws.cell(r, 6, f"={S01}!G{wr}").number_format = "0.0"
        # G: Dynamic envelope + electrical load
        ws.cell(r, 7, f"=IF({S02}!$D$43=0,0,({S02}!$T$27+{S02}!$H$38)*MAX(-0.5,MIN(1.2,(E{r}-25)/10))+{S02}!$U$27+{S02}!$G$38+{S02}!$I$38*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42))").number_format = "0.0"
        # H: Wind-cooled net cooling load
        ws.cell(r, 8, f"=IF({S02}!$D$43=0,0,MAX(0,{S02}!$S$27*{S02}!$D$42+G{r}+{S07}!T{r}))").number_format = "0.0"
        # I: Closed tower dry/wet mode (Open tower always wet)
        ws.cell(r, 9, f'=IF(AND({S03}!$D$6="闭式冷却塔直供",E{r}<={S03}!$D$11,E{r}+{S03}!$D$12<={S03}!$D$13),"干冷运行","湿运行")')
        # J: Secondary cooling water supply temp to DX & CDU (includes HX approach D9 if open+HX)
        ws.cell(r, 10, f'=IF(I{r}="干冷运行",MAX({S03}!$D$10,E{r}+{S03}!$D$12),MAX({S03}!$D$10,F{r}+{S03}!$D$8+{S03}!$D$9))').number_format = "0.0"
        # K: Water-cooled DX 6-tier COP lookup from 03!K6:L11
        ws.cell(r, 11, f"=IF(J{r}<{S03}!$K$6,{S03}!$L$6,IF(J{r}<{S03}!$K$7,{S03}!$L$7,IF(J{r}<{S03}!$K$8,{S03}!$L$8,IF(J{r}<{S03}!$K$9,{S03}!$L$9,IF(J{r}<{S03}!$K$10,{S03}!$L$10,{S03}!$L$11)))))").number_format = "0.0"
        # L: DX compressor power
        ws.cell(r, 12, f"=H{r}/K{r}").number_format = "0.0"
        # M: DX indoor fan power
        ws.cell(r, 13, f"=H{r}/{S03}!$D$19").number_format = "0.0"
        # P: Liquid CDU pump power
        ws.cell(r, 16, f"={S02}!$R$27*{S02}!$D$42*{S02}!$Q$48").number_format = "0.0"
        # Z: Closed-loop total heat rejection to cooling tower (includes primary+secondary pump heat!)
        # Effective total pump head = D16 (closed) or D16+32 (open+HX)
        ws.cell(r, 26, f'=IF({S02}!$D$43=0,0,({S02}!$R$27*{S02}!$D$42+P{r}+H{r}+L{r}+M{r})/(1-(({S03}!$D$16+IF({S03}!$D$6="闭式冷却塔直供",0,32))*(0.3+0.7*{S02}!$D$42))/(1.163*{S03}!$D$7*367*{S03}!$D$17)))').number_format = "0.0"
        # N: Cooling tower fan/spray power (with low-temp VFD turndown)
        flow_expr = f"(Z{r}/(1.163*{S03}!$D$7))"
        ws.cell(r, 14, f'=IF(I{r}="干冷运行",{flow_expr}*{S03}!$D$15*MIN(1,MAX(0.25,1-0.03*({S03}!$D$10-(E{r}+{S03}!$D$12)))),{flow_expr}*{S03}!$D$14*MIN(1,MAX(0.35,1-0.03*({S03}!$D$10-(F{r}+{S03}!$D$8)))))').number_format = "0.0"
        # O: Primary (+ Secondary if open+HX) cooling pump power
        ws.cell(r, 15, f'={flow_expr}*({S03}!$D$16+IF({S03}!$D$6="闭式冷却塔直供",0,32))*(0.3+0.7*{S02}!$D$42)/(367*{S03}!$D$17)').number_format = "0.0"
        # V: Net water consumption (E + D + B + humidification - condensate credit)
        k1 = f"IF(E{r}<=0,0.001,IF(E{r}<=20,0.001+0.00002*E{r},IF(E{r}<=40,0.0014+0.00001*(E{r}-20),0.0016)))"
        evap = f"({k1}*Z{r}/1.163)"
        drift = f"({flow_expr}*{S03}!$D$18)"
        tower_edb = f"IF(I{r}=\"干冷运行\",0,MAX({evap}+{drift},{evap}*{S02}!$Q$42/({S02}!$Q$42-1)))"
        cond_cr = f"({S07}!S{r}*{S02}!$Q$45)"
        ws.cell(r, 22, f"=MAX(0,{tower_edb}-{cond_cr})+{S07}!Q{r}").number_format = "0.00"
        # W: Municipal raw water consumption (Split-quality: Tower Softener G02 + Humid RO G03)
        ws.cell(r, 23, f"=MAX(0,{tower_edb}-{cond_cr})/{S02}!$Q$43+{S07}!Q{r}/{S02}!$Q$44").number_format = "0.00"
        # Q: Fresh air + humidifier + water treatment/makeup pump power
        ws.cell(r, 17, f"={S07}!N{r}+{S07}!T{r}+W{r}*{S02}!$Q$46").number_format = "0.0"
        # R: Total cooling power
        ws.cell(r, 18, f"=SUM(L{r}:Q{r})").number_format = "0.0"
        # S: PLF + OLF
        ws.cell(r, 19, f"=IF({S02}!$D$43=0,0,{S02}!$Q$27*{S02}!$Q$49*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42)+{S02}!$Q$27*{S02}!$Q$51*(0.5+0.5*{S02}!$D$42))").number_format = "0.0"
        # T: Total DC Power
        ws.cell(r, 20, f"={S02}!$D$43+R{r}+S{r}").number_format = "0.0"
        # U: Hourly PUE
        ws.cell(r, 21, f"=IF({S02}!$D$43>0,T{r}/{S02}!$D$43,0)").number_format = "0.0000"
        # X: Hourly raw WUE
        ws.cell(r, 24, f"=IF({S02}!$D$43>0,W{r}*1000/{S02}!$D$43,0)").number_format = "0.0000"
        # Y: Daily cumulative raw water
        if idx == 0:
            ws.cell(r, 25, f"=W{r}").number_format = "0.0"
        else:
            ws.cell(r, 25, f"=IF(OR(B{r}<>B{r-1},MOD(A{r}-1,24)=0),W{r},Y{r-1}+W{r})").number_format = "0.0"

    finalize_8760_total_row(ws)
    return ws


# ==============================================================================
# SHEET 09: 09_8760逐时冷源2_离心冷机
# ==============================================================================
def build_sheet_09_s2_hourly(wb):
    ws = wb.create_sheet("09_8760逐时冷源2_离心冷机")
    hdrs = [
        "序号", "日期", "月份", "时刻", "室外干球\n(℃)", "室外湿球\n(℃)", "动态围护+配电\n冷负荷(kW)", "冷冻水侧\n总冷负荷(kW)",
        "冷源三工况\n模式", "进冷机冷却水\nCEFT(℃)", "离心冷机\n逐时COP", "离心冷机\n功耗(kW)", "冷冻水风墙\n风机(kW)",
        "冷却塔风机\n喷淋(kW)", "冷冻+冷却+\n液冷泵(kW)", "液冷CDU\n功耗(kW)", "新风+恒湿+\n补水泵(kW)",
        "制冷系统\n总功耗(kW)", "PLF+OLF\n(kW)", "数据中心\n总功耗(kW)", "逐时 PUE",
        "末端净耗水\n(m³/h)", "市政原水\n(m³/h)", "逐时原水WUE\n(L/kWh)", "当日累计原水\n(m³/d)", "冷塔总排热\n(kW)"
    ]
    init_cold_source_8760_sheet(
        ws,
        "09_8760逐时冷源2：离心/磁悬浮冷水机组 + 板换 + 冷却塔 — 多温度工况三模式(自然冷/混合/机械)逐时PUE与WUE仿真",
        "全自动联动【01】【02】【04_冷源2】【07】，切换04表冷机类型/水温工况(7/12~27/37℃)/塔型后8760h瞬时重算！",
        "全自然冷小时(h)", '=COUNTIF(I11:I8770,"完全自然冷")',
        "部分自然冷(h)", '=COUNTIF(I11:I8770,"部分自然冷")',
        "冷机年均COP", '=IFERROR(AVERAGEIF(K11:K8770,">0"),0)',
        hdrs
    )

    for idx in range(8760):
        r = 11 + idx
        wr = 5 + idx
        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, f"={S01}!A{wr}").number_format = "YYYY-MM-DD"
        ws.cell(r, 3, f"=MONTH(B{r})")
        ws.cell(r, 4, f"={S01}!B{wr}")
        ws.cell(r, 5, f"={S01}!D{wr}").number_format = "0.0"
        ws.cell(r, 6, f"={S01}!G{wr}").number_format = "0.0"
        # G: Dynamic envelope + electrical load
        ws.cell(r, 7, f"=IF({S02}!$D$43=0,0,({S02}!$T$27+{S02}!$H$38)*MAX(-0.5,MIN(1.2,(E{r}-25)/10))+{S02}!$U$27+{S02}!$G$38+{S02}!$I$38*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42))").number_format = "0.0"
        # M: Wind-cooled chilled-water fan wall power
        air_net = f"MAX(0,{S02}!$S$27*{S02}!$D$42+G{r}+{S07}!T{r})"
        ws.cell(r, 13, f"=IF({S02}!$D$43=0,0,{air_net}/{S04}!$D$17)").number_format = "0.0"
        # P: Liquid CDU pump power
        ws.cell(r, 16, f"={S02}!$R$27*{S02}!$D$42*{S02}!$Q$48").number_format = "0.0"
        # H: Total Chilled-Water Load (Wind net + fan heat + [Liquid if unified mode])
        ws.cell(r, 8, f'=IF({S02}!$D$43=0,0,{air_net}+M{r}+IF({S04}!$D$9="由冷机统一供冷",{S02}!$R$27*{S02}!$D$42+P{r},0))').number_format = "0.0"
        # J: Cooling Tower Supply Temp (CEFT) = MAX(10, Twb + Approach D13)
        ws.cell(r, 10, f"=MAX(10,F{r}+{S04}!$D$13)").number_format = "0.0"
        # I: 3-Mode Switching based on Selected Chilled-Water Supply(D10) & Return(D11) & HX Approach(D12)
        ws.cell(r, 9, f'=IF(J{r}<={S04}!$D$10-{S04}!$D$12,"完全自然冷",IF(J{r}<{S04}!$D$11-{S04}!$D$12,"部分自然冷","纯机械制冷"))')
        # Chiller fraction beta_ch: 0 in Free Cooling, (J + D12 - D10)/(D11 - D10) in Hybrid, 1 in Mechanical
        beta = f'IF(I{r}="完全自然冷",0,IF(I{r}="部分自然冷",MAX(0.05,MIN(1,(J{r}+{S04}!$D$12-{S04}!$D$10)/({S04}!$D$11-{S04}!$D$10))),1))'
        # K: Chiller active COP (lookup 04!L6:L11 by CEFT J, plus partial-load COP boost when beta < 0.8 or IT load < 0.8!)
        base_cop = f"IF(J{r}<={S04}!$K$6,{S04}!$L$6,IF(J{r}<={S04}!$K$7,{S04}!$L$7,IF(J{r}<={S04}!$K$8,{S04}!$L$8,IF(J{r}<={S04}!$K$9,{S04}!$L$9,IF(J{r}<={S04}!$K$10,{S04}!$L$10,{S04}!$L$11)))))"
        # Partial-load boost factor: reaches D19 (e.g. 1.38 for maglev) around 50% load, 1.0 at 100% load
        pl_ratio = f"({beta}*{S02}!$D$42)"
        pl_boost = f"(1+({S04}!$D$19-1)*MAX(0,1-ABS({pl_ratio}-0.55)/0.45))"
        ws.cell(r, 11, f'=IF(I{r}="完全自然冷",0,{base_cop}*{pl_boost})').number_format = "0.00"
        # L: Chiller Compressor Power
        ws.cell(r, 12, f'=IF(K{r}>0,H{r}*{beta}/K{r},0)').number_format = "0.0"
        # Z: Total Heat Rejection to Cooling Towers (Chilled load + Chiller power + Independent Liquid IT+CDU + Pump heat ~4%)
        q_liq_ind = f'IF({S04}!$D$9="独立冷塔直供液冷",{S02}!$R$27*{S02}!$D$42+P{r},0)'
        ws.cell(r, 26, f"=IF({S02}!$D$43=0,0,(H{r}+L{r}+{q_liq_ind})*1.035)").number_format = "0.0"
        # Flows: Chilled flow = H / (1.163*(D11-D10)), Chiller CW flow = (H+L)*1.02/(1.163*D14), Liq CW flow = q_liq_ind*1.02/(1.163*8)
        f_chw = f"(H{r}/(1.163*({S04}!$D$11-{S04}!$D$10)))"
        f_cw_ch = f"((H{r}+L{r})*1.02/(1.163*{S04}!$D$14))"
        f_cw_liq = f"({q_liq_ind}*1.02/(1.163*8))"
        # N: Cooling Tower Fan/Spray Power (Chiller tower + Independent Liquid tower)
        ws.cell(r, 14, f"=({f_cw_ch}*{S04}!$D$15+{f_cw_liq}*0.11)*MIN(1,MAX(0.35,1-0.025*(15-F{r})))").number_format = "0.0"
        # O: Chilled Pump (36m) + Chiller Cooling Pump (32m) + Liquid Cooling Pump (35m) with VFD part-load head reduction
        pl_p = f"(0.3+0.7*{S02}!$D$42)"
        ws.cell(r, 15, f"=({f_chw}*{S04}!$D$16+{f_cw_ch}*32+{f_cw_liq}*35)*{pl_p}/(367*0.85)").number_format = "0.0"
        # V & W: Water consumption (Evap + Drift + Blowdown + Humid - Condensate)
        k1 = f"IF(E{r}<=0,0.001,IF(E{r}<=20,0.001+0.00002*E{r},IF(E{r}<=40,0.0014+0.00001*(E{r}-20),0.0016)))"
        evap = f"({k1}*Z{r}/1.163)"
        drift = f"({f_cw_ch}*{S04}!$D$18+{f_cw_liq}*0.00005)"
        tower_edb = f"MAX({evap}+{drift},{evap}*{S02}!$Q$42/({S02}!$Q$42-1))"
        cond_cr = f"({S07}!S{r}*{S02}!$Q$45)"
        ws.cell(r, 22, f"=MAX(0,{tower_edb}-{cond_cr})+{S07}!Q{r}").number_format = "0.00"
        ws.cell(r, 23, f"=MAX(0,{tower_edb}-{cond_cr})/{S02}!$Q$43+{S07}!Q{r}/{S02}!$Q$44").number_format = "0.00"
        # Q: Fresh air + Hum + Water pump
        ws.cell(r, 17, f"={S07}!N{r}+{S07}!T{r}+W{r}*{S02}!$Q$46").number_format = "0.0"
        # R, S, T, U, X, Y
        ws.cell(r, 18, f"=SUM(L{r}:Q{r})").number_format = "0.0"
        ws.cell(r, 19, f"=IF({S02}!$D$43=0,0,{S02}!$Q$27*{S02}!$Q$49*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42)+{S02}!$Q$27*{S02}!$Q$51*(0.5+0.5*{S02}!$D$42))").number_format = "0.0"
        ws.cell(r, 20, f"={S02}!$D$43+R{r}+S{r}").number_format = "0.0"
        ws.cell(r, 21, f"=IF({S02}!$D$43>0,T{r}/{S02}!$D$43,0)").number_format = "0.0000"
        ws.cell(r, 24, f"=IF({S02}!$D$43>0,W{r}*1000/{S02}!$D$43,0)").number_format = "0.0000"
        if idx == 0:
            ws.cell(r, 25, f"=W{r}").number_format = "0.0"
        else:
            ws.cell(r, 25, f"=IF(OR(B{r}<>B{r-1},MOD(A{r}-1,24)=0),W{r},Y{r-1}+W{r})").number_format = "0.0"

    finalize_8760_total_row(ws)
    return ws


# ==============================================================================
# SHEET 10: 10_8760逐时冷源3_风冷冷机
# ==============================================================================
def build_sheet_10_s3_hourly(wb):
    ws = wb.create_sheet("10_8760逐时冷源3_风冷冷机")
    hdrs = [
        "序号", "日期", "月份", "时刻", "室外干球\n(℃)", "室外湿球\n(℃)", "动态围护+配电\n冷负荷(kW)", "风冷冷机\n冷冻负荷(kW)",
        "风冷冷机\n运行模式", "环境干球\nTdb(℃)", "风冷冷机\n逐时EER", "风冷冷机\n功耗(kW)", "冷冻水风墙\n风机(kW)",
        "液冷塔/干冷\n功耗(kW)", "冷冻+液冷\n水泵(kW)", "液冷CDU\n功耗(kW)", "新风+恒湿+\n补水泵(kW)",
        "制冷系统\n总功耗(kW)", "PLF+OLF\n(kW)", "数据中心\n总功耗(kW)", "逐时 PUE",
        "末端净耗水\n(m³/h)", "市政原水\n(m³/h)", "逐时原水WUE\n(L/kWh)", "当日累计原水\n(m³/d)", "液冷湿塔排热\n(kW)"
    ]
    init_cold_source_8760_sheet(
        ws,
        "10_8760逐时冷源3：风冷冷水机组 + 液冷侧冷却塔 — 多温度工况自然冷/混合/机械逐时PUE与WUE仿真",
        "全自动联动【01】【02】【05_冷源3】【07】，切换05表风冷冷机类型/水温工况/液冷塔型(含无水干冷器)瞬时重算！",
        "全自然冷小时(h)", '=COUNTIF(I11:I8770,"完全自然冷")',
        "部分自然冷(h)", '=COUNTIF(I11:I8770,"部分自然冷")',
        "风冷冷机年均EER", '=IFERROR(AVERAGEIF(K11:K8770,">0"),0)',
        hdrs
    )

    for idx in range(8760):
        r = 11 + idx
        wr = 5 + idx
        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, f"={S01}!A{wr}").number_format = "YYYY-MM-DD"
        ws.cell(r, 3, f"=MONTH(B{r})")
        ws.cell(r, 4, f"={S01}!B{wr}")
        ws.cell(r, 5, f"={S01}!D{wr}").number_format = "0.0"
        ws.cell(r, 6, f"={S01}!G{wr}").number_format = "0.0"
        # G: Dynamic envelope + electrical load
        ws.cell(r, 7, f"=IF({S02}!$D$43=0,0,({S02}!$T$27+{S02}!$H$38)*MAX(-0.5,MIN(1.2,(E{r}-25)/10))+{S02}!$U$27+{S02}!$G$38+{S02}!$I$38*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42))").number_format = "0.0"
        air_net = f"MAX(0,{S02}!$S$27*{S02}!$D$42+G{r}+{S07}!T{r})"
        ws.cell(r, 13, f"=IF({S02}!$D$43=0,0,{air_net}/{S05}!$D$14)").number_format = "0.0"
        ws.cell(r, 16, f"={S02}!$R$27*{S02}!$D$42*{S02}!$Q$48").number_format = "0.0"
        ws.cell(r, 8, f"=IF({S02}!$D$43=0,0,{air_net}+M{r})").number_format = "0.0"
        ws.cell(r, 10, f"=E{r}").number_format = "0.0"
        # I: Air-Cooled Free Cooling / Hybrid / Mechanical based on Tdb vs Chw Supply(D9) & Return(D10) - dT_fc(D11)
        ws.cell(r, 9, f'=IF(E{r}<={S05}!$D$9-{S05}!$D$11,"完全自然冷",IF(E{r}<{S05}!$D$10-{S05}!$D$11,"部分自然冷","纯机械制冷"))')
        beta = f'IF(I{r}="完全自然冷",0,IF(I{r}="部分自然冷",MAX(0.05,MIN(1,(E{r}+{S05}!$D$11-{S05}!$D$9)/({S05}!$D$10-{S05}!$D$9))),1))'
        # K: Air-cooled chiller active EER lookup from 05!L6:L11
        base_eer = f"IF(E{r}<={S05}!$K$6,{S05}!$L$6,IF(E{r}<={S05}!$K$7,{S05}!$L$7,IF(E{r}<={S05}!$K$8,{S05}!$L$8,IF(E{r}<={S05}!$K$9,{S05}!$L$9,IF(E{r}<={S05}!$K$10,{S05}!$L$10,{S05}!$L$11)))))"
        # Effective hourly EER (free cooling uses D12=26)
        ws.cell(r, 11, f'=IF(I{r}="完全自然冷",{S05}!$D$12,IF(I{r}="部分自然冷",1/({beta}/{base_eer}+(1-{beta})/{S05}!$D$12),{base_eer}))').number_format = "0.00"
        # L: Air-cooled chiller power
        ws.cell(r, 12, f"=IF(K{r}>0,H{r}/K{r},0)").number_format = "0.0"
        # Liquid-side heat rejection & wet status
        q_liq_tot = f"(({S02}!$R$27*{S02}!$D$42+P{r})*1.03)"
        f_liq = f"({q_liq_tot}/(1.163*{S05}!$D$15))"
        f_chw = f"(H{r}/(1.163*({S05}!$D$10-{S05}!$D$9)))"
        # Z: Liquid-side WET tower heat rejection (0 if 闭式干冷器 or closed tower in dry mode E<=D18)
        is_liq_wet = f'AND({S02}!$R$27>0,{S05}!$D$8<>"闭式干冷器(无水)",NOT(AND({S05}!$D$8="闭式冷却塔",E{r}<={S05}!$D$18)))'
        ws.cell(r, 26, f"=IF({is_liq_wet},{q_liq_tot},0)").number_format = "0.0"
        # N: Liquid tower / dry cooler fan power
        ws.cell(r, 14, f"={f_liq}*{S05}!$D$16*MIN(1,MAX(0.30,1-0.025*(15-F{r})))").number_format = "0.0"
        # O: Chilled pump (D13) + Liquid pump (D19, ×2 if open+HX)
        pl_p = f"(0.3+0.7*{S02}!$D$42)"
        ws.cell(r, 15, f'=({f_chw}*{S05}!$D$13+{f_liq}*{S05}!$D$19*IF({S05}!$D$8="开式冷却塔+板换",2,1))*{pl_p}/(367*0.85)').number_format = "0.0"
        # V & W: Water consumption (ONLY liquid wet tower + humidification! Wind side is 100% air-cooled!)
        k1 = f"IF(E{r}<=0,0.001,IF(E{r}<=20,0.001+0.00002*E{r},IF(E{r}<=40,0.0014+0.00001*(E{r}-20),0.0016)))"
        evap = f"({k1}*Z{r}/1.163)"
        drift = f"IF(Z{r}>0,{f_liq}*{S05}!$D$17,0)"
        tower_edb = f"IF(Z{r}>0,MAX({evap}+{drift},{evap}*{S02}!$Q$42/({S02}!$Q$42-1)),0)"
        cond_cr = f"({S07}!S{r}*{S02}!$Q$45)"
        ws.cell(r, 22, f"=MAX(0,{tower_edb}-{cond_cr})+{S07}!Q{r}").number_format = "0.00"
        ws.cell(r, 23, f"=MAX(0,{tower_edb}-{cond_cr})/{S02}!$Q$43+{S07}!Q{r}/{S02}!$Q$44").number_format = "0.00"
        ws.cell(r, 17, f"={S07}!N{r}+{S07}!T{r}+W{r}*{S02}!$Q$46").number_format = "0.0"
        ws.cell(r, 18, f"=SUM(L{r}:Q{r})").number_format = "0.0"
        ws.cell(r, 19, f"=IF({S02}!$D$43=0,0,{S02}!$Q$27*{S02}!$Q$49*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42)+{S02}!$Q$27*{S02}!$Q$51*(0.5+0.5*{S02}!$D$42))").number_format = "0.0"
        ws.cell(r, 20, f"={S02}!$D$43+R{r}+S{r}").number_format = "0.0"
        ws.cell(r, 21, f"=IF({S02}!$D$43>0,T{r}/{S02}!$D$43,0)").number_format = "0.0000"
        ws.cell(r, 24, f"=IF({S02}!$D$43>0,W{r}*1000/{S02}!$D$43,0)").number_format = "0.0000"
        if idx == 0:
            ws.cell(r, 25, f"=W{r}").number_format = "0.0"
        else:
            ws.cell(r, 25, f"=IF(OR(B{r}<>B{r-1},MOD(A{r}-1,24)=0),W{r},Y{r-1}+W{r})").number_format = "0.0"

    finalize_8760_total_row(ws)
    return ws


# ==============================================================================
# SHEET 11: 11_8760逐时冷源4_风冷氟泵多联
# ==============================================================================
def build_sheet_11_s4_hourly(wb):
    ws = wb.create_sheet("11_8760逐时冷源4_风冷氟泵多联")
    hdrs = [
        "序号", "日期", "月份", "时刻", "室外干球\n(℃)", "室外湿球\n(℃)", "动态围护+配电\n冷负荷(kW)", "多联风冷侧\n净冷负荷(kW)",
        "多联运行\n模式", "环境干球\nTdb(℃)", "多联主机\n逐时COP", "多联室外机\n功耗(kW)", "多联室内机\n风机(kW)",
        "液冷塔/干冷\n功耗(kW)", "液冷循环\n水泵(kW)", "液冷CDU\n功耗(kW)", "新风+恒湿+\n补水泵(kW)",
        "制冷系统\n总功耗(kW)", "PLF+OLF\n(kW)", "数据中心\n总功耗(kW)", "逐时 PUE",
        "末端净耗水\n(m³/h)", "市政原水\n(m³/h)", "逐时原水WUE\n(L/kWh)", "当日累计原水\n(m³/d)", "液冷湿塔排热\n(kW)"
    ]
    init_cold_source_8760_sheet(
        ws,
        "11_8760逐时冷源4：风冷氟泵磁悬浮多联系统 (典型磁悬浮多联 实测模型) + 液冷干冷/冷塔逐时PUE与WUE仿真",
        "全自动联动【01】【02】【06_冷源4】【07】，切换喷淋开关/液冷无水干冷器/IT负载率后8760h瞬时重算！",
        "低温氟泵小时(h)", '=COUNTIF(I11:I8770,"低温氟泵自然冷")',
        "喷淋/常规DX(h)", '=COUNTIF(I11:I8770,"*DX*")',
        "多联年均主机COP", '=IFERROR(AVERAGEIF(K11:K8770,">0"),0)',
        hdrs
    )

    for idx in range(8760):
        r = 11 + idx
        wr = 5 + idx
        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, f"={S01}!A{wr}").number_format = "YYYY-MM-DD"
        ws.cell(r, 3, f"=MONTH(B{r})")
        ws.cell(r, 4, f"={S01}!B{wr}")
        ws.cell(r, 5, f"={S01}!D{wr}").number_format = "0.0"
        ws.cell(r, 6, f"={S01}!G{wr}").number_format = "0.0"
        ws.cell(r, 7, f"=IF({S02}!$D$43=0,0,({S02}!$T$27+{S02}!$H$38)*MAX(-0.5,MIN(1.2,(E{r}-25)/10))+{S02}!$U$27+{S02}!$G$38+{S02}!$I$38*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42))").number_format = "0.0"
        ws.cell(r, 8, f"=IF({S02}!$D$43=0,0,MAX(0,{S02}!$S$27*{S02}!$D$42+G{r}+{S07}!T{r}))").number_format = "0.0"
        # I: VRF Mode (Low-temp Fluoropump Free Cooling vs Spray-Assisted DX vs Maglev DX)
        ws.cell(r, 9, f'=IF(E{r}<=IF({S02}!$D$42<=0.75,8,6),"低温氟泵自然冷",IF(AND({S06}!$D$6="开启高温微喷淋",E{r}>={S06}!$D$10),"喷淋增效DX","磁悬浮DX"))')
        ws.cell(r, 10, f"=E{r}").number_format = "0.0"
        # K: 7-tier VRF Host COP lookup from 06!K6:L12 (already dynamically interpolated by IT load ratio & spray!)
        ws.cell(r, 11, f"=IF(E{r}<={S06}!$K$6,{S06}!$L$6,IF(E{r}<={S06}!$K$7,{S06}!$L$7,IF(E{r}<={S06}!$K$8,{S06}!$L$8,IF(E{r}<={S06}!$K$9,{S06}!$L$9,IF(E{r}<={S06}!$K$10,{S06}!$L$10,IF(E{r}<={S06}!$K$11,{S06}!$L$11,{S06}!$L$12))))))").number_format = "0.00"
        # L: VRF outdoor unit power
        ws.cell(r, 12, f"=H{r}/K{r}").number_format = "0.0"
        # M: VRF indoor fan power
        ws.cell(r, 13, f"=H{r}/{S06}!$D$9").number_format = "0.0"
        # P: Liquid CDU pump power
        ws.cell(r, 16, f"={S02}!$R$27*{S02}!$D$42*{S02}!$Q$48").number_format = "0.0"
        # Liquid-side rejection & water
        q_liq_tot = f"(({S02}!$R$27*{S02}!$D$42+P{r})*1.03)"
        f_liq = f"({q_liq_tot}/(1.163*{S06}!$D$12))"
        is_liq_wet = f'AND({S02}!$R$27>0,{S06}!$D$7<>"闭式干冷器(无水)",NOT(AND({S06}!$D$7="闭式冷却塔",E{r}<={S06}!$D$15)))'
        ws.cell(r, 26, f"=IF({is_liq_wet},{q_liq_tot},0)").number_format = "0.0"
        ws.cell(r, 14, f"={f_liq}*{S06}!$D$13*MIN(1,MAX(0.30,1-0.025*(15-F{r})))").number_format = "0.0"
        pl_p = f"(0.3+0.7*{S02}!$D$42)"
        ws.cell(r, 15, f'={f_liq}*{S06}!$D$16*IF({S06}!$D$7="开式冷却塔+板换",2,1)*{pl_p}/(367*0.85)').number_format = "0.0"
        # V & W: Water consumption (Liquid wet tower + optional VRF micro-spray + humidification)
        k1 = f"IF(E{r}<=0,0.001,IF(E{r}<=20,0.001+0.00002*E{r},IF(E{r}<=40,0.0014+0.00001*(E{r}-20),0.0016)))"
        evap = f"({k1}*Z{r}/1.163)"
        drift = f"IF(Z{r}>0,{f_liq}*{S06}!$D$14,0)"
        tower_edb = f"IF(Z{r}>0,MAX({evap}+{drift},{evap}*{S02}!$Q$42/({S02}!$Q$42-1)),0)"
        spray_w = f'IF(I{r}="喷淋增效DX",(H{r}/450)*{S06}!$D$11,0)'
        cond_cr = f"({S07}!S{r}*{S02}!$Q$45)"
        ws.cell(r, 22, f"=MAX(0,{tower_edb}-{cond_cr})+{spray_w}+{S07}!Q{r}").number_format = "0.00"
        ws.cell(r, 23, f"=MAX(0,{tower_edb}-{cond_cr})/{S02}!$Q$43+({spray_w}+{S07}!Q{r})/{S02}!$Q$44").number_format = "0.00"
        ws.cell(r, 17, f"={S07}!N{r}+{S07}!T{r}+W{r}*{S02}!$Q$46").number_format = "0.0"
        ws.cell(r, 18, f"=SUM(L{r}:Q{r})").number_format = "0.0"
        ws.cell(r, 19, f"=IF({S02}!$D$43=0,0,{S02}!$Q$27*{S02}!$Q$49*({S02}!$Q$50+(1-{S02}!$Q$50)*{S02}!$D$42)+{S02}!$Q$27*{S02}!$Q$51*(0.5+0.5*{S02}!$D$42))").number_format = "0.0"
        ws.cell(r, 20, f"={S02}!$D$43+R{r}+S{r}").number_format = "0.0"
        ws.cell(r, 21, f"=IF({S02}!$D$43>0,T{r}/{S02}!$D$43,0)").number_format = "0.0000"
        ws.cell(r, 24, f"=IF({S02}!$D$43>0,W{r}*1000/{S02}!$D$43,0)").number_format = "0.0000"
        if idx == 0:
            ws.cell(r, 25, f"=W{r}").number_format = "0.0"
        else:
            ws.cell(r, 25, f"=IF(OR(B{r}<>B{r-1},MOD(A{r}-1,24)=0),W{r},Y{r-1}+W{r})").number_format = "0.0"

    finalize_8760_total_row(ws)
    return ws
