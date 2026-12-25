import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule

# Standard Color Palette (Matching V2 Engineering Aesthetic)
NAVY_DARK = "1B365D"      # Sheet Title Banner
NAVY_MID = "2C5282"       # Section Banner
HEADER_BG = "E8EDF5"      # Table Column Header
SUBHEADER_BG = "F2F5F9"   # Sub-header / Summary Row
YELLOW_INPUT = "FFF2CC"   # Mandatory Project Input
BLUE_PARAM = "DDEBF7"     # Tunable Default Parameter / Equipment Spec
GREEN_OK = "E2EFDA"       # KPI Highlight / Pass
GREEN_TXT = "1E6B34"
RED_WARN = "FCE4D6"       # Warning / Fail
RED_TXT = "C00000"
TOTAL_BG = "EDF2F7"
WHITE = "FFFFFF"
BORDER_COLOR = "CBD5E0"
DARK_BORDER = "4A5568"

FONT_FAMILY = "微软雅黑"

def make_font(size=10, bold=False, color="1A202C", italic=False):
    return Font(name=FONT_FAMILY, size=size, bold=bold, color=color, italic=italic)

FONT_TITLE = make_font(14, True, WHITE)
FONT_SECTION = make_font(11, True, WHITE)
FONT_HEADER = make_font(9.5, True, "1A202C")
FONT_DATA = make_font(9.5, False, "1A202C")
FONT_BOLD = make_font(9.5, True, "1A202C")
FONT_SMALL = make_font(8.5, False, "4A5568")
FONT_KPI = make_font(14, True, NAVY_DARK)
FONT_KPI_GREEN = make_font(14, True, GREEN_TXT)
FONT_OK = make_font(9.5, True, GREEN_TXT)
FONT_WARN = make_font(9.5, True, RED_TXT)

FILL_TITLE = PatternFill("solid", fgColor=NAVY_DARK)
FILL_SECTION = PatternFill("solid", fgColor=NAVY_MID)
FILL_HEADER = PatternFill("solid", fgColor=HEADER_BG)
FILL_SUBHEADER = PatternFill("solid", fgColor=SUBHEADER_BG)
FILL_YELLOW = PatternFill("solid", fgColor=YELLOW_INPUT)
FILL_BLUE = PatternFill("solid", fgColor=BLUE_PARAM)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_OK)
FILL_RED = PatternFill("solid", fgColor=RED_WARN)
FILL_TOTAL = PatternFill("solid", fgColor=TOTAL_BG)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
MED_SIDE = Side(style="medium", color=DARK_BORDER)
DOUBLE_BOTTOM = Side(style="double", color=NAVY_DARK)

BORDER_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=Side(style="thin", color=NAVY_DARK), bottom=DOUBLE_BOTTOM)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

# Standard GB/IEC Motor Power Lookup formula generator
def gb_motor_lookup(shaft_kw_expr):
    """Returns an Excel formula mapping theoretical shaft kW (with 1.15 motor margin) to standard GB motor kW."""
    return (
        f"=IF({shaft_kw_expr}<=0,0,"
        f"LOOKUP({shaft_kw_expr}*1.15,"
        f"{{0,1.5;1.5,2.2;2.2,3;3,4;4,5.5;5.5,7.5;7.5,11;11,15;15,18.5;18.5,22;"
        f"22,30;30,37;37,45;45,55;55,75;75,90;90,110;110,132;132,160;160,200;"
        f"200,220;220,250;250,315;315,355;355,400}}))"
    )

def style_banner(ws, row, max_col, text, is_title=False):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_TITLE if is_title else FONT_SECTION
    c.fill = FILL_TITLE if is_title else FILL_SECTION
    c.alignment = ALIGN_LEFT
    ws.row_dimensions[row].height = 30 if is_title else 24

def style_legend_bar(ws, row, max_col, note_text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    ws.cell(row, 1, "单元格填写色标：").font = FONT_BOLD
    ws.cell(row, 1).alignment = ALIGN_CENTER

    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=4)
    c3 = ws.cell(row, 3, "■ 浅黄底 = 必填输入(换项目)")
    c3.fill = FILL_YELLOW
    c3.font = FONT_SMALL
    c3.alignment = ALIGN_CENTER

    ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=6)
    c5 = ws.cell(row, 5, "■ 浅蓝底 = 可调参数/规格/下拉")
    c5.fill = FILL_BLUE
    c5.font = FONT_SMALL
    c5.alignment = ALIGN_CENTER

    ws.merge_cells(start_row=row, start_column=7, end_row=row, end_column=8)
    c7 = ws.cell(row, 7, "□ 白底 = 自动公式(勿改)")
    c7.fill = FILL_WHITE
    c7.font = FONT_SMALL
    c7.alignment = ALIGN_CENTER
    c7.border = BORDER_THIN

    if max_col >= 9:
        ws.merge_cells(start_row=row, start_column=9, end_row=row, end_column=max_col)
        c9 = ws.cell(row, 9, note_text)
        c9.font = FONT_SMALL
        c9.alignment = ALIGN_LEFT
    ws.row_dimensions[row].height = 20

def set_col_widths(ws, width_dict):
    for col, w in width_dict.items():
        if isinstance(col, int):
            col = get_column_letter(col)
        ws.column_dimensions[col].width = w

def add_pass_fail_cf(ws, cell_range):
    """Add green/red conditional formatting for ✓ 满足 vs ⚠ 欠配 cells."""
    rule_ok = FormulaRule(formula=[f'LEFT({cell_range.split(":")[0]},1)="✓"'], fill=FILL_GREEN, font=FONT_OK)
    rule_warn = FormulaRule(formula=[f'LEFT({cell_range.split(":")[0]},1)="⚠"'], fill=FILL_RED, font=FONT_WARN)
    ws.conditional_formatting.add(cell_range, rule_ok)
    ws.conditional_formatting.add(cell_range, rule_warn)
