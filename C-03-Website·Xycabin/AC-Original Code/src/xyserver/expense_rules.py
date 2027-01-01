"""Editable rule workbook for a private management-expense task."""

from decimal import Decimal as D
from functools import lru_cache
from io import BytesIO

import openpyxl as xl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins

from .expense_ledger import CATEGORIES, RULES, default_subject


def initbook():
    b = xl.Workbook()
    b.remove(b.active)
    b.properties.creator = "管理费用多主体处理"
    b.calculation.fullCalcOnLoad = True
    return b


dark = "112E44"
slate = "2B506A"
teal = "06695F"
blue = "18578F"
ink = "18374A"
white = "FFFFFF"
mint = "E4F6F1"
wash = "F1F6FA"
amber = "FFECCA"
rust = "93450F"
fmt = "#,##0.00;[Red](#,##0.00);0.00;@"
rate = "0.00%;[Red](0.00%);0.00%;@"


def fmt0(s, ws, freeze="B5", zoom=80, tone=teal):
    s.sheet_view.showGridLines = False
    s.sheet_view.zoomScale = zoom
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.sheet_properties.tabColor = "FF" + tone
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_format.defaultRowHeight = 22
    s.page_margins = PageMargins(left=0.3, right=0.3, top=0.4, bottom=0.4, footer=0.15, header=0.15)
    for j, w in enumerate(ws, 1):
        s.column_dimensions[col(j)].width = w
    if freeze:
        s.freeze_panes = freeze


def cell(s, r, j, v=None, bg=None, color=ink, bold=False, align=None, number=None, wrap=False, sz=10):
    x = s.cell(r, j)
    x.value = v
    if isinstance(v, str) and not v.startswith("="):
        x.data_type = "s"
    x.font = Font(name="微软雅黑", size=sz, bold=bold, color="FF" + color)
    x.fill = PatternFill("solid", fgColor="FF" + (bg or (wash if r % 2 == 0 else white)))
    h = align or ("right" if number or isinstance(v, (int, D)) else "left")
    x.alignment = Alignment(
        horizontal=h,
        vertical="center",
        indent=0 if h == "center" else 1,
        wrap_text=wrap,
        shrink_to_fit=not wrap,
    )
    if number:
        x.number_format = number
    return x


def banner(s, r, n, txt, bg=dark, fg=white, sz=12, h=29, wrap=False):
    s.merge_cells(start_row=r, end_row=r, start_column=1, end_column=n)
    s.row_dimensions[r].height = h
    return cell(s, r, 1, txt, bg, fg, True, wrap=wrap, sz=sz)


def head(s, i, labels):
    s.row_dimensions[i].height = 29
    for j, v in enumerate(labels, 1):
        cell(s, i, j, v, slate, white, True, "center", wrap=True)


@lru_cache(maxsize=1)
def rulebook():
    b = initbook()
    t = b.create_sheet("主体对应")
    fmt0(t, [29, 38, 37, 16, 21, 34, 34])
    banner(t, 1, 7, "管理费用   /   主体与过程表对应", sz=16, h=34)
    banner(
        t,
        2,
        7,
        "每家公司一行，最多 32 家。核算主体填底稿采用的名称。若源表或过程表名称不同，把已确认属于同一主体的别名用竖线 | 隔开。无需指定的字段可以留空。",
        wash,
        slate,
        10,
        32,
        True,
    )
    banner(
        t,
        3,
        7,
        "文件名须含 .xlsx，勿填全路径。每个文件只对应一家公司。不要把不同主体的简称写在同一行。",
        teal,
        sz=10,
        h=25,
    )
    head(t, 4, ["核算主体", "过程表文件名", "其他名称 / 简称", "索引号", "层级", "二级公司", "一级公司"])
    for i in range(5, 65):
        row0 = [None] * 7
        for j, v in enumerate(row0, 1):
            cell(t, i, j, v, color=blue)
    t.auto_filter.ref = "A4:G64"
    t.print_area = "A1:G15"
    t = b.create_sheet("分类规则")
    fmt0(t, [21, 25, 26, 42, 31, 46])
    banner(t, 1, 6, "分类规则   /   通用与公司专属口径", sz=16, h=34)
    banner(
        t,
        2,
        6,
        "下列 24 条为管理费用样本分类口径。实际使用前请按企业核实。新规则填在已有记录下方。可先按公司覆盖，再按摘要关键词细分。",
        wash,
        slate,
        10,
        34,
        True,
    )
    banner(
        t,
        3,
        6,
        "优先级由高到低为公司专属、通用。同级优先使用匹配的最长关键词。同一条件冲突时不自动选取。",
        teal,
        sz=10,
        h=25,
    )
    head(t, 4, ["适用主体", "相关账户", "披露明细", "科目全称", "摘要包含（可空）", "口径说明"])
    entries = [
        [
            "通用",
            a,
            y,
            default_subject(a),
            None,
            "手工样本分类，使用前请复核"
            if a in ["律师费", "独生子女费", "会费", "绿化费", "培训费"]
            else None,
        ]
        for a, y in RULES.items()
    ]
    for i in range(5, 75):
        entry = entries[i - 5] if i - 5 < len(entries) else [None] * 6
        for j, v in enumerate(entry, 1):
            cell(t, i, j, v, None, blue if j < 6 else slate)
    t.auto_filter.ref = "A4:F74"
    t.print_area = "A1:F32"
    valid = DataValidation(
        type="list", formula1='"' + ",".join(CATEGORIES) + '"', allow_blank=True, showErrorMessage=True
    )
    valid.error = "请选择底稿中的披露明细。"
    valid.errorTitle = "分类无效"
    t.add_data_validation(valid)
    valid.add("C5:C20000")
    t = b.create_sheet("使用提示")
    fmt0(t, [28, 100], freeze=None)
    banner(t, 1, 2, "填写说明   /   规则仅作用于本次选择的输入文件", sz=14, h=33)
    for i, (a, b0) in enumerate(
        [
            (
                "核算主体",
                "支持同表公司列、每公司一张表、公司分段及多份序时账。已提供公司列时不能随意留空。不要用一个主体的流水或上期余额填补另一个主体。",
            ),
            (
                "过程表命名",
                "可按 ！01-01-A.xlsx 命名，并在“主体对应”指定 A 公司的文件及别名 A。工具交叉核对文件名和 Lead 公司全称。",
            ),
            (
                "年度与期间",
                "本期使用指定的截止月份，保留负数借方。上期按全年处理，优先读取序时账上期数据，否则按核算主体读取原底稿的上年底数。若两个来源不一致，先检查差异表。",
            ),
            (
                "源表分类",
                "原表已有有效披露明细时优先使用。若原表没有此列，则按本表规则匹配。科目全称来自原表或规则，摘要关键词只按原文进行包含匹配。",
            ),
            (
                "待核对的项目",
                "非结转贷方、未识别科目、重名、缺少公司、文件名冲突或金额缓存缺失均不自动填零。主体列缺失且无法识别时需要先补充源文件。",
            ),
            (
                "录入安全",
                "此表只需两张工作表参与计算，请勿改动其名称与第 4 行列名。请另存配置副本后再处理。请不要把密钥写进任何单元格。",
            ),
            (
                "核对方法",
                "明细 Check 为 Notes 明细合计减 PL 审定数，汇总 Check 为 Notes 汇总减明细。差异表的未审差额和调整差额是审定差额的拆分，不能将所有差额相加。",
            ),
        ],
        3,
    ):
        cell(t, i, 1, a, teal if i % 2 else slate, white, True)
        cell(t, i, 2, b0, wrap=True)
        t.row_dimensions[i].height = 51
    out = BytesIO()
    b.save(out)
    return out.getvalue()
