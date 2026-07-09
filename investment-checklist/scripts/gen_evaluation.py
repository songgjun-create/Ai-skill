# -*- coding: utf-8 -*-
"""
gen_evaluation.py — 根据 JSON 数据生成填好状态的股票投资判别 Excel
采用"数据与渲染分离"：WorkBuddy 生成 JSON 数据文件，本脚本负责渲染。

v2.0 改进：
  - 颜色/字体常量统一到 COLORS / FONTS 字典，便于维护
  - fstatus() 改为正则匹配，容错空格/全角符号
  - 维度短名改为 JSON 显式传入 dim_short，避免脆弱的字符串 split
  - 行高根据评估依据文本长度动态计算，长文本不被截断
  - 加 JSON schema 校验与友好错误提示
  - 加 try/except 异常处理

JSON 结构见 eval_example.json。字段：
  stock:          {"code","name","date","analyst"?,"data_source"?,"framework_version"?}
  snapshot_title: 数据快照区标题（可选，有默认）
  snapshot:       [[left,leftval,right,rightval], ...]
  eval_title:     评估区标题（可选，有默认）
  eval:           [[dim_title, dim_short, [[item,desc,status,basis], ...]], ...]
                  （dim_short 可省略，此时回退到从 dim_title 解析）
  conclusion:     [[label,value,color_code?], ...]

用法：
    python gen_evaluation.py --data eval_data.json --out "<输出路径>.xlsx"
    python gen_evaluation.py --data eval_data.json   # 默认输出到 outputs/docs/
"""
import argparse
import json
import os
import re
import sys

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    sys.exit("错误：缺少 openpyxl 依赖，请在 managed venv 中安装：\n"
             "  pip install openpyxl")


# ============ 颜色 / 字体常量统一管理 ============
COLORS = {
    "TITLE":       "1F3864",
    "SUB":         "2E5496",
    "DIM":         "D9E1F2",
    "DIM2":        "BDD7EE",
    "HEAD":        "4472C4",
    "HEAD_FT":     "FFFFFF",
    "ALT":         "F2F6FC",
    "WHITE":       "FFFFFF",
    "INFO":        "FFF2CC",
    "WARN":        "FCE4D6",
    # 状态色
    "PASS":        "E2EFDA",   # ✓ 通过
    "FAIL":        "FBE5E5",   # ✗ 不通过
    "PENDING":     "FFF2CC",   # ⚠ 待查
    "NA":          "EDEDED",   # — 不适用
    "FOOT":        "808080",
    "RED_TEXT":    "C00000",
    "BODY_TEXT":   "333333",
    "SMALL_TEXT":  "595959",
}

FONT_FAMILY = "微软雅黑"


def make_font(size=10, bold=False, color=None, italic=False):
    """快捷创建 Font，color 传 None 时用 BODY_TEXT"""
    if color is None:
        color = COLORS["BODY_TEXT"]
    return Font(name=FONT_FAMILY, size=size, bold=bold, color=color, italic=italic)


# ============ 状态判定（正则容错） ============
# 匹配状态字符串开头的关键符号，容错：前后空格、全角空格、✓✗⚠— 的变体
_STATUS_PATTERNS = [
    (re.compile(r"^\s*[✓√]\s*"),        "PASS"),
    (re.compile(r"^\s*[✗×✘xX]\s*"),    "FAIL"),
    (re.compile(r"^\s*[⚠!！]\s*"),     "PENDING"),
    (re.compile(r"^\s*[—\-~]\s*"),     "NA"),
]


def fstatus(s):
    """根据状态文本返回对应颜色码。容错空格、全角符号、变体写法。"""
    if not isinstance(s, str) or not s.strip():
        return COLORS["NA"]
    for pat, key in _STATUS_PATTERNS:
        if pat.match(s):
            return COLORS[key]
    return COLORS["NA"]


def status_key(s):
    """返回状态分类键：PASS/FAIL/PENDING/NA，用于统计"""
    if not isinstance(s, str) or not s.strip():
        return "NA"
    for pat, key in _STATUS_PATTERNS:
        if pat.match(s):
            return key
    return "NA"


# ============ 行高动态计算 ============
def calc_row_height(text, col_width_chars=44, base_height=42, max_height=120, line_height=15):
    """根据文本长度与列宽估算行高。中文按 2 字符宽度计。"""
    if not text:
        return base_height
    text = str(text)
    # 估算显示宽度（中文按2，英文按1）
    display_width = sum(2 if ord(c) > 127 else 1 for c in text)
    lines = max(1, -(-display_width // col_width_chars))  # 向上取整
    height = base_height + (lines - 1) * line_height
    return min(height, max_height)


# ============ JSON 校验 ============
def validate_data(d):
    """校验 JSON 数据结构，返回 (ok, error_msg)"""
    if not isinstance(d, dict):
        return False, "JSON 根节点必须是对象 {}"
    if "stock" not in d or not isinstance(d["stock"], dict):
        return False, "缺少 stock 字段或类型错误（必须为对象）"
    stock = d["stock"]
    for k in ("code", "name", "date"):
        if k not in stock:
            return False, "stock.%s 字段缺失" % k
    if "eval" not in d or not isinstance(d["eval"], list):
        return False, "缺少 eval 字段或类型错误（必须为数组）"
    for i, dim in enumerate(d["eval"]):
        if not isinstance(dim, list) or len(dim) < 2:
            return False, "eval[%d] 格式错误：应为 [dim_title, items] 或 [dim_title, dim_short, items]" % i
        items = dim[-1]  # 最后一项是 items 列表
        if not isinstance(items, list):
            return False, "eval[%d] 的检查项列表不是数组" % i
        for j, it in enumerate(items):
            if not isinstance(it, list) or len(it) < 3:
                return False, "eval[%d][%d] 格式错误：至少需要 [检查项, 说明, 状态]" % (i, j)
    return True, ""


def parse_eval_item(it):
    """解析单个检查项，返回 (item, desc, status, basis)。basis 可缺省。"""
    item = str(it[0]) if it[0] is not None else ""
    desc = str(it[1]) if it[1] is not None else ""
    status = str(it[2]) if it[2] is not None else ""
    basis = str(it[3]) if len(it) > 3 and it[3] is not None else ""
    return item, desc, status, basis


def get_dim_short(dim):
    """从 eval 维度项提取 dim_short。支持 [title, items] 和 [title, short, items] 两种格式。"""
    if len(dim) == 3:
        return dim[1]
    title = dim[0]
    # 回退：从标题解析
    if "、" in title:
        return title.split("、", 1)[1].split("(")[0].split("（")[0].strip()
    return title


def get_dim_items(dim):
    """从 eval 维度项提取 items 列表。"""
    return dim[-1]


def get_dim_title(dim):
    """从 eval 维度项提取完整标题。"""
    return dim[0]


# ============ 主构建函数 ============
def build(d, out_path):
    ok, err = validate_data(d)
    if not ok:
        raise ValueError("数据校验失败：%s" % err)

    stock = d["stock"]
    snap = d.get("snapshot", [])
    ev = d.get("eval", [])
    concl = d.get("conclusion", [])

    # ---- 样式对象 ----
    F_TITLE = make_font(18, bold=True, color=COLORS["WHITE"])
    F_SUB   = make_font(11, color=COLORS["WHITE"])
    F_HEAD  = make_font(10.5, bold=True, color=COLORS["HEAD_FT"])
    F_BODY  = make_font(10)
    F_BODY_B = make_font(10, bold=True)
    F_SMALL = make_font(9, color=COLORS["SMALL_TEXT"])
    F_FOOT  = make_font(9, color=COLORS["FOOT"], italic=True)
    F_CONCL = make_font(11, bold=True, color=COLORS["RED_TEXT"])

    thin = Side(style="thin", color="BFBFBF")
    B_ALL = Border(left=thin, right=thin, top=thin, bottom=thin)
    A_C  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    A_L  = Alignment(horizontal="left", vertical="center", wrap_text=True)
    A_LT = Alignment(horizontal="left", vertical="top", wrap_text=True)

    def fill(c):
        return PatternFill("solid", fgColor=c)

    wb = Workbook()
    ws = wb.active
    ws.title = "投资判别"
    ws.sheet_view.showGridLines = False
    for col, w in {"A": 5, "B": 15, "C": 34, "D": 30, "E": 12, "F": 44}.items():
        ws.column_dimensions[col].width = w

    name = stock.get("name", "")
    code = stock.get("code", "")
    date = stock.get("date", "")
    analyst = stock.get("analyst", "")

    # ---- 标题 ----
    ws.merge_cells("A1:F1")
    ws["A1"] = "%s(%s) 投资判别检查清单" % (name, code)
    ws["A1"].font = F_TITLE
    ws["A1"].fill = fill(COLORS["TITLE"])
    ws["A1"].alignment = A_C
    ws.row_dimensions[1].height = 42

    ws.merge_cells("A2:F2")
    sub_text = "基于《穷查理宝典》8维度框架  ·  数据日期 %s" % date
    if analyst:
        sub_text += "  ·  评估人 %s" % analyst
    sub_text += "  ·  本表为决策辅助，非投资建议"
    ws["A2"] = sub_text
    ws["A2"].font = F_SUB
    ws["A2"].fill = fill(COLORS["SUB"])
    ws["A2"].alignment = A_C
    ws.row_dimensions[2].height = 22

    # ---- 数据快照 ----
    r = 3
    ws.merge_cells("A%d:F%d" % (r, r))
    ws.cell(row=r, column=1, value=d.get("snapshot_title", "一、关键数据快照")).font = make_font(11, bold=True, color=COLORS["TITLE"])
    ws.cell(row=r, column=1).fill = fill(COLORS["DIM"])
    ws.cell(row=r, column=1).alignment = A_L
    ws.row_dimensions[r].height = 24
    r += 1
    for row in snap:
        left, lv, right, rv = row[0], row[1], row[2], row[3]
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(row=r, column=1, value=left).font = F_BODY_B
        ws.cell(row=r, column=1).fill = fill(COLORS["INFO"])
        ws.cell(row=r, column=1).alignment = A_L
        ws.cell(row=r, column=3, value=lv).font = F_BODY
        ws.cell(row=r, column=3).alignment = A_L
        ws.cell(row=r, column=4, value=right).font = F_BODY_B
        ws.cell(row=r, column=4).fill = fill(COLORS["INFO"])
        ws.cell(row=r, column=4).alignment = A_L
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(row=r, column=5, value=rv).font = F_BODY
        ws.cell(row=r, column=5).alignment = A_L
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = B_ALL
        ws.row_dimensions[r].height = 22
        r += 1
    r += 1

    # ---- 评估表 ----
    ws.merge_cells("A%d:F%d" % (r, r))
    ws.cell(row=r, column=1, value=d.get("eval_title", "二、8维度投资前检查清单评估")).font = make_font(11, bold=True, color=COLORS["WHITE"])
    ws.cell(row=r, column=1).fill = fill(COLORS["SUB"])
    ws.cell(row=r, column=1).alignment = A_L
    ws.row_dimensions[r].height = 26
    r += 1
    header_row = r
    for i, h in enumerate(["序号", "维度", "检查项", "简要说明", "状态", "评估依据 / 备注"], start=1):
        c = ws.cell(row=r, column=i, value=h)
        c.font = F_HEAD
        c.fill = fill(COLORS["HEAD"])
        c.alignment = A_C
        c.border = B_ALL
    ws.row_dimensions[r].height = 28
    r += 1

    seq = 0
    dtoggle = 0
    for dim in ev:
        dim_title = get_dim_title(dim)
        dim_short = get_dim_short(dim)
        items = get_dim_items(dim)

        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws.cell(row=r, column=1, value=dim_title)
        c.font = make_font(11, bold=True, color=COLORS["TITLE"])
        c.fill = fill(COLORS["DIM2"] if dtoggle % 2 == 0 else COLORS["DIM"])
        c.alignment = A_L
        c.border = B_ALL
        ws.row_dimensions[r].height = 26
        dtoggle += 1
        r += 1

        for idx, it in enumerate(items):
            seq += 1
            item, desc, status, basis = parse_eval_item(it)
            rf = COLORS["ALT"] if idx % 2 == 1 else COLORS["WHITE"]
            sc = fstatus(status)
            vals = [seq, dim_short, item, desc, status, basis]
            for ci, v in enumerate(vals, start=1):
                cell = ws.cell(row=r, column=ci, value=v)
                cell.border = B_ALL
                if ci == 5:
                    cell.fill = fill(sc)
                    cell.font = F_BODY_B
                    cell.alignment = A_C
                elif ci == 6:
                    cell.fill = fill(sc)
                    cell.font = make_font(9.5)
                    cell.alignment = A_LT
                else:
                    cell.fill = fill(rf)
                    if ci == 1:
                        cell.font = F_BODY_B
                        cell.alignment = A_C
                    elif ci == 2:
                        cell.font = F_SMALL
                        cell.alignment = A_C
                    elif ci == 3:
                        cell.font = F_BODY
                        cell.alignment = A_LT
                    elif ci == 4:
                        cell.font = make_font(9.5, color=COLORS["SMALL_TEXT"])
                        cell.alignment = A_LT
            ws.row_dimensions[r].height = calc_row_height(basis, col_width_chars=44)
            r += 1

    # ---- 综合结论 ----
    r += 1
    ws.merge_cells("A%d:F%d" % (r, r))
    c = ws.cell(row=r, column=1, value="三、综合结论")
    c.font = make_font(12, bold=True, color=COLORS["WHITE"])
    c.fill = fill(COLORS["SUB"])
    c.alignment = A_C
    ws.row_dimensions[r].height = 30
    r += 1

    for row in concl:
        label = row[0]
        val = row[1] if len(row) > 1 else ""
        color = row[2] if len(row) > 2 else COLORS["INFO"]
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        lc = ws.cell(row=r, column=1, value=label)
        lc.font = F_BODY_B
        lc.fill = fill(COLORS["INFO"])
        lc.alignment = A_L
        lc.border = B_ALL
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        vc = ws.cell(row=r, column=3, value=val)
        vc.font = F_CONCL if color == COLORS["PENDING"] else F_BODY
        vc.fill = fill(color)
        vc.alignment = A_LT
        vc.border = B_ALL
        ws.row_dimensions[r].height = calc_row_height(val, col_width_chars=66, base_height=30, max_height=80, line_height=14)
        r += 1

    r += 1
    ws.merge_cells("A%d:F%d" % (r, r))
    c = ws.cell(row=r, column=1,
                value="⚠ 声明：本表为基于《穷查理宝典》框架的决策辅助工具，不构成投资建议。"
                      "数据可能存在延迟，请以交易所官方披露为准。投资有风险，决策需结合最新信息与个人风险承受能力独立判断。")
    c.font = make_font(9, color=COLORS["RED_TEXT"])
    c.alignment = A_LT
    ws.row_dimensions[r].height = 34

    ws.freeze_panes = "C%d" % (header_row + 1)
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.print_title_rows = "%d:%d" % (header_row, header_row)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)

    # 统计
    cnt = {"PASS": 0, "FAIL": 0, "PENDING": 0, "NA": 0}
    for dim in ev:
        for it in get_dim_items(dim):
            _, _, status, _ = parse_eval_item(it)
            cnt[status_key(status)] += 1
    return seq, cnt


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="根据 JSON 数据生成股票投资判别 Excel")
    ap.add_argument("--data", required=True, help="JSON 数据文件路径")
    ap.add_argument("--out", default=None,
                    help="输出 Excel 路径（默认 <工作目录>/outputs/docs/投资判别_<公司名>_检查清单.xlsx）")
    args = ap.parse_args()

    try:
        with open(args.data, "r", encoding="utf-8") as f:
            d = json.load(f)
    except FileNotFoundError:
        sys.exit("错误：数据文件不存在：%s" % args.data)
    except json.JSONDecodeError as e:
        sys.exit("错误：JSON 解析失败（%s）：%s" % (e, args.data))

    name = d.get("stock", {}).get("name", "标的")
    out = args.out or os.path.join(os.getcwd(), "outputs", "docs", "投资判别_%s_检查清单.xlsx" % name)

    try:
        seq, cnt = build(d, out)
    except (ValueError, KeyError) as e:
        sys.exit("错误：%s" % e)
    except Exception as e:
        sys.exit("错误：生成 Excel 失败：%s" % e)

    print("SAVED: %s" % out)
    print("STAT: ✓%d ✗%d ⚠%d —%d  total%d" % (
        cnt["PASS"], cnt["FAIL"], cnt["PENDING"], cnt["NA"], seq))
