# -*- coding: utf-8 -*-
"""
gen_template.py — 生成《穷查理宝典》投资前检查清单空白模板 Excel
v2.0 改进：
  - 颜色/字体常量统一到 COLORS 字典（与 gen_evaluation.py 一致）
  - 综合结论区用 COUNTIF 公式自动统计状态列，无需手动数
  - 状态下拉数据验证更健壮

结构：
- Sheet1「使用说明」：设计依据、使用方法、状态说明、芒格箴言、风险提示
- Sheet2「投资前检查清单」：8维度41项，状态下拉验证，备注列，综合结论区（自动统计）

用法：
    python gen_template.py --out "<输出路径>.xlsx"
    python gen_template.py   # 默认输出到 <工作目录>/outputs/docs/投资前检查清单_穷查理宝典.xlsx
"""
import argparse
import os

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:
    import sys
    sys.exit("错误：缺少 openpyxl 依赖，请在 managed venv 中安装：\n  pip install openpyxl")


# ============ 颜色 / 字体常量统一管理（与 gen_evaluation.py 一致） ============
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
    "PASS":        "E2EFDA",
    "FAIL":        "FBE5E5",
    "PENDING":     "FFF2CC",
    "NA":          "EDEDED",
    "FOOT":        "808080",
    "RED_TEXT":    "C00000",
    "BODY_TEXT":   "333333",
    "SMALL_TEXT":  "595959",
}

FONT_FAMILY = "微软雅黑"


def make_font(size=10, bold=False, color=None, italic=False):
    if color is None:
        color = COLORS["BODY_TEXT"]
    return Font(name=FONT_FAMILY, size=size, bold=bold, color=color, italic=italic)


def build(out_path):
    F_TITLE  = make_font(18, bold=True, color=COLORS["WHITE"])
    F_SUB    = make_font(11, color=COLORS["WHITE"])
    F_HEAD   = make_font(10.5, bold=True, color=COLORS["HEAD_FT"])
    F_BODY   = make_font(10)
    F_BODY_B = make_font(10, bold=True)
    F_SMALL  = make_font(9, color=COLORS["SMALL_TEXT"], italic=True)
    F_FOOT   = make_font(9, color=COLORS["FOOT"], italic=True)

    thin = Side(style="thin", color="BFBFBF")
    B_ALL = Border(left=thin, right=thin, top=thin, bottom=thin)
    A_C  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    A_L  = Alignment(horizontal="left", vertical="center", wrap_text=True)
    A_LT = Alignment(horizontal="left", vertical="top", wrap_text=True)

    def fill(c):
        return PatternFill("solid", fgColor=c)

    wb = Workbook()

    # ===== Sheet1 使用说明 =====
    ws1 = wb.active
    ws1.title = "使用说明"
    ws1.sheet_view.showGridLines = False
    ws1.column_dimensions["A"].width = 3
    ws1.column_dimensions["B"].width = 100
    ws1.column_dimensions["C"].width = 3
    ws1["B2"] = "《穷查理宝典》投资前检查清单"
    ws1["B2"].font = F_TITLE
    ws1["B2"].fill = fill(COLORS["TITLE"])
    ws1["B2"].alignment = A_C
    ws1.row_dimensions[2].height = 46
    ws1["B3"] = "基于查理·芒格投资哲学与决策框架  ·  个人投资决策辅助工具"
    ws1["B3"].font = F_SUB
    ws1["B3"].fill = fill(COLORS["SUB"])
    ws1["B3"].alignment = A_C
    ws1.row_dimensions[3].height = 24
    rows = [
        ("", ""),
        ("一、设计依据", "title"),
        ("本清单提炼自《穷查理宝典》中查理·芒格的核心投资思想：多元思维模型、人类误判心理学（25种心理倾向）、能力圈原则、逆向思考、安全边际、护城河识别、集中投资与检查清单文化。", "body"),
        ("", ""),
        ("二、使用方法", "title"),
        ("1. 每次评估新标的前，复制本工作簿一份，在「投资前检查清单」页顶部填写标的名称、分析人与日期。", "body"),
        ("2. 逐项审阅8个维度的检查项，在「状态」列通过下拉菜单选择：✓ 通过 / ✗ 不通过 / ⚠ 待查 / — 不适用。", "body"),
        ("3. 在「备注/证据」列记录判断依据、数据来源或疑点，便于复盘与持续改进。", "body"),
        ("4. 任一维度出现「✗ 不通过」或多项「⚠ 待查」时，原则上应暂停决策或放弃该标的。", "body"),
        ("5. 全部完成后，底部「综合结论」区的统计项会自动汇总，无需手动数。", "body"),
        ("", ""),
        ("三、状态说明", "title"),
        ("✓ 通过 —— 该项已核实，符合标准。", "body"),
        ("✗ 不通过 —— 该项存在问题或风险，构成一票否决理由。", "body"),
        ("⚠ 待查 —— 信息不足或存疑，需进一步调研，不得在未澄清前买入。", "body"),
        ("— 不适用 —— 该项对本标的确实不适用（需说明理由）。", "body"),
        ("", ""),
        ("四、核心原则（芒格箴言）", "title"),
        ("「反过来想，总是反过来想。」—— 先研究如何失败，再追求成功。", "body"),
        ("「你不需要成为每家公司的专家，但界定能力圈的边界至关重要。」", "body"),
        ("「拿着锤子的人，看什么都像钉子。」—— 必须运用多元思维模型。", "body"),
        ("「通过避免愚蠢来变得聪明，通过拒绝平庸机会来抓住卓越机会。」", "body"),
        ("「有疑虑，就放过。」—— 不懂不做，宁可错过，不可做错。", "body"),
        ("", ""),
        ("五、风险提示", "title"),
        ("本清单为决策辅助工具，不构成具体投资建议。投资有风险，决策需结合最新市场信息与个人风险承受能力独立判断。", "warn"),
        ("", ""),
        ("编制来源：《穷查理宝典》(Poor Charlie's Almanack)", "foot"),
    ]
    r = 5
    for text, kind in rows:
        cell = ws1.cell(row=r, column=2, value=text)
        if kind == "title":
            cell.font = make_font(12, bold=True, color=COLORS["TITLE"])
            cell.fill = fill(COLORS["DIM"])
            cell.alignment = A_L
            ws1.row_dimensions[r].height = 26
        elif kind == "body":
            cell.font = F_BODY
            cell.alignment = A_L
            ws1.row_dimensions[r].height = 30
        elif kind == "warn":
            cell.font = make_font(10, bold=True, color=COLORS["RED_TEXT"])
            cell.fill = fill(COLORS["WARN"])
            cell.alignment = A_L
            ws1.row_dimensions[r].height = 30
        elif kind == "foot":
            cell.font = F_FOOT
            cell.alignment = A_L
            ws1.row_dimensions[r].height = 20
        else:
            ws1.row_dimensions[r].height = 10
        r += 1

    # ===== Sheet2 投资前检查清单 =====
    ws2 = wb.create_sheet("投资前检查清单")
    ws2.sheet_view.showGridLines = False
    for col, w in {"A": 5, "B": 16, "C": 40, "D": 46, "E": 14, "F": 34}.items():
        ws2.column_dimensions[col].width = w
    ws2.merge_cells("A1:F1")
    ws2["A1"] = "投资前检查清单"
    ws2["A1"].font = F_TITLE
    ws2["A1"].fill = fill(COLORS["TITLE"])
    ws2["A1"].alignment = A_C
    ws2.row_dimensions[1].height = 40
    info_labels = [("标的名称 / 代码：", "分析人："), ("评估日期：", "目标买入价 / 当前价：")]
    rr = 2
    for left, right in info_labels:
        ws2.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
        ws2.cell(row=rr, column=1, value=left).font = F_BODY_B
        ws2.cell(row=rr, column=1).alignment = A_L
        ws2.cell(row=rr, column=1).fill = fill(COLORS["INFO"])
        ws2.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
        ws2.cell(row=rr, column=3).fill = fill(COLORS["WHITE"])
        ws2.cell(row=rr, column=3).border = B_ALL
        ws2.cell(row=rr, column=5, value=right).font = F_BODY_B
        ws2.cell(row=rr, column=5).alignment = A_L
        ws2.cell(row=rr, column=5).fill = fill(COLORS["INFO"])
        ws2.cell(row=rr, column=6).fill = fill(COLORS["WHITE"])
        ws2.cell(row=rr, column=6).border = B_ALL
        ws2.row_dimensions[rr].height = 24
        rr += 1
    ws2.row_dimensions[rr].height = 8
    rr += 1
    header_row = rr
    for i, h in enumerate(["序号", "维度", "检查项", "简要说明", "状态", "备注 / 证据"], start=1):
        c = ws2.cell(row=header_row, column=i, value=h)
        c.font = F_HEAD
        c.fill = fill(COLORS["HEAD"])
        c.alignment = A_C
        c.border = B_ALL
    ws2.row_dimensions[header_row].height = 28

    data = [
        ("一、行业与公司基本面分析", [
            ("是否理解公司的主营业务与盈利模式？", "能用一句话讲清公司靠什么赚钱"),
            ("行业是否处于结构性增长或稳定阶段？", "避开夕阳行业或剧烈衰退期"),
            ("行业竞争格局是否清晰？", "寡头稳定优于过度竞争"),
            ("过去5–10年财务数据是否稳健？", "关注ROE、自由现金流、负债率、毛利率稳定性"),
            ("盈利质量是否真实（非靠财技）？", "经营现金流与净利润是否匹配"),
            ("资本配置历史是否理性？", "回购/分红/再投资是否创造价值"),
        ]),
        ("二、管理层评估", [
            ("管理层是否诚信、坦诚面对坏消息？", "年报中是否如实讨论风险与失误"),
            ("管理层薪酬与激励机制是否合理？", "是否与长期股东利益一致，而非短期股价"),
            ("是否有显著的内部人持股？", "管理层与股东利益绑定"),
            ("资本配置记录是否优秀？", "并购是否理性，有无盲目扩张"),
            ("是否存在财务造假或诚信污点迹象？", "一次不诚信，终身不信任"),
        ]),
        ("三、竞争优势（护城河）识别", [
            ("是否拥有可识别的护城河？", "品牌/网络效应/成本优势/转换成本/特许经营权"),
            ("护城河是否在加宽而非收窄？", "竞争优势是否可持续、可强化"),
            ("高ROE是否由护城河支撑（而非高杠杆）？", "区分「真护城河」与「杠杆幻觉」"),
            ("新进入者/替代品威胁是否可控？", "技术变革是否可能颠覆现有格局"),
            ("定价权是否真实存在？", "能否在通胀时提价而不流失客户"),
        ]),
        ("四、安全边际确认", [
            ("是否已对内在价值做出保守估值？", "采用多种方法交叉验证（DCF/相对估值/股息贴现）"),
            ("当前价格是否显著低于内在价值？", "建议至少30%以上折扣（成长股可放宽，见框架附注）"),
            ("估值假设是否偏保守（而非乐观）？", "增长率、折现率取值是否审慎"),
            ("是否为「以合理价格买好公司」而非「以任何价格买好公司」？", "好公司+贵价格≠好投资"),
        ]),
        ("五、心理偏误自检", [
            ("是否因最近涨得好而追高？", "社会认同/可得性偏误"),
            ("是否因熟悉/喜欢该公司而放松标准？", "喜欢-热爱倾向"),
            ("是否因已有持仓而不愿承认错误？", "避免不一致倾向"),
            ("是否因权威推荐/大V背书而盲信？", "权威-错误影响倾向"),
            ("是否因错失涨幅而焦虑（FOMO）？", "被剥夺超级反应倾向"),
            ("是否高估了自己对该业务的理解？", "自视过高倾向"),
            ("是否存在多种偏误叠加共振？", "lollapalooza倾向（最高危）"),
        ]),
        ("六、能力圈边界确认", [
            ("能否独立解释这家公司的商业模式，无需借助他人？", "检验理解深度"),
            ("能否预判其5年后的竞争格局？", "检验可预测性"),
            ("该行业是否在自身知识/经验范围内？", "跨界投资需格外谨慎"),
            ("若看不懂，是否愿意果断放弃？", "「看不懂」是合理的最终答案"),
        ]),
        ("七、逆向思考检验", [
            ("这笔投资可能以哪些方式亏损？", "穷尽列举失败路径"),
            ("最坏情景下会损失多少？是否可承受？", "下行风险优先于上行收益"),
            ("若全市场都看空，自己的逻辑是否仍成立？", "检验独立判断的坚实度"),
            ("哪些假设一旦不成立，整个投资逻辑崩塌？", "识别关键变量与脆弱点"),
        ]),
        ("八、风险评估", [
            ("财务杠杆水平是否在安全范围内？", "高负债放大下行风险（金融股另论）"),
            ("是否存在重大法律/监管/政策风险？", "合规与政策导向"),
            ("行业是否面临技术颠覆风险？", "创造性破坏的威胁"),
            ("流动性/大股东/治理结构是否有隐患？", "公司治理风险"),
            ("宏观与利率环境是否对该资产不利？", "顺周期/逆周期判断"),
            ("单一持仓占比是否过高（建议单只≤25%）？", "组合集中度风险"),
        ]),
    ]

    # 状态下拉验证
    dv = DataValidation(type="list", formula1='"✓ 通过,✗ 不通过,⚠ 待查,— 不适用"', allow_blank=True)
    dv.prompt = "点击选择状态"
    dv.promptTitle = "状态选择"
    ws2.add_data_validation(dv)

    cur = header_row + 1
    seq = 0
    dtoggle = 0
    status_first_row = None  # 记录第一个状态单元格行号，用于 COUNTIF
    status_last_row = None
    for dim_title, items in data:
        ws2.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=6)
        c = ws2.cell(row=cur, column=1, value=dim_title)
        c.font = make_font(11, bold=True, color=COLORS["TITLE"])
        c.fill = fill(COLORS["DIM2"] if dtoggle % 2 == 0 else COLORS["DIM"])
        c.alignment = A_L
        c.border = B_ALL
        ws2.row_dimensions[cur].height = 26
        dtoggle += 1
        cur += 1
        for idx, (item, desc) in enumerate(items):
            seq += 1
            rf = COLORS["ALT"] if idx % 2 == 1 else COLORS["WHITE"]
            vals = [seq, dim_title.split("、")[1].split("（")[0], item, desc, "", ""]
            for ci, v in enumerate(vals, start=1):
                cell = ws2.cell(row=cur, column=ci, value=v)
                cell.border = B_ALL
                cell.fill = fill(rf)
                if ci == 1:
                    cell.font = F_BODY_B
                    cell.alignment = A_C
                elif ci == 2:
                    cell.font = F_SMALL
                    cell.alignment = A_C
                elif ci in (3, 4):
                    cell.font = F_BODY
                    cell.alignment = A_LT
                elif ci == 5:
                    cell.font = F_BODY_B
                    cell.alignment = A_C
                elif ci == 6:
                    cell.font = F_BODY
                    cell.alignment = A_LT
            dv.add(ws2.cell(row=cur, column=5))
            if status_first_row is None:
                status_first_row = cur
            status_last_row = cur
            ws2.row_dimensions[cur].height = 34
            cur += 1
    cur += 1

    # ---- 综合结论区（COUNTIF 自动统计） ----
    ws2.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=6)
    c = ws2.cell(row=cur, column=1, value="综合结论")
    c.font = make_font(12, bold=True, color=COLORS["WHITE"])
    c.fill = fill(COLORS["SUB"])
    c.alignment = A_C
    ws2.row_dimensions[cur].height = 30
    cur += 1

    # 状态列范围 E{first}:E{last}
    status_range = "E%d:E%d" % (status_first_row, status_last_row)

    # 用 COUNTIF 公式自动统计
    concl_items = [
        ("通过项数 / 总项数", '=COUNTIF(%s,"✓*")&" / %d"' % (status_range, seq), COLORS["PASS"]),
        ("不通过项数", '=COUNTIF(%s,"✗*")' % status_range, COLORS["FAIL"]),
        ("待查项数", '=COUNTIF(%s,"⚠*")' % status_range, COLORS["PENDING"]),
        ("不适用项数", '=COUNTIF(%s,"—*")' % status_range, COLORS["NA"]),
        ("一票否决项（列出序号）", "", COLORS["WARN"]),
        ("核心风险提示", "", COLORS["WARN"]),
        ("最终决策", "买入 / 观望 / 放弃 / 待补充调研", COLORS["INFO"]),
        ("决策理由（一句话）", "", COLORS["INFO"]),
    ]
    for label, default, color in concl_items:
        ws2.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=2)
        lc = ws2.cell(row=cur, column=1, value=label)
        lc.font = F_BODY_B
        lc.fill = fill(COLORS["INFO"])
        lc.alignment = A_L
        lc.border = B_ALL
        ws2.merge_cells(start_row=cur, start_column=3, end_row=cur, end_column=6)
        vc = ws2.cell(row=cur, column=3, value=default)
        vc.font = F_BODY
        vc.fill = fill(color)
        vc.alignment = A_L
        vc.border = B_ALL
        ws2.row_dimensions[cur].height = 26
        cur += 1
    cur += 1
    ws2.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=6)
    c = ws2.cell(row=cur, column=1,
                 value="提示：本清单为决策辅助工具，不构成投资建议。「有疑虑，就放过。」——宁可错过，不可做错。")
    c.font = F_FOOT
    c.alignment = A_C
    ws2.row_dimensions[cur].height = 22

    ws2.freeze_panes = "C%d" % (header_row + 1)
    ws2.page_setup.orientation = ws2.ORIENTATION_PORTRAIT
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.page_margins.left = 0.4
    ws2.page_margins.right = 0.4
    ws2.page_margins.top = 0.5
    ws2.page_margins.bottom = 0.5
    ws2.print_title_rows = "%d:%d" % (header_row, header_row)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return seq


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="生成《穷查理宝典》投资前检查清单空白模板 Excel")
    ap.add_argument("--out", default=None,
                    help="输出文件路径（默认 <工作目录>/outputs/docs/投资前检查清单_穷查理宝典.xlsx）")
    args = ap.parse_args()
    out = args.out or os.path.join(os.getcwd(), "outputs", "docs", "投资前检查清单_穷查理宝典.xlsx")
    try:
        n = build(out)
    except Exception as e:
        import sys
        sys.exit("错误：生成模板失败：%s" % e)
    print("SAVED: %s" % out)
    print("TOTAL_ITEMS: %d" % n)
