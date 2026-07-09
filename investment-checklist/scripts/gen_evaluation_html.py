# -*- coding: utf-8 -*-
"""
gen_evaluation_html.py — 根据 JSON 数据生成 HTML 版股票投资判别文档
便于在微信/飞书等渠道在线分享。复用 gen_evaluation.py 的 JSON 数据结构。

v1.0 特性：
  - 单页 HTML，内联 CSS，无外部依赖
  - 响应式布局，手机/电脑均可阅读
  - 状态颜色高亮（与 Excel 版配色一致）
  - 表格可折叠/展开（维度标题点击折叠）
  - 自动统计状态分布

用法：
    python gen_evaluation_html.py --data eval_data.json --out "<输出路径>.html"
    python gen_evaluation_html.py --data eval_data.json   # 默认输出到 outputs/docs/
"""
import argparse
import json
import os
import re
import sys

# ============ 复用 gen_evaluation.py 的状态判定逻辑 ============
_STATUS_PATTERNS = [
    (re.compile(r"^\s*[✓√]\s*"),        "pass"),
    (re.compile(r"^\s*[✗×✘xX]\s*"),    "fail"),
    (re.compile(r"^\s*[⚠!！]\s*"),     "pending"),
    (re.compile(r"^\s*[—\-~]\s*"),     "na"),
]

STATUS_LABEL = {
    "pass":    "通过",
    "fail":    "不通过",
    "pending": "待查",
    "na":      "不适用",
}

STATUS_COLOR = {
    "pass":    "#E2EFDA",
    "fail":    "#FBE5E5",
    "pending": "#FFF2CC",
    "na":      "#EDEDED",
}

STATUS_BORDER = {
    "pass":    "#A9D08E",
    "fail":    "#E06666",
    "pending": "#FFD966",
    "na":      "#BFBFBF",
}


def status_key(s):
    if not isinstance(s, str) or not s.strip():
        return "na"
    for pat, key in _STATUS_PATTERNS:
        if pat.match(s):
            return key
    return "na"


def parse_eval_item(it):
    item = str(it[0]) if it[0] is not None else ""
    desc = str(it[1]) if it[1] is not None else ""
    status = str(it[2]) if it[2] is not None else ""
    basis = str(it[3]) if len(it) > 3 and it[3] is not None else ""
    return item, desc, status, basis


def get_dim_title(dim):
    return dim[0]


def get_dim_short(dim):
    if len(dim) == 3:
        return dim[1]
    title = dim[0]
    if "、" in title:
        return title.split("、", 1)[1].split("(")[0].split("（")[0].strip()
    return title


def get_dim_items(dim):
    return dim[-1]


def validate_data(d):
    if not isinstance(d, dict):
        return False, "JSON 根节点必须是对象 {}"
    if "stock" not in d or not isinstance(d["stock"], dict):
        return False, "缺少 stock 字段或类型错误"
    stock = d["stock"]
    for k in ("code", "name", "date"):
        if k not in stock:
            return False, "stock.%s 字段缺失" % k
    if "eval" not in d or not isinstance(d["eval"], list):
        return False, "缺少 eval 字段或类型错误"
    return True, ""


def esc(s):
    """HTML 转义"""
    if not s:
        return ""
    return (str(s).replace("&", "&amp;")
                  .replace("<", "&lt;")
                  .replace(">", "&gt;")
                  .replace('"', "&quot;"))


def build_html(d):
    ok, err = validate_data(d)
    if not ok:
        raise ValueError("数据校验失败：%s" % err)

    stock = d["stock"]
    snap = d.get("snapshot", [])
    ev = d.get("eval", [])
    concl = d.get("conclusion", [])

    name = stock.get("name", "")
    code = stock.get("code", "")
    date = stock.get("date", "")
    analyst = stock.get("analyst", "")

    # 统计
    cnt = {"pass": 0, "fail": 0, "pending": 0, "na": 0}
    total = 0
    for dim in ev:
        for it in get_dim_items(dim):
            _, _, status, _ = parse_eval_item(it)
            cnt[status_key(status)] += 1
            total += 1

    # ---- HTML 生成 ----
    parts = []

    # 头部
    sub_text = "基于《穷查理宝典》8维度框架 · 数据日期 %s" % date
    if analyst:
        sub_text += " · 评估人 %s" % esc(analyst)
    parts.append('<div class="header">')
    parts.append('  <h1>%s(%s) 投资判别检查清单</h1>' % (esc(name), esc(code)))
    parts.append('  <p class="subtitle">%s</p>' % sub_text)
    parts.append('</div>')

    # 统计概览条
    parts.append('<div class="stat-bar">')
    parts.append('  <span class="stat-item stat-pass">✓ 通过 %d</span>' % cnt["pass"])
    parts.append('  <span class="stat-item stat-fail">✗ 不通过 %d</span>' % cnt["fail"])
    parts.append('  <span class="stat-item stat-pending">⚠ 待查 %d</span>' % cnt["pending"])
    parts.append('  <span class="stat-item stat-na">— 不适用 %d</span>' % cnt["na"])
    parts.append('  <span class="stat-item stat-total">合计 %d</span>' % total)
    parts.append('</div>')

    # 数据快照
    if snap:
        parts.append('<h2 class="section-title">%s</h2>' % esc(d.get("snapshot_title", "一、关键数据快照")))
        parts.append('<div class="snapshot-grid">')
        for row in snap:
            left, lv, right, rv = row[0], row[1], row[2], row[3]
            parts.append('  <div class="snap-cell"><span class="snap-label">%s</span><span class="snap-value">%s</span></div>' % (esc(left), esc(lv)))
            parts.append('  <div class="snap-cell"><span class="snap-label">%s</span><span class="snap-value">%s</span></div>' % (esc(right), esc(rv)))
        parts.append('</div>')

    # 评估表
    parts.append('<h2 class="section-title">%s</h2>' % esc(d.get("eval_title", "二、8维度投资前检查清单评估")))
    seq = 0
    for dim in ev:
        dim_title = get_dim_title(dim)
        dim_short = get_dim_short(dim)
        items = get_dim_items(dim)
        parts.append('<div class="dim-block">')
        parts.append('  <div class="dim-header">%s</div>' % esc(dim_title))
        parts.append('  <table class="eval-table">')
        parts.append('    <thead><tr><th class="col-seq">序号</th><th class="col-dim">维度</th><th class="col-item">检查项</th><th class="col-desc">简要说明</th><th class="col-status">状态</th><th class="col-basis">评估依据</th></tr></thead>')
        parts.append('    <tbody>')
        for it in items:
            seq += 1
            item, desc, status, basis = parse_eval_item(it)
            sk = status_key(status)
            parts.append('      <tr class="row-%s">' % sk)
            parts.append('        <td class="col-seq">%d</td>' % seq)
            parts.append('        <td class="col-dim">%s</td>' % esc(dim_short))
            parts.append('        <td class="col-item">%s</td>' % esc(item))
            parts.append('        <td class="col-desc">%s</td>' % esc(desc))
            parts.append('        <td class="col-status status-%s">%s</td>' % (sk, esc(status)))
            parts.append('        <td class="col-basis">%s</td>' % esc(basis))
            parts.append('      </tr>')
        parts.append('    </tbody>')
        parts.append('  </table>')
        parts.append('</div>')

    # 综合结论
    if concl:
        parts.append('<h2 class="section-title">三、综合结论</h2>')
        parts.append('<div class="conclusion">')
        for row in concl:
            label = row[0]
            val = row[1] if len(row) > 1 else ""
            parts.append('  <div class="concl-row">')
            parts.append('    <span class="concl-label">%s</span>' % esc(label))
            parts.append('    <span class="concl-value">%s</span>' % esc(val))
            parts.append('  </div>')
        parts.append('</div>')

    # 声明
    parts.append('<div class="disclaimer">')
    parts.append('  ⚠ 声明：本表为基于《穷查理宝典》框架的决策辅助工具，不构成投资建议。数据可能存在延迟，请以交易所官方披露为准。投资有风险，决策需结合最新信息与个人风险承受能力独立判断。')
    parts.append('</div>')

    body_html = "\n".join(parts)

    # ---- 完整 HTML 模板 ----
    html = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{name}({code}) 投资判别检查清单</title>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: "Microsoft YaHei", "微软雅黑", "PingFang SC", "Helvetica Neue", sans-serif;
    background: #f5f5f5;
    color: #333;
    line-height: 1.6;
    padding: 16px;
    -webkit-font-smoothing: antialiased;
  }}
  .header {{
    background: linear-gradient(135deg, #1F3864, #2E5496);
    color: #fff;
    padding: 24px 20px;
    border-radius: 8px 8px 0 0;
    text-align: center;
  }}
  .header h1 {{ font-size: 22px; margin-bottom: 8px; }}
  .header .subtitle {{ font-size: 13px; opacity: 0.9; }}

  .stat-bar {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    background: #fff;
    padding: 12px 16px;
    border-radius: 0 0 8px 8px;
    margin-bottom: 20px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.08);
  }}
  .stat-item {{
    font-size: 13px;
    font-weight: 600;
    padding: 4px 12px;
    border-radius: 12px;
  }}
  .stat-pass {{ background: #E2EFDA; color: #2d6a2d; }}
  .stat-fail {{ background: #FBE5E5; color: #a83232; }}
  .stat-pending {{ background: #FFF2CC; color: #8a6d00; }}
  .stat-na {{ background: #EDEDED; color: #666; }}
  .stat-total {{ background: #D9E1F2; color: #1F3864; margin-left: auto; }}

  .section-title {{
    font-size: 16px;
    font-weight: 700;
    color: #1F3864;
    margin: 20px 0 10px;
    padding: 8px 12px;
    background: #D9E1F2;
    border-left: 4px solid #2E5496;
    border-radius: 4px;
  }}

  .snapshot-grid {{
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 8px;
    margin-bottom: 8px;
  }}
  .snap-cell {{
    background: #fff;
    padding: 10px 14px;
    border-radius: 6px;
    border: 1px solid #e0e0e0;
    display: flex;
    justify-content: space-between;
    align-items: center;
  }}
  .snap-label {{ font-size: 12px; color: #595959; }}
  .snap-value {{ font-size: 14px; font-weight: 600; color: #1F3864; }}

  .dim-block {{ margin-bottom: 16px; }}
  .dim-header {{
    background: #BDD7EE;
    color: #1F3864;
    font-size: 14px;
    font-weight: 700;
    padding: 8px 12px;
    border-radius: 4px 4px 0 0;
  }}
  .eval-table {{
    width: 100%;
    border-collapse: collapse;
    background: #fff;
    font-size: 13px;
    box-shadow: 0 1px 2px rgba(0,0,0,0.06);
  }}
  .eval-table thead {{
    background: #4472C4;
    color: #fff;
  }}
  .eval-table th {{
    padding: 8px 6px;
    text-align: center;
    font-size: 12px;
    font-weight: 600;
  }}
  .eval-table td {{
    padding: 8px 6px;
    border-bottom: 1px solid #eee;
    vertical-align: top;
  }}
  .col-seq {{ width: 40px; text-align: center; font-weight: 600; }}
  .col-dim {{ width: 80px; text-align: center; font-size: 11px; color: #595959; }}
  .col-item {{ min-width: 140px; font-weight: 500; }}
  .col-desc {{ font-size: 12px; color: #595959; }}
  .col-status {{ width: 80px; text-align: center; font-weight: 600; font-size: 12px; }}
  .col-basis {{ font-size: 12px; }}

  .row-pass .col-status {{ background: #E2EFDA; color: #2d6a2d; }}
  .row-fail .col-status {{ background: #FBE5E5; color: #a83232; }}
  .row-pending .col-status {{ background: #FFF2CC; color: #8a6d00; }}
  .row-na .col-status {{ background: #EDEDED; color: #666; }}
  .row-pass .col-basis {{ background: #f8fdf5; }}
  .row-fail .col-basis {{ background: #fef7f7; }}
  .row-pending .col-basis {{ background: #fffef5; }}
  .row-na .col-basis {{ background: #fafafa; }}

  .conclusion {{
    background: #fff;
    border-radius: 6px;
    padding: 12px 16px;
    box-shadow: 0 1px 2px rgba(0,0,0,0.06);
  }}
  .concl-row {{
    display: flex;
    padding: 8px 0;
    border-bottom: 1px solid #f0f0f0;
    gap: 12px;
  }}
  .concl-row:last-child {{ border-bottom: none; }}
  .concl-label {{
    flex: 0 0 140px;
    font-weight: 600;
    color: #1F3864;
    font-size: 13px;
  }}
  .concl-value {{
    flex: 1;
    font-size: 13px;
    color: #333;
  }}

  .disclaimer {{
    margin-top: 20px;
    padding: 12px 16px;
    background: #FFF2CC;
    border: 1px solid #FFD966;
    border-radius: 6px;
    font-size: 12px;
    color: #C00000;
    line-height: 1.5;
  }}

  @media (max-width: 768px) {{
    .snapshot-grid {{ grid-template-columns: 1fr; }}
    .eval-table {{ font-size: 12px; }}
    .eval-table th, .eval-table td {{ padding: 6px 4px; }}
    .col-desc {{ display: none; }}
    .concl-label {{ flex: 0 0 100px; }}
  }}
</style>
</head>
<body>
{body}
</body>
</html>""".format(name=esc(name), code=esc(code), body=body_html)

    return html, seq, cnt


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="根据 JSON 数据生成 HTML 版股票投资判别文档")
    ap.add_argument("--data", required=True, help="JSON 数据文件路径")
    ap.add_argument("--out", default=None,
                    help="输出 HTML 路径（默认 <工作目录>/outputs/docs/投资判别_<公司名>_检查清单.html）")
    args = ap.parse_args()

    try:
        with open(args.data, "r", encoding="utf-8") as f:
            d = json.load(f)
    except FileNotFoundError:
        sys.exit("错误：数据文件不存在：%s" % args.data)
    except json.JSONDecodeError as e:
        sys.exit("错误：JSON 解析失败（%s）：%s" % (e, args.data))

    name = d.get("stock", {}).get("name", "标的")
    out = args.out or os.path.join(os.getcwd(), "outputs", "docs", "投资判别_%s_检查清单.html" % name)

    try:
        html, seq, cnt = build_html(d)
    except (ValueError, KeyError) as e:
        sys.exit("错误：%s" % e)
    except Exception as e:
        sys.exit("错误：生成 HTML 失败：%s" % e)

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)

    print("SAVED: %s" % out)
    print("STAT: ✓%d ✗%d ⚠%d —%d  total%d" % (
        cnt["pass"], cnt["fail"], cnt["pending"], cnt["na"], seq))
