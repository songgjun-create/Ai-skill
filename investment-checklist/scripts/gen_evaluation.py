# -*- coding: utf-8 -*-
"""
gen_evaluation.py — 根据 JSON 数据生成填好状态的股票投资判别 Excel
采用“数据与渲染分离”：WorkBuddy 生成 JSON 数据文件，本脚本负责渲染。

JSON 结构见 eval_example.json。字段：
  stock:        {"code","name","date"}
  snapshot_title: 数据快照区标题（可选，有默认）
  snapshot:     [[left,leftval,right,rightval], ...]
  eval_title:   评估区标题（可选，有默认）
  eval:         [[dim_title, [[item,desc,status,basis], ...]], ...]
  conclusion:   [[label,value,color_code], ...]  （color_code 可省略）

用法：
    python gen_evaluation.py --data eval_data.json --out "<输出路径>.xlsx"
    python gen_evaluation.py --data eval_data.json   # 默认输出到 outputs/docs/
"""
import argparse
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def fstatus(s):
    if s.startswith("✓"): return "E2EFDA"
    if s.startswith("✗"): return "FBE5E5"
    if s.startswith("⚠"): return "FFF2CC"
    return "EDEDED"


def build(d, out_path):
    stock=d["stock"]
    snap=d.get("snapshot",[])
    ev=d.get("eval",[])
    concl=d.get("conclusion",[])

    C_TITLE="1F3864"; C_SUB="2E5496"; C_DIM="D9E1F2"; C_DIM2="BDD7EE"
    C_HEAD="4472C4"; C_HEAD_FT="FFFFFF"; C_ALT="F2F6FC"; C_INFO="FFF2CC"; C_WARN="FCE4D6"
    F_TITLE=Font(name="微软雅黑",size=18,bold=True,color="FFFFFF")
    F_SUB=Font(name="微软雅黑",size=11,color="FFFFFF")
    F_HEAD=Font(name="微软雅黑",size=10.5,bold=True,color=C_HEAD_FT)
    F_BODY=Font(name="微软雅黑",size=10,color="333333")
    F_BODY_B=Font(name="微软雅黑",size=10,bold=True,color="333333")
    F_SMALL=Font(name="微软雅黑",size=9,color="595959")
    F_FOOT=Font(name="微软雅黑",size=9,color="808080",italic=True)
    F_CONCL=Font(name="微软雅黑",size=11,bold=True,color="C00000")
    thin=Side(style="thin",color="BFBFBF")
    B_ALL=Border(left=thin,right=thin,top=thin,bottom=thin)
    A_C=Alignment(horizontal="center",vertical="center",wrap_text=True)
    A_L=Alignment(horizontal="left",vertical="center",wrap_text=True)
    A_LT=Alignment(horizontal="left",vertical="top",wrap_text=True)
    def fill(c): return PatternFill("solid",fgColor=c)

    wb=Workbook(); ws=wb.active; ws.title="投资判别"; ws.sheet_view.showGridLines=False
    for col,w in {"A":5,"B":15,"C":34,"D":30,"E":12,"F":44}.items():
        ws.column_dimensions[col].width=w

    name=stock.get("name",""); code=stock.get("code",""); date=stock.get("date","")
    # 标题
    ws.merge_cells("A1:F1")
    ws["A1"]="%s(%s) 投资判别检查清单"%(name,code)
    ws["A1"].font=F_TITLE; ws["A1"].fill=fill(C_TITLE); ws["A1"].alignment=A_C
    ws.row_dimensions[1].height=42
    ws.merge_cells("A2:F2")
    ws["A2"]="基于《穷查理宝典》8维度框架  ·  数据日期 %s  ·  本表为决策辅助，非投资建议"%date
    ws["A2"].font=F_SUB; ws["A2"].fill=fill(C_SUB); ws["A2"].alignment=A_C
    ws.row_dimensions[2].height=22

    # 数据快照
    r=3
    ws.merge_cells("A%d:F%d"%(r,r))
    ws.cell(row=r,column=1,value=d.get("snapshot_title","一、关键数据快照")).font=Font(name="微软雅黑",size=11,bold=True,color="1F3864")
    ws.cell(row=r,column=1).fill=fill(C_DIM); ws.cell(row=r,column=1).alignment=A_L
    ws.row_dimensions[r].height=24; r+=1
    for row in snap:
        left,lv,right,rv=row[0],row[1],row[2],row[3]
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2)
        ws.cell(row=r,column=1,value=left).font=F_BODY_B; ws.cell(row=r,column=1).fill=fill(C_INFO); ws.cell(row=r,column=1).alignment=A_L
        ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=3)
        ws.cell(row=r,column=3,value=lv).font=F_BODY; ws.cell(row=r,column=3).alignment=A_L
        ws.cell(row=r,column=4,value=right).font=F_BODY_B; ws.cell(row=r,column=4).fill=fill(C_INFO); ws.cell(row=r,column=4).alignment=A_L
        ws.merge_cells(start_row=r,start_column=5,end_row=r,end_column=6)
        ws.cell(row=r,column=5,value=rv).font=F_BODY; ws.cell(row=r,column=5).alignment=A_L
        for c in range(1,7): ws.cell(row=r,column=c).border=B_ALL
        ws.row_dimensions[r].height=22; r+=1
    r+=1

    # 评估表
    ws.merge_cells("A%d:F%d"%(r,r))
    ws.cell(row=r,column=1,value=d.get("eval_title","二、8维度投资前检查清单评估")).font=Font(name="微软雅黑",size=11,bold=True,color="FFFFFF")
    ws.cell(row=r,column=1).fill=fill(C_SUB); ws.cell(row=r,column=1).alignment=A_L
    ws.row_dimensions[r].height=26; r+=1
    header_row=r
    for i,h in enumerate(["序号","维度","检查项","简要说明","状态","评估依据 / 备注"],start=1):
        c=ws.cell(row=r,column=i,value=h); c.font=F_HEAD; c.fill=fill(C_HEAD); c.alignment=A_C; c.border=B_ALL
    ws.row_dimensions[r].height=28; r+=1

    seq=0; dtoggle=0
    for dim_title,items in ev:
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
        c=ws.cell(row=r,column=1,value=dim_title); c.font=Font(name="微软雅黑",size=11,bold=True,color="1F3864")
        c.fill=fill(C_DIM2 if dtoggle%2==0 else C_DIM); c.alignment=A_L; c.border=B_ALL
        ws.row_dimensions[r].height=26; dtoggle+=1; r+=1
        for idx,it in enumerate(items):
            seq+=1; item,desc,status,basis=it[0],it[1],it[2],it[3] if len(it)>3 else ""
            rf=C_ALT if idx%2==1 else "FFFFFF"; sc=fstatus(status)
            vals=[seq,dim_title.split("、")[1].split("(")[0] if "、" in dim_title else dim_title,item,desc,status,basis]
            for ci,v in enumerate(vals,start=1):
                cell=ws.cell(row=r,column=ci,value=v); cell.border=B_ALL
                if ci==5:
                    cell.fill=fill(sc); cell.font=F_BODY_B; cell.alignment=A_C
                elif ci==6:
                    cell.fill=fill(sc); cell.font=Font(name="微软雅黑",size=9.5,color="333333"); cell.alignment=A_LT
                else:
                    cell.fill=fill(rf)
                    if ci==1: cell.font=F_BODY_B; cell.alignment=A_C
                    elif ci==2: cell.font=F_SMALL; cell.alignment=A_C
                    elif ci==3: cell.font=F_BODY; cell.alignment=A_LT
                    elif ci==4: cell.font=Font(name="微软雅黑",size=9.5,color="595959"); cell.alignment=A_LT
            ws.row_dimensions[r].height=42; r+=1

    # 综合结论
    r+=1
    ws.merge_cells("A%d:F%d"%(r,r))
    c=ws.cell(row=r,column=1,value="三、综合结论"); c.font=Font(name="微软雅黑",size=12,bold=True,color="FFFFFF")
    c.fill=fill(C_SUB); c.alignment=A_C; ws.row_dimensions[r].height=30; r+=1

    for row in concl:
        label=row[0]; val=row[1] if len(row)>1 else ""
        color=row[2] if len(row)>2 else C_INFO
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2)
        lc=ws.cell(row=r,column=1,value=label); lc.font=F_BODY_B; lc.fill=fill(C_INFO); lc.alignment=A_L; lc.border=B_ALL
        ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=6)
        vc=ws.cell(row=r,column=3,value=val)
        vc.font=F_CONCL if color=="FFF2CC" else F_BODY; vc.fill=fill(color); vc.alignment=A_LT; vc.border=B_ALL
        ws.row_dimensions[r].height=30 if len(str(val))<40 else 48; r+=1

    r+=1
    ws.merge_cells("A%d:F%d"%(r,r))
    c=ws.cell(row=r,column=1,value="⚠ 声明：本表为基于《穷查理宝典》框架的决策辅助工具，不构成投资建议。数据可能存在延迟，请以交易所官方披露为准。投资有风险，决策需结合最新信息与个人风险承受能力独立判断。")
    c.font=Font(name="微软雅黑",size=9,color="C00000"); c.alignment=A_LT; ws.row_dimensions[r].height=34

    ws.freeze_panes="C%d"%(header_row+1)
    ws.page_setup.orientation=ws.ORIENTATION_LANDSCAPE; ws.page_setup.paperSize=ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_margins.left=0.3; ws.page_margins.right=0.3; ws.page_margins.top=0.4; ws.page_margins.bottom=0.4
    ws.print_title_rows="%d:%d"%(header_row,header_row)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)),exist_ok=True)
    wb.save(out_path)

    # 统计
    cnt={"✓":0,"✗":0,"⚠":0,"—":0}
    for _,items in ev:
        for it in items:
            for k in cnt:
                if it[2].startswith(k): cnt[k]+=1
    return seq,cnt


if __name__=="__main__":
    ap=argparse.ArgumentParser(description="根据 JSON 数据生成股票投资判别 Excel")
    ap.add_argument("--data",required=True,help="JSON 数据文件路径")
    ap.add_argument("--out",default=None,help="输出 Excel 路径（默认 <工作目录>/outputs/docs/投资判别_<公司名>_检查清单.xlsx）")
    args=ap.parse_args()
    with open(args.data,"r",encoding="utf-8") as f:
        d=json.load(f)
    name=d["stock"].get("name","标的")
    out=args.out or os.path.join(os.getcwd(),"outputs","docs","投资判别_%s_检查清单.xlsx"%name)
    seq,cnt=build(d,out)
    print("SAVED:",out)
    print("STAT:✓%d ✗%d ⚠%d —%d total%d"%(cnt["✓"],cnt["✗"],cnt["⚠"],cnt["—"],seq))
