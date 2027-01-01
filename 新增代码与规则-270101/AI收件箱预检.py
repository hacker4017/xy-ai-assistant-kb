# -*- coding: utf-8 -*-
"""AI收件箱只读预检（影子试跑用）：不移动、不改名、不删除、不写正式区。
AI收件箱地址只从同目录「分拣配置.json」读取；可用 --inbox 或环境变量 DSH_INBOX 临时覆盖。
输出：一张预检草稿表（.xlsx，宋体全边框无冻结窗格）到 02_处理中，供人工裁定；不自动放行。
"""
import os, sys, json, hashlib, argparse, datetime, re
import openpyxl
from openpyxl.styles import Font, Border, Side, Alignment
from pathlib import Path

HERE = Path(__file__).resolve().parent
BASE = HERE.parent
CFG = HERE / "分拣配置.json"

# 关键词按「总分类表.xlsx」01_总分类表判据；顺序即优先级（敏感/未知优先停）
RULES = [
  ("C13", "敏感薪资类敏感薪资类与个人敏感", "红灯", ["敏感薪资类","敏感薪资类","绩效发放","考勤核算","证件类","银行卡","个人明细"]),
  ("C11", "制度与受控文件", "红灯", ["受控","体系文件","程序文件","管理程序","STGK-JL","文件编号"]),
  ("C09", "预算与费用", "黄灯", ["预算","费用","电费","水费","维修费","轧账","扎账","月结","盘点通知"]),
  ("C08", "特种设备与安全", "黄灯", ["特种设备","注册代码","检验有效期","作业票","隐患排查","安全附件"]),
  ("C02", "月度报告", "黄灯", ["月度报告","月报","KPI"]),
  ("C01", "工作日报", "黄灯", ["工作日报","日报","工作记录","日报统计"]),
  ("C03", "维修记录与维修费用", "黄灯", ["维修","报修","故障统计","故障明细"]),
  ("C04", "巡检与公用工程", "黄灯", ["巡检","量化管理","奖励通知","公用工程","运行员"]),
  ("C05", "润滑记录", "黄灯", ["润滑","换油","油脂台账","用油量"]),
  ("C06", "备件与库存", "黄灯", ["备件","出入库","安全库存","盘点","领用"]),
  ("C07", "技术资料", "黄灯", ["手册","图纸","作业指导书","工艺","参数","选型","验收","合同","协议","serviceinfo","assy"]),
  ("C10", "汇报与总结", "黄灯", ["周报","周工作","月度总结","述职","管评","重点工作"]),
  ("C12", "模板与样表", "黄灯", ["模板","样表","样板","草案","防呆版"]),
  ("C14", "图片与扫描件", "黄灯", [".jpg",".jpeg",".png",".tif",".tiff",".bmp"]),
]

STOP_WORDS = ["副本","最终版","新版勿用","旧版","弃用","未经确认","待确认"]

def sha256(p):
    h=hashlib.sha256()
    with open(p,"rb") as f:
        for b in iter(lambda:f.read(1<<20),b""): h.update(b)
    return h.hexdigest()

def read_hint(p):
    """只读取少量正文/表头证据，不解析复杂格式、不写回。"""
    ext=p.suffix.lower()
    try:
        if ext in (".xlsx",".xlsm"):
            import zipfile, xml.etree.ElementTree as ET
            parts=[]
            with zipfile.ZipFile(p) as z:
                if "xl/sharedStrings.xml" in z.namelist():
                    root=ET.fromstring(z.read("xl/sharedStrings.xml"))
                    ns={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                    parts=[ "".join(t.text or "" for t in si.findall(".//m:t",ns)) for si in root.findall("m:si",ns) ]
            return " | ".join(parts[:40])
        if ext==".docx":
            import zipfile, xml.etree.ElementTree as ET
            with zipfile.ZipFile(p) as z:
                root=ET.fromstring(z.read("word/document.xml"))
                ns={"m":"http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                return " ".join((t.text or "") for t in root.findall(".//m:t",ns))[:1200]
        if ext==".txt" or ext==".md" or ext==".csv":
            return p.read_text(encoding="utf-8",errors="ignore")[:1200]
    except Exception as e:
        return "读取受限("+type(e).__name__+")"
    return ""

def classify(p):
    text=(p.name+" "+read_hint(p)).lower()
    for cid,name,channel,kws in RULES:
        hit=[k for k in kws if k in text]
        if hit:
            reason="命中"+name+"判据："+",".join(hit[:4])
            if channel=="黄灯":
                bad=[w for w in STOP_WORDS if w in p.name.lower()]
                if bad:
                    reason+="；且文件名含风险词："+",".join(bad)
            return cid,name,channel,reason
    return "C15","未知/新类别","黄灯","总分类表无匹配，不猜，请用户裁定"

def main():
    ap=argparse.ArgumentParser(description="AI收件箱只读预检（影子试跑）")
    ap.add_argument("--inbox",default=None,help="临时覆盖配置中的AI收件箱地址")
    ap.add_argument("--out",default=None,help="草稿表输出路径（默认 02_处理中）")
    args=ap.parse_args()
    cfg=json.loads(CFG.read_text(encoding="utf-8"))
    inbox=Path(args.inbox or os.environ.get("DSH_INBOX") or cfg["AI收件箱"])
    if not inbox.is_dir():
        print("AI收件箱不存在或不是文件夹："+str(inbox)); return 2
    files=sorted([p for p in inbox.rglob("*") if p.is_file()],key=lambda x:str(x))
    rows=[]
    for p in files:
        cid,name,channel,reason=classify(p)
        try: h=sha256(p); size=p.stat().st_size
        except Exception as e: h="读取失败:"+type(e).__name__; size=-1
        rows.append([str(p.relative_to(inbox)),p.suffix,size,h,cid,name,channel,reason,"未裁定·原件未动"])
    ts=datetime.datetime.now().strftime("%y%m%d-%H%M")
    out=Path(args.out) if args.out else (BASE/"02_处理中"/("AI收件箱预检草稿-"+ts+".xlsx"))
    out.parent.mkdir(parents=True,exist_ok=True)
    wb=openpyxl.Workbook()
    ws=wb.active; ws.title="AI收件箱预检草稿"
    heads=["相对路径","扩展名","字节","SHA256","分类ID","大类","建议通道","判据","状态"]
    ws.append(heads)
    for r in rows: ws.append(r)
    thin=Side(style="thin",color="000000"); border=Border(left=thin,right=thin,top=thin,bottom=thin)
    bold=Font(name="宋体",size=10,bold=True); font=Font(name="宋体",size=10)
    align=Alignment(wrap_text=True,vertical="center")
    for c in range(1,len(heads)+1):
        cell=ws.cell(1,c); cell.font=bold; cell.border=border; cell.alignment=align
    for col,w in zip("ABCDEFGHI",[36,10,12,66,9,20,11,46,18]):
        ws.column_dimensions[col].width=w
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font=font; cell.border=border; cell.alignment=align
    ws.freeze_panes=None
    wb.save(out)
    n_red=sum(1 for r in rows if r[6]=="红灯")
    n_yel=sum(1 for r in rows if r[6]=="黄灯")
    n_grn=sum(1 for r in rows if r[6]=="绿灯")
    print("AI收件箱："+str(inbox)+"｜只读扫描 "+str(len(rows))+" 件｜红灯 "+str(n_red)+" 黄灯 "+str(n_yel)+" 绿灯 "+str(n_grn))
    print("草稿表："+str(out)+"（未动任何原件，未自动放行）")
    return 0

if __name__=="__main__":
    sys.exit(main())
