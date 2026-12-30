# -*- coding: utf-8 -*-
"""AI岗位助理 通用环境检查、建骨架与自检脚本（v1.1，2026-12-30）

用法（大白话）：
  查环境：    python 自检与建骨架脚本-通用-261230.py --查环境
  建目录骨架：python 自检与建骨架脚本-通用-261230.py --建骨架 D:\\设备管理助理
  交付自检：  python 自检与建骨架脚本-通用-261230.py --自检   D:\\设备管理助理

自检只查三样（查完逐条报，不猜、不替人改）：
  1) 标准目录骨架在不在；
  2) 目录下所有 .xlsx 是否设了冻结窗格（设了就报不合格）；
  3) 确认闸文件夹里有没有 xlsx 文件。
退出码：0 全部通过；1 有不合格项。
"""
import argparse
import os
import sys
import tempfile
from pathlib import Path

SKELETON = [
    r'00_模板',
    r'01_台账与主数据',
    r'02_周期记录',
    r'03_异常与问题',
    r'04_外协与采购',
    r'05_安全与证照',
    r'06_行政与会议',
    r'10_输出\晨报',
    r'10_输出\周清单',
    r'10_输出\月报',
    r'10_输出\催办草稿',
    r'10_输出\检修计划',
    r'10_输出\会议纪要',
    r'10_输出\临时检索',
    r'15_资料清分\01_来料批次',
    r'15_资料清分\02_处理中',
    r'15_资料清分\03_人工确认闸',
    r'15_资料清分\04_归档索引',
    r'15_资料清分\05_清分日志',
    r'15_资料清分\06_放行记录',
    r'15_资料清分\07_归档',
    r'16_技术资料\01_图纸',
    r'16_技术资料\02_手册',
    r'16_技术资料\03_作业指导书',
    r'99_敏感隔离',
]


def _writable(folder: Path):
    """实测能否在指定目录新建并删掉一个临时文件。"""
    try:
        folder.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(prefix='.环境测试_', suffix='.tmp', dir=str(folder), delete=True) as fh:
            fh.write(b'ok')
            fh.flush()
        return True, ''
    except Exception as exc:  # noqa: BLE001
        return False, str(exc)


def check_env():
    """只检查、不安装、不改环境；逐项报实测结果。"""
    print('=== 环境检查开始（只查不改） ===')
    problems = []

    py_ok = sys.version_info >= (3, 10)
    print(f'1) Python：{sys.version.split()[0]}（{"合格，3.10 以上" if py_ok else "不合格，需要 3.10 以上"}）；位置：{sys.executable}')
    if not py_ok:
        problems.append('Python 版本低于 3.10，请按《环境与依赖说明-261230.md》第三节安装')

    ox_ver = None
    try:
        import openpyxl  # noqa: F401
        ox_ver = getattr(openpyxl, '__version__', '未知版本')
    except Exception as exc:  # noqa: BLE001
        problems.append(f'缺 openpyxl（{exc}）；用 python -m pip install openpyxl 安装')
    if ox_ver:
        print(f'2) openpyxl：{ox_ver}（合格，可读写 xlsx）')

    cwd = Path.cwd()
    ok_cwd, err_cwd = _writable(cwd)
    if ok_cwd:
        print(f'3) 当前目录可新建文件：是（{cwd}）')
    else:
        print(f'3) 当前目录可新建文件：否（{cwd}）；原因：{err_cwd}')
        problems.append(f'当前目录不可写：{cwd}，请换到有权限的目录再建骨架')

    script_dir = Path(__file__).resolve().parent
    ok_script, err_script = _writable(script_dir)
    print(f'4) 脚本所在目录可写：{"是" if ok_script else "否"}（{script_dir}）')
    if not ok_script:
        print(f'   （不影响运行；提示：{err_script}）')

    print('5) 可选知识库接口：本包不包含，有本岗位接口和口令时另行配置；没有不影响骨架、模板和日常运转。')

    if problems:
        print('=== 环境检查结论：有缺项 ===')
        for i, item in enumerate(problems, 1):
            print(f'  {i}. {item}')
        return 1
    print('=== 环境检查结论：通过，可以建骨架和跑自检 ===')
    return 0


def build(root: Path):
    root.mkdir(parents=True, exist_ok=True)
    made = 0
    for rel in SKELETON:
        p = root / rel
        if not p.exists():
            p.mkdir(parents=True, exist_ok=True)
            made += 1
    print(f'建骨架完成：根目录 {root}，应有 {len(SKELETON)} 个目录，新建 {made} 个，已存在 {len(SKELETON) - made} 个；不覆盖任何已有文件。')


def check_freeze(path: Path):
    """返回 (工作表名, 冻结位置) 列表；打不开返回特殊标记。"""
    try:
        import openpyxl
    except Exception as exc:  # noqa: BLE001
        return [('__IMPORT_ERROR__', str(exc))]
    bad = []
    try:
        wb = openpyxl.load_workbook(path, read_only=False, data_only=True)
    except Exception as exc:  # noqa: BLE001
        return [('__OPEN_ERROR__', str(exc))]
    for ws in wb.worksheets:
        if ws.freeze_panes:
            bad.append((ws.title, str(ws.freeze_panes)))
    wb.close()
    return bad


def check(root: Path):
    problems = []
    print(f'=== 自检开始：{root}')
    if not root.exists():
        print('不合格：根目录不存在')
        return 1
    missing = [rel for rel in SKELETON if not (root / rel).exists()]
    if missing:
        problems.append(f'缺目录 {len(missing)} 个：' + '、'.join(missing))
    else:
        print(f'1) 标准目录骨架：{len(SKELETON)}/{len(SKELETON)} 齐')

    gate_dir = root / r'15_资料清分\03_人工确认闸'
    gate_xlsx = list(gate_dir.glob('*.xlsx')) if gate_dir.exists() else []
    if not gate_xlsx:
        problems.append(r'确认闸目录里没有 .xlsx 文件（15_资料清分\03_人工确认闸）')
    else:
        print(f'2) 确认闸 xlsx：{len(gate_xlsx)} 个（' + '、'.join(p.name for p in gate_xlsx) + '）')

    xlsx_files = [p for p in root.rglob('*.xlsx') if not p.name.startswith('~$')]
    freeze_bad = []
    open_bad = []
    for p in xlsx_files:
        hits = check_freeze(p)
        for sn, where in hits:
            if sn == '__OPEN_ERROR__':
                open_bad.append(f'{p.relative_to(root)}：{where}')
            elif sn == '__IMPORT_ERROR__':
                open_bad.append(f'读取 xlsx 缺 openpyxl：{where}')
            else:
                freeze_bad.append(f'{p.relative_to(root)} 的页「{sn}」冻结于 {where}')
    if open_bad:
        problems.append('打不开的 xlsx：' + '；'.join(open_bad[:5]))
    if freeze_bad:
        problems.append(f'设了冻结窗格的 xlsx 页 {len(freeze_bad)} 处：' + '；'.join(freeze_bad[:8]))
    else:
        print(f'3) 冻结窗格检查：扫描 {len(xlsx_files)} 份 xlsx，设冻结的 0 处')

    if problems:
        print('=== 自检不合格：')
        for i, item in enumerate(problems, 1):
            print(f'  {i}. {item}')
        return 1
    print('=== 自检全部通过')
    return 0


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='AI岗位助理 通用环境检查、建骨架与自检脚本')
    ap.add_argument('--查环境', dest='env_check', action='store_true', help='只查本机 Python、openpyxl 和目录写入权限，不安装、不改文件')
    ap.add_argument('--建骨架', dest='build_root', help='按标准目录骨架新建目录（不覆盖已有文件）')
    ap.add_argument('--自检', dest='check_root', help='对已搭好的助理目录做交付自检')
    args = ap.parse_args()
    rc = 0
    if args.env_check:
        rc = check_env()
    if args.build_root:
        build(Path(args.build_root))
    if args.check_root:
        rc = check(Path(args.check_root))
    if args.env_check or args.build_root or args.check_root:
        sys.exit(rc)
    ap.print_help()