# -*- coding: utf-8 -*-
"""一键改交付门牌（以后改名或搬文件夹只跑这一支）。

用法：
  python 改交付门牌.py --check                     只看当前门牌和各解析路径
  python 改交付门牌.py "<盘符>\\AI交付"                  把当前交付目录改成新位置（自动档）
  python 改交付门牌.py --fixed "<盘符>\\临时位置"         钉死绝对路径（固定档，演练/临时转移）
  python 改交付门牌.py --auto                       从固定档切回自动档
  python 改交付门牌.py --link                       在旧门牌处建指路牌（要求旧路径已腾空）
  python 改交付门牌.py --unlink                     撤掉旧门牌指路牌（不删目标内容）
"""
import argparse
import datetime
import os
import shutil
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import 路径门牌 as door


def link_line(old):
    if not os.path.isdir(old):
        return ''
    r = subprocess.run(['cmd', '/c', 'dir', '/AL', os.path.dirname(old)],
                       capture_output=True, text=True, encoding='mbcs', errors='ignore')
    name = os.path.basename(old).lower()
    for line in r.stdout.splitlines():
        if '<JUNCTION>' in line and name in line.lower():
            return line
    return ''


def backup_door():
    ts = datetime.datetime.now().strftime('%y%m%d-%H%M')
    bak = door.DOOR + '.bak_' + ts
    shutil.copy2(door.DOOR, bak)
    return bak


def make_link(old, new):
    if os.path.exists(old):
        raise SystemExit('旧门牌已存在，不能建指路牌，先腾空：' + old)
    if not os.path.isdir(new):
        raise SystemExit('新交付目录不存在：' + new)
    r = subprocess.run(['cmd', '/c', 'mklink', '/J', old, new],
                       capture_output=True, text=True, encoding='mbcs', errors='ignore')
    if r.returncode != 0:
        raise SystemExit('建指路牌失败：' + (r.stdout + r.stderr).strip())
    print('指路牌已建：' + (r.stdout + r.stderr).strip())


def remove_link(old):
    if not link_line(old):
        raise SystemExit('旧门牌不是指路牌，不动：' + old)
    os.rmdir(old)
    print('指路牌已撤：' + old)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('path', nargs='?', help='新的交付目录')
    ap.add_argument('--fixed', help='钉死绝对路径')
    ap.add_argument('--auto', action='store_true', help='从固定档切回自动档')
    ap.add_argument('--check', action='store_true', help='只查看')
    ap.add_argument('--link', action='store_true', help='建旧门牌指路牌')
    ap.add_argument('--unlink', action='store_true', help='撤旧门牌指路牌')
    a = ap.parse_args()
    cfg = door.load()
    old = cfg.get('旧交付目录', r'<交付根>')
    if a.check:
        pass
    elif a.fixed:
        print('门牌本备份：' + backup_door())
        door.set_dir(a.fixed, 'fixed', '用户固定档指定：' + a.fixed)
    elif a.auto:
        print('门牌本备份：' + backup_door())
        door.set_dir(cfg['当前交付目录'], 'auto', '切回自动档')
    elif a.path:
        print('门牌本备份：' + backup_door())
        door.set_dir(a.path, 'auto', '用户改门牌指定：' + a.path)
    elif a.link:
        make_link(old, door.get_dir())
    elif a.unlink:
        remove_link(old)
    else:
        ap.print_help()
        return
    import pprint
    pprint.pprint(door.resolve_report(), sort_dicts=False)
    print('旧门牌指路牌：' + (link_line(old).strip() or '无'))


if __name__ == '__main__':
    main()
