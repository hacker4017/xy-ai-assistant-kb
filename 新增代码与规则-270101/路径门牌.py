# -*- coding: utf-8 -*-
"""交付目录总门牌：常驻脚本统一从这里取路径，不各自写死。

auto  = 读《交付门牌.json》里的 当前交付目录（平时用这个）
fixed = 读《交付门牌.json》里的 写死覆盖（钉死绝对路径，演练或临时转移时用）
改门牌只改《交付门牌.json》一处，或跑 改交付门牌.py。
"""
import datetime
import json
import os

DOOR = r'<总纲根>\交付门牌.json'


def load():
    with open(DOOR, 'r', encoding='utf-8') as f:
        return json.load(f)


def get_dir(sub='', fixed=None):
    cfg = load()
    if fixed:
        base = fixed
    elif cfg.get('模式') == 'fixed' and cfg.get('写死覆盖'):
        base = cfg['写死覆盖']
    else:
        base = cfg['当前交付目录']
    return os.path.join(base, sub) if sub else base


def get(sub=''):
    return get_dir(sub)


def set_dir(path, mode='auto', note=''):
    cfg = load()
    old = cfg.get('当前交付目录', '')
    cfg['当前交付目录'] = path
    cfg['模式'] = mode
    cfg['写死覆盖'] = path if mode == 'fixed' else ''
    if old and old != path:
        cfg.setdefault('变更记录', []).append({
            '日期': datetime.date.today().isoformat(),
            '从': old, '到': path,
            '依据': note or '人工改门牌'
        })
    with open(DOOR, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    return get_dir()


def resolve_report():
    cfg = load()
    base = get_dir()
    return {
        '门牌本': DOOR,
        '模式': cfg.get('模式'),
        '当前交付目录': base,
        '文档报告': get_dir('文档报告'),
        '_备份': get_dir('_备份'),
        '目录已存在': os.path.isdir(base),
        '旧交付目录': cfg.get('旧交付目录'),
        '写死覆盖': cfg.get('写死覆盖') or '（未启用）',
    }


if __name__ == '__main__':
    import pprint
    pprint.pprint(resolve_report(), sort_dicts=False)
