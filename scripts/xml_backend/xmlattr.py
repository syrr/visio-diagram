"""XML 属性的正则读写，单双引号都接受（XML 规范允许两种引号；Word/Visio 以外的工具常写单引号）。

只用于 docx/vsdx 部件里的简单定位与替换；结构化读取请用 ElementTree。
"""
import re

_VAL = r'[^"\']*'


def _pat(name, val=_VAL):
    # (?<![\w:.-]) 防止 Id 匹配到 r:id / RelId 之类；name 可带前缀（r:id、w:dxaOrig）
    return r'(?<![\w:.-])' + re.escape(name) + r'\s*=\s*(["\'])(' + val + r')\1'


def attr(s, name, val=_VAL):
    """取属性值；没有返回 None。val 可收窄（如 r'rId\\d+'）。"""
    m = re.search(_pat(name, val), s)
    return m.group(2) if m else None


def attrs(s, name, val=_VAL):
    return [m.group(2) for m in re.finditer(_pat(name, val), s)]


def set_attr(s, name, value, count=0, val=_VAL):
    """把属性改成 value，保留原引号。返回 (新串, 替换次数)。"""
    return re.subn(_pat(name, val), lambda m: f'{name}={m.group(1)}{value}{m.group(1)}', s, count=count)


def has_attr(s, name, value):
    return re.search(_pat(name, re.escape(value)), s) is not None


def rels_map(xml):
    """.rels 文本 → {Id: Target}。"""
    out = {}
    for r in re.findall(r'<Relationship\b[^>]*>', xml):
        i, t = attr(r, 'Id'), attr(r, 'Target')
        if i is not None and t is not None:
            out[i] = t
    return out
