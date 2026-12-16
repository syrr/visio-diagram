"""Tiny diagram DSL -> Visio page XML + PNG preview. Units mm, origin top-left, y down."""
import math
import os
from PIL import Image, ImageDraw, ImageFont
from xml.sax.saxutils import escape
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from font_support import DEFAULT_CJK_FONT as _DEFAULT_CJK, DEFAULT_LATIN_FONT as _DEFAULT_LATIN
from theme import XML_PALETTES as _XML_PALETTES, xml_palette as _xml_palette

def _find_fonts():
    """PNG 预览用的中文字体（Visio XML 里写 ASIAN 指定的字体族）。
    优先用 font_support 按操作系统选取的默认字体（可通过 VISIO_FONT_CJK(_BOLD)_FILE
    覆盖）；保留 VISIO_KIT_FONT_R/B 旧变量兼容。返回 ((常规路径, ttc序号), (粗体路径, ttc序号))。"""
    from theme import font_file

    def _pick(bold):
        path = font_file(os.environ.get('VISIO_FONT_CJK', _DEFAULT_CJK), bold=bold)
        if path:
            return path
        env_r, env_b = os.environ.get('VISIO_KIT_FONT_R'), os.environ.get('VISIO_KIT_FONT_B')
        if bold and env_b:
            return env_b
        if env_r:
            return env_r
        raise RuntimeError(
            '找不到中文字体：请安装系统 CJK 字体，或设置 VISIO_FONT_CJK_FILE / '
            'VISIO_FONT_CJK_BOLD_FILE（旧变量 VISIO_KIT_FONT_R / VISIO_KIT_FONT_B 仍支持）')

    # Noto Sans CJK .ttc 第 0 个是日文字形，简体中文取第 2 个
    chosen = os.environ.get('VISIO_FONT_CJK', _DEFAULT_CJK)
    idx = 2 if 'NotoSansCJK' in chosen.replace(' ', '') else 0
    idx = int(os.environ.get('VISIO_KIT_FONT_INDEX', str(idx)))
    return (_pick(False), idx), (_pick(True), idx)


FONT_R = FONT_B = None


def _fonts():
    global FONT_R, FONT_B
    if FONT_R is None:
        FONT_R, FONT_B = _find_fonts()
    return FONT_R, FONT_B


def _font(bold, px):
    path, idx = _fonts()[1 if bold else 0]
    return ImageFont.truetype(path, px, index=idx)


LATIN = _DEFAULT_LATIN
ASIAN = os.environ.get('VISIO_FONT_CJK', _DEFAULT_CJK)

# palette —— 唯一来源是 scripts/theme.py 的 XML_PALETTES（与 COM 主题共用注册表）。
# 下面几个名字只为兼容旧代码保留，值即默认主题 tech-cn 的对应色。
NAVY = '#1F3864'
BLUE = '#2F5597'
LINE = '#2E5C8A'
GRAY = '#7F7F7F'
TXT = '#1A1A1A'

# 默认主题 tech-cn 的样式表（原有值，原样保留；新主题见 theme.XML_PALETTES）
STYLES = _xml_palette('tech-cn')['styles']
DEFAULT_THEME = 'tech-cn'
_default_theme = None   # 由 set_default_theme()（即 --theme）显式设置；None = 未设置


def set_default_theme(name):
    """供 build_vsdx.py / build_docx.py 的 --theme 使用：之后新建的 Fig 默认用该主题。
    显式传 theme= 的 Fig 不受影响。未知主题名立即报错。"""
    global _default_theme
    if name is not None:
        _xml_palette(name)  # 校验名字
    _default_theme = name   # None = 清除，回到 VISIO_THEME / tech-cn


def get_default_theme():
    """优先级：set_default_theme()/--theme > 环境变量 VISIO_THEME > tech-cn。"""
    return _default_theme or os.environ.get('VISIO_THEME') or DEFAULT_THEME


def list_themes():
    return sorted(_XML_PALETTES)


class Fig:
    def __init__(self, W, H, theme=None):
        # theme：主题名（'tech-cn' 默认）、Theme 实例，或 None（用默认主题，
        # 可由 set_default_theme() / build 脚本的 --theme / 环境变量 VISIO_THEME 改）
        if theme is None:
            theme = get_default_theme()
        if hasattr(theme, 'name'):
            theme = theme.name
        self.theme = theme
        self.palette = _xml_palette(theme)
        self.styles = self.palette['styles']
        self.W, self.H = W, H
        self.items = []  # draw order
        self.boxes = {}

    # ---- primitives
    def box(self, id, x, y, w, h, text='', style='node', align='c', r=0, size=None, bold=None, valign='m',
            shape='rect'):
        # shape：'rect'（默认）/ 'ellipse' / 'diamond'（判定）/ 'cylinder'（数据库、存储）。
        # 非矩形只在四边中点设连接点（圆柱左右边可取任意 f），见 anchor()。
        if shape not in SHAPES:
            raise ValueError(f"shape 只能是 {' / '.join(SHAPES)}，收到 {shape!r}")
        if shape != 'rect' and r:
            raise ValueError(f'圆角 r 只对矩形有效，{shape} 不支持')
        if align not in ('l', 'c', 'r'):
            raise ValueError(f"align 只能是 'l' / 'c' / 'r'，收到 {align!r}")
        if valign not in ('t', 'm', 'b'):
            raise ValueError(f"valign 只能是 't' / 'm' / 'b'，收到 {valign!r}")
        if style not in self.styles:
            raise ValueError(f'未知样式 {style!r}，可选：{", ".join(self.styles)}')
        if id and id in self.boxes:
            raise ValueError(f'形状 id {id!r} 重复')
        b = dict(kind='box', id=id, x=x, y=y, w=w, h=h, text=text, style=style, align=align, r=r,
                 size=size, bold=bold, valign=valign, shape=shape)
        self.items.append(b)
        if id:
            self.boxes[id] = b
        return b

    def ellipse(self, id, x, y, w, h, text='', style='node', **kw):
        return self.box(id, x, y, w, h, text, style, shape='ellipse', **kw)

    def diamond(self, id, x, y, w, h, text='', style='node', **kw):
        return self.box(id, x, y, w, h, text, style, shape='diamond', **kw)

    def cylinder(self, id, x, y, w, h, text='', style='node', **kw):
        return self.box(id, x, y, w, h, text, style, shape='cylinder', **kw)

    def text(self, x, y, w, h, text, style='text', align='c', size=None, bold=None, valign='m'):
        return self.box(None, x, y, w, h, text, style, align, 0, size, bold, valign)

    def container(self, id, x, y, w, h, title, dashed=False, band=True, tw=None, fill=None, line=None, lw=0.75,
                  band_style='band', title_pos='tl', title_w=None, title_style='title', title_size=None):
        """分组框。band=True：左上角色块标题带（独立形状）。
        band=False：标题直接写在分组框矩形自身的文字里（与在 Visio 中改矩形文字、设对齐方式一致），
        title_pos 取 'tl' 'ml' 'bl' 'tc' 'tr'（左上/左中/左下/中上/右上）；
        title_w（mm）给定时文字块宽度限定为左侧 title_w 宽的一栏、栏内居中（如分层架构左侧层名）。"""
        if id and id in self.boxes:
            raise ValueError(f'形状 id {id!r} 重复')
        if title_pos not in TITLE_POS:
            raise ValueError(f'title_pos 只能是 {"/".join(TITLE_POS)}，收到 {title_pos!r}')
        if title_style not in self.styles:
            raise ValueError(f'未知样式 {title_style!r}')
        c = dict(kind='container', id=id, x=x, y=y, w=w, h=h, title=title, dashed=dashed, band=band,
                 fill=fill or self.palette['container_fill'], line=line or self.palette['container_line'], lw=lw,
                 title_pos=title_pos, title_w=title_w, title_style=title_style, title_size=title_size)
        self.items.append(c)
        if id:
            self.boxes[id] = c
        if title and band:
            bw = tw or max(30, len(title) * 3.6 + 8)
            self.box(None, x, y, bw, 6.5, title, band_style, 'c', 0)['band_of'] = id
        return c

    def anchor(self, id, side, f=0.5):
        if id not in self.boxes:
            raise KeyError(f'未定义的形状 id {id!r}（先用 box()/container() 创建，再连线）')
        if side not in ('t', 'b', 'l', 'r'):
            raise ValueError(f"side 只能是 't' / 'b' / 'l' / 'r'，收到 {side!r}")
        b = self.boxes[id]
        x, y, w, h = b['x'], b['y'], b['w'], b['h']
        shp = b.get('shape', 'rect')
        if shp != 'rect' and abs(f - 0.5) > 1e-9:
            if shp == 'cylinder' and side in 'lr':
                k = cyl_cap(w, h) / h
                if not (k <= f <= 1 - k):
                    raise ValueError(f'圆柱 {id!r} 左右边的 f 须在 {k:.2f}~{1 - k:.2f} 之间（避开顶/底椭圆），收到 {f}')
            else:
                raise ValueError(f'{shp} {id!r} 的 {side} 边只有中点连接点（f=0.5），收到 f={f}')
        return {'t': (x + w * f, y), 'b': (x + w * f, y + h), 'l': (x, y + h * f), 'r': (x + w, y + h * f)}[side]

    def line(self, pts, dashed=False, arrow='end', color=None, label=None, lpos=None, lw=1.0, src=None, dst=None,
             label_size=8.0):
        """label 是连接线自身的文字（与 Visio 动态连接线相同：TxtPin 引用 Controls.TextPosition，
        选中连线有黄色控制点可拖动文字）。文字中心总在连线上：默认取路径长度中点；
        给 lpos 时取连线上离 lpos 最近的点（只用来选落在哪一段、段上哪里）。"""
        if len(pts) < 2:
            raise ValueError(f'连线至少需要 2 个点，收到 {len(pts)} 个')
        if label:
            lpos = _on_path(pts, lpos)
        l = dict(kind='line', pts=pts, dashed=dashed, arrow=arrow, color=color or (self.palette['conn_dashed'] if dashed else self.palette['conn_line']), lw=lw,
                 src=src, dst=dst, label=label, lpos=lpos, label_size=label_size)
        self.items.append(l)
        return l

    def conn(self, a, sa, b, sb, fa=0.5, fb=0.5, via=None, mid=None, **kw):
        p0 = self.anchor(a, sa, fa)
        p1 = self.anchor(b, sb, fb)
        if via is not None:
            pts = [p0] + via + [p1]
        elif sa in 'tb' and sb in 'tb':
            if abs(p0[0] - p1[0]) < 0.05:
                pts = [p0, p1]
            else:
                my = mid if mid is not None else (p0[1] + p1[1]) / 2
                pts = [p0, (p0[0], my), (p1[0], my), p1]
        elif sa in 'lr' and sb in 'lr':
            if abs(p0[1] - p1[1]) < 0.05:
                pts = [p0, p1]
            else:
                mx = mid if mid is not None else (p0[0] + p1[0]) / 2
                pts = [p0, (mx, p0[1]), (mx, p1[1]), p1]
        elif sa in 'tb':
            pts = [p0, (p0[0], p1[1]), p1]
        else:
            pts = [p0, (p1[0], p0[1]), p1]
        return self.line(pts, src=a, dst=b, **kw)

    def legend(self, x, y, entries):
        # entries: list of (label, dashed, color)
        cx = x
        for lab, dashed, col in entries:
            self.line([(cx, y), (cx + 10, y)], dashed=dashed, color=col)
            self.text(cx + 11.5, y - 2.5, textwidth(lab, 8) + 2, 5, lab, 'note', 'l')
            cx += 11.5 + textwidth(lab, 8) + 8

    # ---- outputs
    def render_png(self, path, S=9.0):
        W, H = int(self.W * S), int(self.H * S)
        img = Image.new('RGB', (W, H), 'white')
        d = ImageDraw.Draw(img)
        P = lambda p: (p[0] * S, p[1] * S)
        for it in self.items:
            if it['kind'] == 'container':
                x0, y0, x1, y1 = it['x'] * S, it['y'] * S, (it['x'] + it['w']) * S, (it['y'] + it['h']) * S
                if it['dashed']:
                    dashed_poly(d, [(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)], self.palette['container_line'], max(1, int(0.75 * 0.3528 * S)), S)
                else:
                    d.rectangle([x0, y0, x1, y1], fill=it['fill'], outline=it['line'], width=max(1, round(it.get('lw', 0.75) * 0.3528 * S)))
                if it['title'] and not it['band']:
                    _, _, _, tc, bold, size, _ = self.styles[it['title_style']]
                    sz = it['title_size'] or size
                    fnt = _font(bold, int(round(sz * 0.3528 * S)))
                    lines = it['title'].split('\n')
                    lh = sz * 0.3528 * 1.25 * S
                    tot = lh * len(lines)
                    va, ha = TITLE_POS[it['title_pos']]
                    ty = {'t': y0 + 1.0 * S, 'm': (y0 + y1) / 2 - tot / 2, 'b': y1 - 1.0 * S - tot}[va]
                    if it['title_w']:
                        xa, anc = x0 + it['title_w'] * S / 2, 'mm'
                    else:
                        xa, anc = {'l': (x0 + 1.5 * S, 'lm'), 'c': ((x0 + x1) / 2, 'mm'), 'r': (x1 - 1.5 * S, 'rm')}[ha]
                    for i, ln in enumerate(lines):
                        d.text((xa, ty + lh * (i + 0.5)), ln, font=fnt, fill=tc, anchor=anc)
            elif it['kind'] == 'box':
                fill, line, dash, tc, bold, size, lw = self.styles[it['style']]
                x0, y0, x1, y1 = it['x'] * S, it['y'] * S, (it['x'] + it['w']) * S, (it['y'] + it['h']) * S
                rr = it['r'] * S
                wpx = max(1, round(lw * 0.3528 * S))
                shp = it.get('shape', 'rect')
                if shp == 'rect':
                    if fill:
                        d.rounded_rectangle([x0, y0, x1, y1], radius=rr, fill=fill)
                    if line:
                        if dash:
                            dashed_poly(d, [(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)], line, wpx, S)
                        else:
                            d.rounded_rectangle([x0, y0, x1, y1], radius=rr, outline=line, width=wpx)
                else:
                    outline, extra = shape_outline(shp, x0, y0, x1 - x0, y1 - y0, cyl_cap(it['w'], it['h']) * S)
                    if fill:
                        d.polygon(outline, fill=fill)
                    if line:
                        for pl in [outline + [outline[0]]] + extra:
                            if dash:
                                dashed_poly(d, pl, line, wpx, S)
                            else:
                                d.line(pl, fill=line, width=wpx, joint='curve')
                if it['text']:
                    sz = it['size'] or size
                    bd = it['bold'] if it['bold'] is not None else bold
                    fnt = _font(bd, int(round(sz * 0.3528 * S)))
                    lines = it['text'].split('\n')
                    lh = sz * 0.3528 * 1.25 * S
                    tot = lh * len(lines)
                    if it['valign'] == 't':
                        ty = y0 + 1.2 * S
                    elif it.get('shape') == 'cylinder':      # 文字放在顶盖以下的柱身
                        ty = (y0 + 2 * cyl_cap(it['w'], it['h']) * S + y1) / 2 - tot / 2
                    elif it['valign'] == 'b':
                        ty = y1 - 1.2 * S - tot
                    else:
                        ty = (y0 + y1) / 2 - tot / 2
                    for i, ln in enumerate(lines):
                        yy = ty + lh * (i + 0.5)
                        if it['align'] == 'l':
                            d.text((x0 + 1.5 * S, yy), ln, font=fnt, fill=tc, anchor='lm')
                        elif it['align'] == 'r':
                            d.text((x1 - 1.5 * S, yy), ln, font=fnt, fill=tc, anchor='rm')
                        else:
                            d.text(((x0 + x1) / 2, yy), ln, font=fnt, fill=tc, anchor='mm')
            elif it['kind'] == 'line':
                pts = [P(p) for p in it['pts']]
                wpx = max(1, round(it['lw'] * 0.3528 * S * 1.0))
                if it['dashed']:
                    dashed_poly(d, pts, it['color'], wpx, S)
                else:
                    d.line(pts, fill=it['color'], width=wpx, joint='curve')
                ah = 2.2 * S
                if it.get('label'):
                    ls = it.get('label_size', 8.0)
                    fnt = _font(False, int(round(ls * 0.3528 * S)))
                    lx, ly = P(it['lpos'])
                    llines = it['label'].split('\n')
                    tw = (max(textwidth(t, ls) for t in llines) + 1.0) * S
                    lh = ls * 0.3528 * 1.25 * S
                    th = lh * len(llines)
                    d.rectangle([lx - tw / 2, ly - th / 2, lx + tw / 2, ly + th / 2], fill='#FFFFFF')
                    for i, t in enumerate(llines):
                        d.text((lx, ly - th / 2 + lh * (i + 0.5)), t, font=fnt, fill=self.palette['label_text'], anchor='mm')
                if it['arrow'] in ('end', 'both'):
                    arrowhead(d, pts[-2], pts[-1], ah, it['color'])
                if it['arrow'] in ('start', 'both'):
                    arrowhead(d, pts[1], pts[0], ah, it['color'])
        img.save(path, dpi=(int(S * 25.4), int(S * 25.4)))

    # ---------- self-check ----------
    def check(self, verbose=True):
        """文字溢出自检（对应 COM 路线 VDraw.check() 的「文字溢出」部分）。

        只按显式换行 '\n' 分行（XML 后端不自动折行）：逐行量宽，超出框内宽
        （框宽 − 2×1.5 mm 边距）或总行高超出框高即报。量宽优先用预览所用字体，
        字体不可用时退回 textwidth() 估算。返回问题列表，空表示通过。
        也检查写在分组框自身的标题（band=False，含 title_w 栏宽）和连线文字
        （文字宽超过所在横段长度即报：白底会盖住折点或形状边框）。
        """
        issues = []
        for it in self.items:
            if it['kind'] != 'box' or not it['text']:
                continue
            _fill, _line, _dash, _tc, bold, size, _lw = self.styles[it['style']]
            sz = it['size'] or size
            bd = it['bold'] if it['bold'] is not None else bold
            lines = it['text'].split('\n')
            S = 10.0
            # CJK 字符一律按全角（1 em）计——不依赖预览字体是否真含 CJK 字形；
            # 其余字符用预览字体实测，字体不可用时退回 textwidth() 估算。
            try:
                fnt = _font(bd, int(round(sz * 0.3528 * S)))
            except Exception:
                fnt = None

            def width(ln, fnt=fnt, sz=sz):
                cjk = sum(1 for ch in ln if ord(ch) > 0x2E80)
                rest = ''.join(ch for ch in ln if ord(ch) <= 0x2E80)
                w_rest = fnt.getlength(rest) / S if (fnt and rest) else textwidth(rest, sz)
                return cjk * sz * 0.3528 + w_rest
            tw_, th_ = text_area(it.get('shape', 'rect'), it['w'], it['h'])
            inner_w = tw_ - 3.0
            need_w = max(width(ln) for ln in lines)
            need_h = sz * 0.3528 * 1.25 * len(lines) + (1.2 if it['valign'] == 't' else 0.0)
            name = it['id'] or it['text'].split('\n')[0][:12]
            if need_w > inner_w + 0.05:
                issues.append(f'[文字溢出] {name!r} {sz}pt 最宽行需 {need_w:.1f} mm，框内宽 {inner_w:.1f} mm')
            if need_h > th_ + 0.05:
                issues.append(f'[文字溢出] {name!r} {sz}pt {len(lines)} 行需高 {need_h:.1f} mm，框可用高 {th_:.1f} mm')
        for it in self.items:
            if it['kind'] == 'container' and it['title'] and not it['band']:
                _f, _l, _d, _tc, bold, size, _lw = self.styles[it['title_style']]
                sz = it['title_size'] or size
                try:
                    fnt = _font(bold, int(round(sz * 0.3528 * 10)))
                except Exception:
                    fnt = None
                lines = it['title'].split('\n')
                need_w = max(_text_w(ln, sz, fnt) for ln in lines)
                inner_w = (it['title_w'] or it['w']) - 3.0          # 左右各 1.5 mm 边距
                need_h = sz * 0.3528 * 1.25 * len(lines) + 2.0       # 上下各 1.0 mm
                name = it['id'] or lines[0][:12]
                if need_w > inner_w + 0.05:
                    issues.append(f'[文字溢出] 分组框标题 {name!r} {sz}pt 最宽行需 {need_w:.1f} mm，栏内宽 {inner_w:.1f} mm')
                if need_h > it['h'] + 0.05:
                    issues.append(f'[文字溢出] 分组框标题 {name!r} {len(lines)} 行需高 {need_h:.1f} mm，框高 {it["h"]:.1f} mm')
            elif it['kind'] == 'line' and it.get('label'):
                ls = it.get('label_size', 8.0)
                lines = it['label'].split('\n')
                need_w = max(_text_w(ln, ls, None) for ln in lines) + 1.4
                pts = it['pts']
                # 文字所在段：离 lpos 最近的段；横段可容纳长度=段长，竖段文字横跨线，不做长度检查
                seg = min(zip(pts, pts[1:]), key=lambda ab: _seg_dist(ab[0], ab[1], it['lpos']))
                if abs(seg[0][1] - seg[1][1]) < 1e-6:
                    L = abs(seg[0][0] - seg[1][0])
                    if need_w > L + 0.05:
                        issues.append(f'[文字溢出] 连线文字 {it["label"][:12]!r} 需宽 {need_w:.1f} mm，所在横段仅 {L:.1f} mm')
        if verbose:
            print('  [文字溢出] ' + ('无' if not issues else f'{len(issues)} 处'))
            for x in issues:
                print('    ' + x)
        return issues

    # ---------- glue helpers ----------
    def _glue_targets(self):
        """Shapes a connector end may attach to: bordered boxes and containers (not plain text, not container title bands)."""
        tg = []
        for k, it in enumerate(self.items):
            if it['kind'] == 'container' or (it['kind'] == 'box' and self.styles[it['style']][1] and not it.get('band_of')):
                tg.append(k)
        return tg

    def _on_border(self, it, p, TOL=0.3):
        x, y, w, h = it['x'], it['y'], it['w'], it['h']
        shp = it.get('shape', 'rect')
        if shp != 'rect':
            mids = [(x + w / 2, y), (x + w / 2, y + h), (x, y + h / 2), (x + w, y + h / 2)]
            if any(math.dist(p, m) < TOL for m in mids):
                return True
            if shp == 'cylinder':
                ry = cyl_cap(w, h)
                return (abs(p[0] - x) < TOL or abs(p[0] - x - w) < TOL) and y + ry - TOL <= p[1] <= y + h - ry + TOL
            return False
        on_v = (abs(p[0] - x) < TOL or abs(p[0] - x - w) < TOL) and y - TOL <= p[1] <= y + h + TOL
        on_h = (abs(p[1] - y) < TOL or abs(p[1] - y - h) < TOL) and x - TOL <= p[0] <= x + w + TOL
        return on_v or on_h

    def _find_target(self, p, named):
        if named is not None:
            for k, it in enumerate(self.items):
                if it['kind'] in ('box', 'container') and it.get('id') == named and self._on_border(it, p):
                    return k
        best = None
        for k in self._glue_targets():
            it = self.items[k]
            if self._on_border(it, p):
                if best is None or it['w'] * it['h'] < self.items[best]['w'] * self.items[best]['h']:
                    best = k
        return best

    def glue_report(self):
        n_end = n_glued = 0
        for it in self.items:
            if it['kind'] != 'line':
                continue
            for p, nm in ((it['pts'][0], it['src']), (it['pts'][-1], it['dst'])):
                n_end += 1
                if self._find_target(p, nm) is not None:
                    n_glued += 1
        return n_glued, n_end

    def visio_xml(self):
        H = self.H
        I = lambda mm: mm / 25.4
        sid = [0]
        out = []
        connects = []
        shape_of = {}          # item index -> Visio sheet id
        cpts = {}              # item index -> list of (fx, fy_from_top)

        def cp_index(k, p):
            it = self.items[k]
            fx = (p[0] - it['x']) / it['w']
            fy = (p[1] - it['y']) / it['h']
            fx, fy = min(max(fx, 0), 1), min(max(fy, 0), 1)
            lst = cpts.setdefault(k, [(0.5, 0), (0.5, 1), (0, 0.5), (1, 0.5)])
            for j, (a, b) in enumerate(lst):
                if abs(a - fx) < 1e-4 and abs(b - fy) < 1e-4:
                    return j
            lst.append((fx, fy))
            return len(lst) - 1

        # pass 1: resolve every connector end to (target item, connection-point row)
        ends = {}
        for k, it in enumerate(self.items):
            if it['kind'] != 'line':
                continue
            r = []
            for p, nm in ((it['pts'][0], it['src']), (it['pts'][-1], it['dst'])):
                t = self._find_target(p, nm)
                r.append(None if t is None else (t, cp_index(t, p)))
            ends[k] = r
        for k in self._glue_targets():
            cpts.setdefault(k, [(0.5, 0), (0.5, 1), (0, 0.5), (1, 0.5)])

        def nid():
            sid[0] += 1
            return sid[0]

        def char(color, size, bold):
            return (f'<Section N="Character"><Row IX="0"><Cell N="Font" V="{LATIN}"/><Cell N="Color" V="{color}"/>'
                    f'<Cell N="Style" V="{1 if bold else 0}"/><Cell N="Size" V="{size/72:.6f}" U="PT"/>'
                    f'<Cell N="AsianFont" V="{ASIAN}"/><Cell N="LangID" V="zh-CN"/></Row></Section>')

        def rect_geom(w, h, nofill, noline):
            return (f'<Section N="Geometry" IX="0"><Cell N="NoFill" V="{nofill}"/><Cell N="NoLine" V="{noline}"/>'
                    f'<Cell N="NoShow" V="0"/><Cell N="NoSnap" V="0"/>'
                    f'<Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="0" F="Height*0"/></Row>'
                    f'<Row T="LineTo" IX="2"><Cell N="X" V="{w}" F="Width*1"/><Cell N="Y" V="0" F="Height*0"/></Row>'
                    f'<Row T="LineTo" IX="3"><Cell N="X" V="{w}" F="Width*1"/><Cell N="Y" V="{h}" F="Height*1"/></Row>'
                    f'<Row T="LineTo" IX="4"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="{h}" F="Height*1"/></Row>'
                    f'<Row T="LineTo" IX="5"><Cell N="X" V="0" F="Geometry1.X1"/><Cell N="Y" V="0" F="Geometry1.Y1"/></Row></Section>')

        def conn_section(wi, hi, lst):
            rows = ''.join(
                f'<Row IX="{j}"><Cell N="X" V="{wi*fx:.6f}" F="Width*{fx:.6f}"/><Cell N="Y" V="{hi*(1-fy):.6f}" F="Height*{1-fy:.6f}"/>'
                f'<Cell N="DirX" V="0"/><Cell N="DirY" V="0"/><Cell N="Type" V="0"/><Cell N="AutoGen" V="0"/></Row>'
                for j, (fx, fy) in enumerate(lst))
            return f'<Section N="Connection">{rows}</Section>'

        def rect_shape(k, x, y, w, h, fill, line, dash, lw, text='', tc=TXT, size=9, bold=0, align='c', r=0, valign='m',
                       shape='rect', lmargin=1.0, tmargin=1.0, txt_w=None):
            i = nid()
            shape_of[k] = i
            wi, hi = I(w), I(h)
            cx, cy = I(x + w / 2), I(H - y - h / 2)
            cells = [f'<Cell N="PinX" V="{cx}"/>', f'<Cell N="PinY" V="{cy}"/>', f'<Cell N="Width" V="{wi}"/>',
                     f'<Cell N="Height" V="{hi}"/>', f'<Cell N="LocPinX" V="{wi/2}" F="Width*0.5"/>',
                     f'<Cell N="LocPinY" V="{hi/2}" F="Height*0.5"/>', '<Cell N="Angle" V="0"/>',
                     f'<Cell N="FillForegnd" V="{fill or "#FFFFFF"}"/>', f'<Cell N="FillPattern" V="{1 if fill else 0}"/>',
                     f'<Cell N="LineColor" V="{line or "#000000"}"/>',
                     f'<Cell N="LinePattern" V="{0 if not line else (2 if dash else 1)}"/>',
                     f'<Cell N="LineWeight" V="{(lw or 0.75)/72:.6f}" U="PT"/>',
                     f'<Cell N="Rounding" V="{I(r):.6f}" U="MM"/>', '<Cell N="ShdwPattern" V="0"/>',
                     f'<Cell N="LeftMargin" V="{I(lmargin):.6f}" U="MM"/>', f'<Cell N="RightMargin" V="{I(lmargin):.6f}" U="MM"/>',
                     f'<Cell N="TopMargin" V="{I(tmargin):.6f}" U="MM"/>', f'<Cell N="BottomMargin" V="{I(tmargin):.6f}" U="MM"/>',
                     f'<Cell N="VerticalAlign" V="{ {"t": 0, "m": 1, "b": 2}[valign] }"/>']
            if shape == 'cylinder':            # 文字块放在顶盖以下的柱身
                kk = cyl_cap(w, h) / h
                cells += [f'<Cell N="TxtWidth" V="{wi:.6f}" F="Width*1"/>',
                          f'<Cell N="TxtHeight" V="{hi*(1-2*kk):.6f}" F="Height*{1-2*kk:g}"/>',
                          f'<Cell N="TxtPinX" V="{wi/2:.6f}" F="Width*0.5"/>',
                          f'<Cell N="TxtPinY" V="{hi*(0.5-kk):.6f}" F="Height*{0.5-kk:g}"/>',
                          '<Cell N="TxtLocPinX" V="0" F="TxtWidth*0.5"/>',
                          '<Cell N="TxtLocPinY" V="0" F="TxtHeight*0.5"/>', '<Cell N="TxtAngle" V="0"/>']
            elif txt_w:
                tw_ = I(txt_w)
                cells += [f'<Cell N="TxtPinX" V="{tw_/2:.6f}" F="TxtWidth*0.5"/>', f'<Cell N="TxtPinY" V="{hi/2:.6f}" F="Height*0.5"/>',
                          f'<Cell N="TxtWidth" V="{tw_:.6f}" U="MM"/>', f'<Cell N="TxtHeight" V="{hi:.6f}" F="Height*1"/>',
                          f'<Cell N="TxtLocPinX" V="{tw_/2:.6f}" F="TxtWidth*0.5"/>', f'<Cell N="TxtLocPinY" V="{hi/2:.6f}" F="TxtHeight*0.5"/>']
            body = ''.join(cells)
            body += char(tc, size, bold)
            ha = {'l': 0, 'c': 1, 'r': 2}[align]   # 先求值：单引号 f-string 内嵌单引号需 3.12+（PEP 701）
            body += f'<Section N="Paragraph"><Row IX="0"><Cell N="HorzAlign" V="{ha}"/><Cell N="SpLine" V="-1.15" U="PER"/></Row></Section>'
            if k in cpts:
                body += conn_section(wi, hi, cpts[k])
            if shape == 'rect':
                body += rect_geom(wi, hi, 0 if fill else 1, 0 if line else 1)
            else:
                body += shape_geom(shape, wi, hi, cyl_cap(w, h) / h, 0 if fill else 1, 0 if line else 1)
            if text:
                body += '<Text><cp IX="0"/><pp IX="0"/>' + escape(text) + '</Text>'
            out.append(f'<Shape ID="{i}" Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">{body}</Shape>')
            return i

        # shapes first, so connector formulas can reference their sheet ids
        for k, it in enumerate(self.items):
            if it['kind'] == 'container':
                if it['title'] and not it['band']:
                    _, _, _, tc, bold, size, _ = self.styles[it['title_style']]
                    va, ha = TITLE_POS[it['title_pos']]
                    rect_shape(k, it['x'], it['y'], it['w'], it['h'], None if it['dashed'] else it['fill'], it['line'],
                               it['dashed'], it.get('lw', 0.75), it['title'], tc, it['title_size'] or size, bold,
                               'c' if it['title_w'] else ha, 0, va, lmargin=1.5, tmargin=1.0, txt_w=it['title_w'])
                else:
                    rect_shape(k, it['x'], it['y'], it['w'], it['h'], None if it['dashed'] else it['fill'], it['line'],
                               it['dashed'], it.get('lw', 0.75))
            elif it['kind'] == 'box':
                fill, line, dash, tc, bold, size, lw = self.styles[it['style']]
                bd = it['bold'] if it['bold'] is not None else bold
                rect_shape(k, it['x'], it['y'], it['w'], it['h'], fill, line, dash, lw, it['text'], tc,
                           it['size'] or size, bd, it['align'], it['r'], it['valign'], it.get('shape', 'rect'))

        for k, it in enumerate(self.items):
            if it['kind'] != 'line':
                continue
            i = nid()
            pts = [(I(x), I(H - y)) for x, y in it['pts']]
            (bx, by), (ex, ey) = pts[0], pts[-1]
            W_, H_ = ex - bx, ey - by
            rows = []
            for j, (px, py) in enumerate(pts):
                lx, ly = px - bx, py - by
                fxs = f' F="{_span_formula("Width", lx, W_, j, len(pts))}"'
                fys = f' F="{_span_formula("Height", ly, H_, j, len(pts))}"'
                rows.append(f'<Row T="{"MoveTo" if j == 0 else "LineTo"}" IX="{j+1}">'
                            f'<Cell N="X" V="{lx:.6f}"{fxs}/><Cell N="Y" V="{ly:.6f}"{fys}/></Row>')
            # ends: glue to a connection point of the shape at that end
            endcells = []
            for (cx_, cy_, nmx, nmy, part), e in zip(((bx, by, 'BeginX', 'BeginY', 9), (ex, ey, 'EndX', 'EndY', 12)), ends[k]):
                if e is None:
                    endcells.append(f'<Cell N="{nmx}" V="{cx_}"/><Cell N="{nmy}" V="{cy_}"/>')
                else:
                    t, j = e
                    ref = f'PAR(PNT(Sheet.{shape_of[t]}!Connections.X{j+1},Sheet.{shape_of[t]}!Connections.Y{j+1}))'
                    endcells.append(f'<Cell N="{nmx}" V="{cx_}" F="{ref}"/><Cell N="{nmy}" V="{cy_}" F="{ref}"/>')
                    connects.append(f'<Connect FromSheet="{i}" FromCell="{nmx}" FromPart="{part}" '
                                    f'ToSheet="{shape_of[t]}" ToCell="Connections.X{j+1}" ToPart="{100 + j}"/>')
            arr = it['arrow']
            body = (f'<Cell N="PinX" V="{(bx+ex)/2}" F="(BeginX+EndX)/2"/><Cell N="PinY" V="{(by+ey)/2}" F="(BeginY+EndY)/2"/>'
                    f'<Cell N="Width" V="{W_}" F="EndX-BeginX"/><Cell N="Height" V="{H_}" F="EndY-BeginY"/>'
                    f'<Cell N="LocPinX" V="{W_/2}" F="Width*0.5"/><Cell N="LocPinY" V="{H_/2}" F="Height*0.5"/>'
                    f'<Cell N="Angle" V="0"/>' + ''.join(endcells) +
                    f'<Cell N="LineColor" V="{it["color"]}"/><Cell N="LinePattern" V="{2 if it["dashed"] else 1}"/>'
                    f'<Cell N="LineWeight" V="{it["lw"]/72:.6f}" U="PT"/><Cell N="Rounding" V="0"/>'
                    f'<Cell N="BeginArrow" V="{13 if arr in ("start","both") else 0}"/>'
                    f'<Cell N="EndArrow" V="{13 if arr in ("end","both") else 0}"/>'
                    f'<Cell N="BeginArrowSize" V="1"/><Cell N="EndArrowSize" V="1"/><Cell N="FillPattern" V="0"/>'
                    f'<Cell N="ObjType" V="2"/><Cell N="ShapeRouteStyle" V="1"/><Cell N="ConLineRouteExt" V="1"/>'
                    f'<Cell N="ConFixedCode" V="0"/><Cell N="ShapePlowCode" V="0"/><Cell N="GlueType" V="0"/>'
                    f'<Cell N="NoAlignBox" V="1"/><Cell N="DynFeedback" V="0"/>')
            if it.get('label'):
                # 与 Visio“动态连接线”主控形状一致：文字位置由控制点 Controls.TextPosition 决定，
                # 选中连线即出现可拖动文字的黄色控制点；文字中心落在连线上，水平书写。
                lab = it['label']
                ls = it.get('label_size', 8.0)
                lx, ly = it['lpos']
                llines = lab.split('\n')
                # Visio 打开文件时直接用 V 值，不会先按 TEXTWIDTH 公式重算：V 必须已含左右边距和余量，
                # 否则会逐字换行。宽度 = 文字宽 + 2×边距(0.7 mm) + 2 mm 余量，且不小于公式里的 5×字号。
                tw = I(max(max(textwidth(t, ls) for t in llines) + 1.4 + 2.0, 5 * ls * 0.3528))
                th = I(ls * 0.3528 * 1.25 * len(llines) + 0.6)
                tx, ty = I(lx) - bx, I(H - ly) - by   # 局部坐标：Height=EndY-BeginY、LocPin=尺寸一半，故原点即 Begin 点
                body += (f'<Cell N="TxtPinX" V="{tx:.6f}" F="SETATREF(Controls.TextPosition)"/>'
                         f'<Cell N="TxtPinY" V="{ty:.6f}" F="SETATREF(Controls.TextPosition.Y)"/>'
                         f'<Cell N="TxtWidth" V="{tw:.6f}" F="MAX(TEXTWIDTH(TheText),5*Char.Size)"/>'
                         f'<Cell N="TxtHeight" V="{th:.6f}" F="TEXTHEIGHT(TheText,TxtWidth)"/>'
                         f'<Cell N="TxtLocPinX" V="{tw/2:.6f}" F="TxtWidth*0.5"/><Cell N="TxtLocPinY" V="{th/2:.6f}" F="TxtHeight*0.5"/>'
                         f'<Cell N="TxtAngle" V="0"/><Cell N="TextBkgnd" V="#FFFFFF" F="RGB(255,255,255)"/>'
                         '<Cell N="TextBkgndTrans" V="0"/><Cell N="VerticalAlign" V="1"/>'
                         '<Cell N="LeftMargin" V="0.0278" U="PT"/><Cell N="RightMargin" V="0.0278" U="PT"/>'
                         '<Cell N="TopMargin" V="0.0278" U="PT"/><Cell N="BottomMargin" V="0.0278" U="PT"/>')
                body += char(self.palette['label_text'], ls, 0)
                body += '<Section N="Paragraph"><Row IX="0"><Cell N="HorzAlign" V="1"/></Row></Section>'
                body += ('<Section N="Control"><Row N="TextPosition">'
                         # 控制点自身随连线伸缩（与线身几何同一套 _span_formula）：端点/目标形状移动后文字跟线；
                         # 用户拖动控制点时 Visio 覆盖该公式，文字停在拖到的位置（动态连接线的行为）。
                         f'<Cell N="X" V="{tx:.6f}" F="{_span_formula("Width", tx, W_)}"/>'
                         f'<Cell N="Y" V="{ty:.6f}" F="{_span_formula("Height", ty, H_)}"/>'
                         f'<Cell N="XDyn" V="{tx:.6f}" F="Controls.TextPosition"/><Cell N="YDyn" V="{ty:.6f}" F="Controls.TextPosition.Y"/>'
                         '<Cell N="XCon" V="0" F="IF(OR(STRSAME(SHAPETEXT(TheText),&quot;&quot;),HideText),5,0)"/>'
                         '<Cell N="YCon" V="0"/><Cell N="CanGlue" V="0"/><Cell N="Prompt" V="Reposition Text"/></Row></Section>')
            body += (f'<Section N="Geometry" IX="0"><Cell N="NoFill" V="1"/><Cell N="NoLine" V="0"/><Cell N="NoShow" V="0"/>'
                     + ''.join(rows) + '</Section>')
            if it.get('label'):
                body += '<Text><cp IX="0"/><pp IX="0"/>' + escape(it['label']) + '</Text>'
            out.append(f'<Shape ID="{i}" Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">{body}</Shape>')
        xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               '<PageContents xmlns="http://schemas.microsoft.com/office/visio/2012/main" '
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xml:space="preserve">'
               '<Shapes>' + ''.join(out) + '</Shapes>')
        if connects:
            xml += '<Connects>' + ''.join(connects) + '</Connects>'
        xml += '</PageContents>'
        return xml


def _text_w(ln, sz, fnt):
    """一行文字宽（mm）：CJK 按全角 1 em，其余用字体实测，字体不可用时用 textwidth() 估算。"""
    cjk = sum(1 for ch in ln if ord(ch) > 0x2E80)
    rest = ''.join(ch for ch in ln if ord(ch) <= 0x2E80)
    w_rest = fnt.getlength(rest) / 10.0 if (fnt and rest) else (textwidth(rest, sz) if rest else 0.0)
    return cjk * sz * 0.3528 + w_rest


def _seg_dist(a, b, p):
    dx, dy = b[0] - a[0], b[1] - a[1]
    L2 = dx * dx + dy * dy
    u = 0 if L2 == 0 else max(0, min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L2))
    return math.dist((a[0] + dx * u, a[1] + dy * u), p)


def _span_formula(dim, off, span, j=None, n=None):
    """连线几何点 / 文字位置（相对 Begin 的偏移，英寸）的公式，保证端点被拖动后线身随之伸缩。
    span 非零：dim*比例。span 为零（纯竖线的 X、纯横线的 Y）：首点 dim*0、末点 dim*1，
    中间点按序号就近跟随首端或末端并保留原偏移（mm）；文字位置（j=None）跟随中点。"""
    if abs(span) > 1e-6:
        return f'{dim}*{off / span:.6f}'
    if j is None:
        k = 0.5
    elif j == 0:
        k = 0
    elif j == n - 1:
        k = 1
    else:
        k = 0 if j <= (n - 1) / 2 else 1
    if abs(off) < 1e-6:
        return f'{dim}*{k:g}'
    sign = '-' if off < 0 else '+'
    return f'{dim}*{k:g}{sign}{abs(off) * 25.4:.4f} mm'


SHAPES = ('rect', 'ellipse', 'diamond', 'cylinder')


def cyl_cap(w, h):
    """圆柱顶/底椭圆的竖向半轴（mm）。"""
    return min(h * 0.12, w * 0.15)


def text_area(shape, w, h):
    """形状内可放文字的矩形（宽, 高），mm。椭圆取内接矩形，菱形取中间一半。"""
    if shape == 'ellipse':
        return w * 0.7071, h * 0.7071
    if shape == 'diamond':
        return w * 0.5, h * 0.5
    if shape == 'cylinder':
        return w, h - 2 * cyl_cap(w, h)
    return w, h


def shape_outline(shape, x, y, w, h, ry, n=72):
    """PNG 预览用轮廓（Y 向下）：返回 (闭合外轮廓点列, [额外只描线的折线, ...])。"""
    if shape == 'ellipse':
        cx, cy = x + w / 2, y + h / 2
        return [(cx + w / 2 * math.cos(2 * math.pi * i / n), cy + h / 2 * math.sin(2 * math.pi * i / n)) for i in range(n)], []
    if shape == 'diamond':
        return [(x + w / 2, y), (x + w, y + h / 2), (x + w / 2, y + h), (x, y + h / 2)], []
    # cylinder：柱身 + 顶盖前沿
    cx = x + w / 2
    half = n // 2
    top_back = [(cx - w / 2 * math.cos(math.pi * i / half), y + ry - ry * math.sin(math.pi * i / half)) for i in range(half + 1)]
    bottom_front = [(cx + w / 2 * math.cos(math.pi * i / half), y + h - ry + ry * math.sin(math.pi * i / half)) for i in range(half + 1)]
    outline = top_back + bottom_front                   # 左上 → 顶盖后沿 → 右上 → 右下 → 底部前沿 → 左下
    top_front = [(cx - w / 2 * math.cos(math.pi * i / half), y + ry + ry * math.sin(math.pi * i / half)) for i in range(half + 1)]
    return outline, [top_front]


def shape_geom(shape, w, h, k, nofill, noline):
    """非矩形的 Visio Geometry 段（单位英寸，Y 向上，全部写成 Width/Height 公式，缩放时跟随）。"""
    head = (f'<Cell N="NoFill" V="{nofill}"/><Cell N="NoLine" V="{noline}"/>'
            f'<Cell N="NoShow" V="0"/><Cell N="NoSnap" V="0"/>')

    def pt(T, ix, fx, fy, extra=''):
        return (f'<Row T="{T}" IX="{ix}"><Cell N="X" V="{w*fx:.6f}" F="Width*{fx:g}"/>'
                f'<Cell N="Y" V="{h*fy:.6f}" F="Height*{fy:g}"/>{extra}</Row>')

    if shape == 'ellipse':
        return (f'<Section N="Geometry" IX="0">{head}<Row T="Ellipse" IX="1">'
                f'<Cell N="X" V="{w/2:.6f}" F="Width*0.5"/><Cell N="Y" V="{h/2:.6f}" F="Height*0.5"/>'
                f'<Cell N="A" V="{w:.6f}" F="Width*1"/><Cell N="B" V="{h/2:.6f}" F="Height*0.5"/>'
                f'<Cell N="C" V="{w/2:.6f}" F="Width*0.5"/><Cell N="D" V="{h:.6f}" F="Height*1"/></Row></Section>')
    if shape == 'diamond':
        return (f'<Section N="Geometry" IX="0">{head}' + pt('MoveTo', 1, 0.5, 0) + pt('LineTo', 2, 1, 0.5)
                + pt('LineTo', 3, 0.5, 1) + pt('LineTo', 4, 0, 0.5) + pt('LineTo', 5, 0.5, 0) + '</Section>')
    # cylinder：Y 向上，顶盖中心在 1-k，底椭圆中心在 k；椭圆竖向半轴 = Height*k
    ratio = (w / 2) / (h * k)
    d_f = f'Width/(Height*{2 * k:g})'

    def arc(ix, fx, fy, ay):
        return pt('EllipticalArcTo', ix, fx, fy,
                  f'<Cell N="A" V="{w/2:.6f}" F="Width*0.5"/><Cell N="B" V="{h*ay:.6f}" F="Height*{ay:g}"/>'
                  f'<Cell N="C" V="0"/><Cell N="D" V="{ratio:.6f}" F="{d_f}"/>')
    body = (f'<Section N="Geometry" IX="0">{head}' + pt('MoveTo', 1, 0, 1 - k) + pt('LineTo', 2, 0, k)
            + arc(3, 1, k, 0) + pt('LineTo', 4, 1, 1 - k) + arc(5, 0, 1 - k, 1) + '</Section>')
    cap = (f'<Section N="Geometry" IX="1"><Cell N="NoFill" V="1"/><Cell N="NoLine" V="{noline}"/>'
           f'<Cell N="NoShow" V="0"/><Cell N="NoSnap" V="0"/>' + pt('MoveTo', 1, 0, 1 - k)
           + arc(2, 1, 1 - k, 1 - 2 * k) + '</Section>')
    return body + cap


TITLE_POS = {'tl': ('t', 'l'), 'ml': ('m', 'l'), 'bl': ('b', 'l'), 'tc': ('t', 'c'), 'tr': ('t', 'r')}


def _on_path(pts, near=None):
    """连线上的点：near 为 None 取路径长度中点，否则取离 near 最近的点。"""
    segs = list(zip(pts, pts[1:]))
    if near is None:
        L = sum(math.dist(a, b) for a, b in segs)
        t = L / 2
        for a, b in segs:
            d = math.dist(a, b)
            if t <= d and d > 0:
                return (a[0] + (b[0] - a[0]) * t / d, a[1] + (b[1] - a[1]) * t / d)
            t -= d
        return pts[-1]
    best, bd = None, 1e18
    for a, b in segs:
        dx, dy = b[0] - a[0], b[1] - a[1]
        L2 = dx * dx + dy * dy
        u = 0 if L2 == 0 else max(0, min(1, ((near[0] - a[0]) * dx + (near[1] - a[1]) * dy) / L2))
        q = (a[0] + dx * u, a[1] + dy * u)
        dd = math.dist(q, near)
        if dd < bd:
            best, bd = q, dd
    return best


def textwidth(s, pt):
    w = 0
    for ch in s:
        w += 1.0 if ord(ch) > 0x2E80 else 0.56
    return w * pt * 0.3528


def arrowhead(d, p, q, L, col):
    a = math.atan2(q[1] - p[1], q[0] - p[0])
    d.polygon([q, (q[0] - L * math.cos(a - 0.38), q[1] - L * math.sin(a - 0.38)),
               (q[0] - L * math.cos(a + 0.38), q[1] - L * math.sin(a + 0.38))], fill=col)


def dashed_poly(d, pts, col, w, S):
    dash, gap = 2.0 * S, 1.2 * S
    for i in range(len(pts) - 1):
        (x1, y1), (x2, y2) = pts[i], pts[i + 1]
        L = math.hypot(x2 - x1, y2 - y1)
        if L == 0:
            continue
        t = 0
        while t < L:
            t2 = min(L, t + dash)
            d.line([x1 + (x2 - x1) * t / L, y1 + (y2 - y1) * t / L, x1 + (x2 - x1) * t2 / L, y1 + (y2 - y1) * t2 / L], fill=col, width=w)
            t = t2 + gap
