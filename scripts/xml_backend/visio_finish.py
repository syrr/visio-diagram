#!/usr/bin/env python3
"""Windows + 本机 Visio：对 build_docx.py 的输出做 COM 验证与收尾（可选步骤，失败不影响交付）。

用法：
  python visio_finish.py 输入.docx 输出.docx [--report report.json]
                         [--verify-only] [--no-emf] [--keep-xml-vsdx] [--move-mm 10]

对 docx 里每个嵌入的 vsdx，依次做：
  1. 打开（不可见 Visio 实例，独立进程，结束必退出）；
  2. 缓存值核对：读 Visio 算出的端点坐标，与 XML 里写的 V 值比对（偏差 > 0.05 mm 记为问题）；
  3. 粘附核对：每条 1-D 连线的 Connects 数量与 XML 里的 <Connect> 一致；
  4. 拖动测试：逐个移动有连线的形状 --move-mm，检查粘附的端点同步移动，再移回；
     连线文字（Controls.TextPosition）：打开后文字中心与 XML 一致且在线上；拖动形状后仍在线上；
     改控制点 X 后 TxtPinX 跟随（SETATREF 生效），再改回；
  5. 强制重算：把各连线 Begin/End 公式原样重写一遍，触发依赖重算；
  6. 导出 EMF（导出前临时加一个页面大小的透明框，保证 EMF 图幅 = 页面，导出后删掉）；
  7. 用 Visio 另存 vsdx（--keep-xml-vsdx 时保留套件生成的原文件）；
  8. 回写 docx：嵌入 vsdx 换成 Visio 存的版本，PNG 预览换成 EMF，补 emf 内容类型。
--verify-only：只做 1~4，不改任何文件，只出报告。

独立 vsdx 模式（build_vsdx.py 的产物 → 矢量 EMF，供 word_insert.py 路线 A 使用）：
  python visio_finish.py out/figA.vsdx [输出目录]          # 单个文件
  python visio_finish.py out/ [输出目录]                    # 目录下全部 *.vsdx
  同样做 1~7；在输出目录（默认与输入同目录）写 <名>.emf，并用 Visio 另存的版本覆盖
  <名>.vsdx（--keep-xml-vsdx 时不覆盖）。EMF 比例不符时不写 EMF，继续用 PNG。

依赖：Windows、桌面版 Visio、pip install pywin32。docx 回写部分只用标准库。
"""
import argparse, math, json, os, re, shutil, sys, tempfile, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xmlattr import attr, attrs, rels_map  # noqa: E402

TOL_MM = 0.05
VS_NS = '{http://schemas.microsoft.com/office/visio/2012/main}'


# ----------------------------------------------------------------- docx 部分（纯标准库，可跨平台测试）
def _rb(path):
    with open(path, 'rb') as fh:
        return fh.read()


def list_embeds(docx):
    """返回 [(嵌入路径 word/embeddings/x.vsdx, 预览路径 word/media/y.*), ...]，按正文顺序。"""
    with zipfile.ZipFile(docx) as z:
        rels = z.read('word/_rels/document.xml.rels').decode('utf8')
        doc = z.read('word/document.xml').decode('utf8')
    rid = rels_map(rels)
    out = []
    for m in re.finditer(r'<w:object [^>]*>.*?</w:object>', doc, flags=re.S):
        obj = m.group(0)
        emb = [rid[x] for x in attrs(obj, 'r:id') if rid.get(x, '').lower().endswith('.vsdx')]
        mi = re.search(r'<v:imagedata\b[^>]*>', obj)
        img = attr(mi.group(0), 'r:id') if mi else None
        if emb and img in rid:
            out.append(('word/' + emb[0], 'word/' + rid[img]))
    return out


def rewrite_docx(src, dst, replace_vsdx, replace_preview):
    """replace_vsdx: {zip内vsdx路径: 新文件}；replace_preview: {zip内旧预览路径: 新EMF文件}。"""
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        data = {n: z.read(n) for n in names}
    rels_p = 'word/_rels/document.xml.rels'
    rels = data[rels_p].decode('utf8')
    for old, emf in replace_preview.items():
        new = os.path.splitext(old)[0] + '.emf'
        rels = rels.replace(f'Target="{old[len("word/"):]}"', f'Target="{new[len("word/"):]}"')
        if old != new:
            del data[old]
            names[names.index(old)] = new
        data[new] = _rb(emf)
    data[rels_p] = rels.encode('utf8')
    for p, f in replace_vsdx.items():
        data[p] = _rb(f)
    ct = data['[Content_Types].xml'].decode('utf8')
    if replace_preview and 'Extension="emf"' not in ct:
        ct = ct.replace('<Default Extension="rels"', '<Default Extension="emf" ContentType="image/x-emf"/><Default Extension="rels"', 1)
        data['[Content_Types].xml'] = ct.encode('utf8')
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, data[n])


def xml_expect(vsdx):
    """从套件生成的 vsdx 读出：{shape_id: {'BeginX':mm,...,'glued':{'BeginX','EndX'}}}（仅 1-D 连线）。"""
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile(vsdx) as z:
        root = ET.fromstring(z.read('visio/pages/page1.xml'))
    exp = {}
    for sh in root.iter(VS_NS + 'Shape'):
        cells = {c.get('N'): c.get('V') for c in sh.findall(VS_NS + 'Cell')}
        if 'BeginX' in cells and 'EndX' in cells:
            e = exp[int(sh.get('ID'))] = {k: float(cells[k]) * 25.4 for k in ('BeginX', 'BeginY', 'EndX', 'EndY')}
            e['glued'] = set()
            if sh.find(VS_NS + 'Text') is not None and 'TxtPinX' in cells:
                f = lambda k: float(cells[k]) * 25.4
                e['label'] = (f('PinX') - f('LocPinX') + f('TxtPinX'), f('PinY') - f('LocPinY') + f('TxtPinY'))
                e['handle'] = any(r.get('N') == 'TextPosition' for r in sh.iter(VS_NS + 'Row'))
    for c in root.iter(VS_NS + 'Connect'):
        fid = int(c.get('FromSheet'))
        if fid in exp:
            exp[fid]['glued'].add(c.get('FromCell'))
    return exp


def emf_aspect(path):
    data = _rb(path)[:200]
    l, t, r, b = (int.from_bytes(data[24 + 4 * k:28 + 4 * k], 'little', signed=True) for k in range(4))
    return (r - l) / float(b - t) if b > t else 0.0


# ----------------------------------------------------------------- Visio COM 部分（仅 Windows）
def mm(cell):
    return cell.ResultIU * 25.4


def geom_issues(s, sid, tag):
    """连线几何（Geometry1）首点应在 Begin、末点应在 End；只看 Begin/End 单元格测不出线身脱节。"""
    out = []
    try:
        n = s.RowCount(10) - 1                     # visSectionFirstComponent，第 0 行是组件行
        if n < 2:
            return out
        bx, by = mm(s.CellsU('BeginX')), mm(s.CellsU('BeginY'))
        ex, ey = mm(s.CellsU('EndX')), mm(s.CellsU('EndY'))
        lx, ly = mm(s.CellsU('LocPinX')), mm(s.CellsU('LocPinY'))
        px, py = mm(s.CellsU('PinX')), mm(s.CellsU('PinY'))
        to_page = lambda x, y: (px - lx + x, py - ly + y)    # 1-D 连线 Angle=0
        g0 = to_page(mm(s.CellsU('Geometry1.X1')), mm(s.CellsU('Geometry1.Y1')))
        g1 = to_page(mm(s.CellsU(f'Geometry1.X{n}')), mm(s.CellsU(f'Geometry1.Y{n}')))
        for (gx, gy), (cx, cy), which in ((g0, (bx, by), '首点≠Begin'), (g1, (ex, ey), '末点≠End')):
            d = math.hypot(gx - cx, gy - cy)
            if d > TOL_MM:
                out.append(f'{tag}连线 {sid} 几何{which}（偏 {d:.2f} mm）')
    except Exception as e:                          # 单元格不存在等
        out.append(f'{tag}连线 {sid} 几何读取失败：{e}')
    return out


def _polyline(s):
    """连线 Geometry1 各点的页面坐标（mm）。"""
    n = s.RowCount(10) - 1
    lx, ly = mm(s.CellsU('LocPinX')), mm(s.CellsU('LocPinY'))
    px, py = mm(s.CellsU('PinX')), mm(s.CellsU('PinY'))
    return [(px - lx + mm(s.CellsU(f'Geometry1.X{i}')), py - ly + mm(s.CellsU(f'Geometry1.Y{i}'))) for i in range(1, n + 1)]


def _label_center(s):
    lx, ly = mm(s.CellsU('LocPinX')), mm(s.CellsU('LocPinY'))
    px, py = mm(s.CellsU('PinX')), mm(s.CellsU('PinY'))
    return px - lx + mm(s.CellsU('TxtPinX')), py - ly + mm(s.CellsU('TxtPinY'))


def _dist_to_poly(p, pts):
    best = 1e18
    for a, b in zip(pts, pts[1:]):
        dx, dy = b[0] - a[0], b[1] - a[1]
        L2 = dx * dx + dy * dy
        u = 0 if L2 == 0 else max(0, min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L2))
        best = min(best, math.hypot(a[0] + dx * u - p[0], a[1] + dy * u - p[1]))
    return best


def label_issues(s, sid, tag, expect=None):
    """连线文字中心应在连线上；expect 给定时还应与 XML 写的位置一致（检查打开时有没有跳位）。"""
    out = []
    try:
        c = _label_center(s)
        if expect is not None and math.hypot(c[0] - expect[0], c[1] - expect[1]) > TOL_MM:
            out.append(f'{tag}连线 {sid} 文字跳位：Visio ({c[0]:.2f}, {c[1]:.2f}) mm，XML ({expect[0]:.2f}, {expect[1]:.2f}) mm')
        d = _dist_to_poly(c, _polyline(s))
        if d > TOL_MM:
            out.append(f'{tag}连线 {sid} 文字离开连线 {d:.2f} mm')
    except Exception as e:
        out.append(f'{tag}连线 {sid} 文字位置读取失败：{e}')
    return out


def handle_issues(s, sid, step_mm=2.0):
    """改控制点 Controls.TextPosition 的 X，TxtPinX 应同步变化（SETATREF 生效），之后恢复原公式。"""
    out = []
    try:
        if not s.CellExistsU('Controls.TextPosition', 0):
            return [f'连线 {sid} 没有 Controls.TextPosition 控制点']
        cx = s.CellsU('Controls.TextPosition')
        f0, t0 = cx.FormulaU, mm(s.CellsU('TxtPinX'))
        cx.ResultIU = cx.ResultIU + step_mm / 25.4
        d = mm(s.CellsU('TxtPinX')) - t0
        if abs(d - step_mm) > TOL_MM:
            out.append(f'连线 {sid} 拖控制点 {step_mm} mm，文字只动了 {d:.2f} mm（SETATREF 未生效）')
        cx.FormulaForceU = f0
    except Exception as e:
        out.append(f'连线 {sid} 控制点测试失败：{e}')
    return out


def check_drawing(app, path, exp, move_mm, verify_only, out_vsdx, out_emf):
    rep = {'issues': [], 'connectors': len(exp), 'glued_ends': sum(len(e['glued']) for e in exp.values()),
           'labels': sum(1 for e in exp.values() if 'label' in e),
           'handles': sum(1 for e in exp.values() if e.get('handle'))}
    doc = app.Documents.OpenEx(path, 0x8 + 0x80)       # visOpenDontList | visOpenMacrosDisabled
    try:
        pg = doc.Pages.Item(1)
        shapes = {pg.Shapes.Item(i).ID: pg.Shapes.Item(i) for i in range(1, pg.Shapes.Count + 1)}
        # 2. 缓存值核对 + 3. 粘附核对
        for sid, e in exp.items():
            s = shapes.get(sid)
            if s is None:
                rep['issues'].append(f'连线 {sid} 在 Visio 中不存在')
                continue
            for k in ('BeginX', 'BeginY', 'EndX', 'EndY'):
                d = abs(mm(s.CellsU(k)) - e[k])
                if d > TOL_MM:
                    rep['issues'].append(f'连线 {sid} {k} 缓存值偏差 {d:.2f} mm')
            rep['issues'] += geom_issues(s, sid, '')
            if 'label' in e:
                rep['issues'] += label_issues(s, sid, '', e['label'])
                if e.get('handle'):
                    rep['issues'] += handle_issues(s, sid)
            n = s.Connects.Count
            if n != len(e['glued']):
                rep['issues'].append(f'连线 {sid} 粘附端点 Visio={n} XML={len(e["glued"])}')
        # 4. 拖动测试：移动被粘附的 2-D 形状，检查粘附端跟随
        targets = {}
        for sid, s in shapes.items():
            if sid in exp:
                for j in range(1, s.Connects.Count + 1):
                    c = s.Connects.Item(j)
                    targets.setdefault(c.ToSheet.ID, []).append((sid, 'Begin' if 'Begin' in c.FromCell.Name else 'End'))
        rep['drag_tested'] = len(targets)
        for tid, ends in targets.items():
            if tid in exp or tid not in shapes:      # 只拖 2-D 形状
                continue
            t = shapes[tid]
            before = {(sid, end): (mm(shapes[sid].CellsU(end + 'X')), mm(shapes[sid].CellsU(end + 'Y'))) for sid, end in ends}
            pin = t.CellsU('PinX').FormulaU
            t.CellsU('PinX').ResultIU = t.CellsU('PinX').ResultIU + move_mm / 25.4
            for (sid, end), (x0, y0) in before.items():
                x1, y1 = mm(shapes[sid].CellsU(end + 'X')), mm(shapes[sid].CellsU(end + 'Y'))
                if abs(x1 - x0 - move_mm) > TOL_MM or abs(y1 - y0) > TOL_MM:
                    rep['issues'].append(f'拖动形状 {tid}：连线 {sid} 的 {end} 端未跟随（Δx={x1-x0:.2f} mm）')
            for sid in {sid for sid, _ in ends}:
                rep['issues'] += geom_issues(shapes[sid], sid, f'拖动形状 {tid} 后：')
                if 'label' in exp[sid]:
                    rep['issues'] += label_issues(shapes[sid], sid, f'拖动形状 {tid} 后：')
            t.CellsU('PinX').FormulaU = pin
        if verify_only:
            return rep
        # 5. 强制重算
        for sid in exp:
            s = shapes.get(sid)
            if s is not None:
                for k in ('BeginX', 'BeginY', 'EndX', 'EndY'):
                    s.CellsU(k).FormulaForceU = s.CellsU(k).FormulaU
        # 6. 导出 EMF（临时透明页框，固定图幅）
        if out_emf:
            W, H = pg.PageSheet.CellsU('PageWidth').ResultIU, pg.PageSheet.CellsU('PageHeight').ResultIU
            # ★ Page.Export 的 EMF 按「内容并集」裁剪，透明页框救不了（实测 2026-11-19）：
            #   内容并集比 ≠ 页面比时，按页面设置的 Word 显示框会把 EMF 压扁。
            #   修法：画一个覆盖整页的**白色不透明**矩形垫底（有填充才扩大导出范围），
            #   导出后删除 —— EMF 图幅 = 页面，比例即页面比。
            fr = pg.DrawRectangle(0, 0, W, H)
            fr.CellsU('LinePattern').FormulaU = '0'
            fr.CellsU('FillPattern').FormulaU = '1'
            fr.CellsU('FillForegnd').FormulaU = 'RGB(255,255,255)'
            pg.Export(out_emf)
            fr.Delete()
            a, pa = emf_aspect(out_emf), W / H
            if abs(a - pa) / pa > 0.01:
                rep['issues'].append(f'EMF 纵横比 {a:.3f} 与页面 {pa:.3f} 不符，保留 PNG 预览')
                os.remove(out_emf)
        # 7. 另存
        if out_vsdx:
            doc.SaveAs(out_vsdx)
        return rep
    finally:
        doc.Saved = True
        doc.Close()


def standalone_jobs(src, out=None):
    """独立 vsdx 模式的作业表 [(输入 vsdx, 输出 vsdx, 输出 emf), ...]；src 不是 vsdx/目录时返回 None。"""
    if os.path.isdir(src):
        files = sorted(os.path.join(src, n) for n in os.listdir(src) if n.lower().endswith('.vsdx'))
        outdir = out or src
    elif src.lower().endswith('.vsdx'):
        files = [src]
        outdir = out or os.path.dirname(os.path.abspath(src))
    else:
        return None
    jobs = []
    for f in files:
        base = os.path.splitext(os.path.basename(f))[0]
        jobs.append((f, os.path.join(outdir, base + '.vsdx'), os.path.join(outdir, base + '.emf')))
    return jobs


def run_standalone(app, jobs, a, work):
    report = {}
    for i, (src, dst_v, dst_e) in enumerate(jobs, 1):
        name = os.path.basename(src)
        tmp_v = None if (a.verify_only or a.keep_xml_vsdx) else os.path.join(work, 'out_' + name)
        tmp_e = None if (a.verify_only or a.no_emf) else os.path.join(work, name[:-5] + '.emf')
        try:
            r = check_drawing(app, os.path.abspath(src), xml_expect(src), a.move_mm, a.verify_only, tmp_v, tmp_e)
        except Exception as ex:
            r = {'issues': [f'Visio 处理失败：{ex}'], 'failed': True}
            tmp_v = tmp_e = None
        report[name] = r
        if tmp_v or tmp_e:
            os.makedirs(os.path.dirname(os.path.abspath(dst_e)), exist_ok=True)
        if tmp_e and os.path.exists(tmp_e):
            shutil.copyfile(tmp_e, dst_e)
        if tmp_v and os.path.exists(tmp_v):
            shutil.copyfile(tmp_v, dst_v)          # 输入已关闭，覆盖同名文件安全
        print(f'#{i:<3}{name:<36} 连线 {r.get("connectors", "-")}  问题 {len(r["issues"])}'
              + (f'  → {os.path.basename(dst_e)}' if tmp_e and os.path.exists(tmp_e) else ''))
        for x in r['issues']:
            print('     ', x)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src'); ap.add_argument('out', nargs='?')
    ap.add_argument('--report'); ap.add_argument('--verify-only', action='store_true')
    ap.add_argument('--no-emf', action='store_true'); ap.add_argument('--keep-xml-vsdx', action='store_true')
    ap.add_argument('--move-mm', type=float, default=10.0)
    a = ap.parse_args()
    jobs = standalone_jobs(a.src, a.out)
    if jobs is not None and not jobs:
        sys.exit(f'{a.src} 下没有 .vsdx 文件')
    if jobs is None and not a.verify_only and not a.out:
        sys.exit('需要输出路径，或加 --verify-only')
    import pythoncom, win32com.client
    pythoncom.CoInitialize()
    work = tempfile.mkdtemp(prefix='visio_finish_')
    app = win32com.client.DispatchEx('Visio.InvisibleApp')   # 独立实例，不接管用户已打开的 Visio
    app.AlertResponse = 1
    report, rep_vsdx, rep_prev = {}, {}, {}
    try:
        if jobs is not None:
            report = run_standalone(app, jobs, a, work)
        else:
            embeds = list_embeds(a.src)
            with zipfile.ZipFile(a.src) as z:
                for i, (emb, prev) in enumerate(embeds, 1):
                    name = os.path.basename(emb)
                    src = os.path.join(work, name)
                    with open(src, 'wb') as fh:
                        fh.write(z.read(emb))
                    out_v = None if (a.verify_only or a.keep_xml_vsdx) else os.path.join(work, 'out_' + name)
                    out_e = None if (a.verify_only or a.no_emf) else os.path.join(work, name[:-5] + '.emf')
                    try:
                        r = check_drawing(app, src, xml_expect(src), a.move_mm, a.verify_only, out_v, out_e)
                    except Exception as ex:                       # 单图失败不影响其他图
                        r = {'issues': [f'Visio 处理失败：{ex}'], 'failed': True}
                        out_v = out_e = None
                    report[name] = r
                    if out_v and os.path.exists(out_v):
                        rep_vsdx[emb] = out_v
                    if out_e and os.path.exists(out_e):
                        rep_prev[prev] = out_e
                    print(f'#{i:<3}{name:<36} 连线 {r.get("connectors", "-")}  问题 {len(r["issues"])}')
                    for s in r['issues']:
                        print('     ', s)
            if not a.verify_only:
                rewrite_docx(a.src, a.out, rep_vsdx, rep_prev)
                print('written', a.out, f'（vsdx 替换 {len(rep_vsdx)}，EMF 预览 {len(rep_prev)}）')
    finally:
        try:
            app.Quit()
        except Exception:
            pass
        shutil.rmtree(work, ignore_errors=True)
    if a.report:
        with open(a.report, 'w', encoding='utf8') as fh:
            json.dump(report, fh, ensure_ascii=False, indent=1)
    sys.exit(1 if any(r['issues'] for r in report.values()) else 0)


if __name__ == '__main__':
    main()
