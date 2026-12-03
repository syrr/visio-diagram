"""不依赖 Visio 的公共模块回归测试：EMF 头读写、主题注册、主题优先级。

运行：python -m unittest discover -s tests -v
"""
import os, struct, sys, tempfile, unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, 'scripts'))
sys.path.insert(0, os.path.join(ROOT, 'scripts', 'xml_backend'))

from PIL import Image  # noqa: E402

import replace_ole  # noqa: E402
import theme  # noqa: E402
import visio_lib  # noqa: E402  （缺 pywin32 时也能 import，只是不能建 VDraw）
import vlib  # noqa: E402


def make_emf(path, frame_mm=(150.0, 100.0), bounds_px=(567, 378), device=(1920, 1080),
             mm=(508, 286), off_desc=108):
    """写一个只有 EMR_HEADER 的最小 EMF（布局见 MS-EMF 2.3.4.2）。"""
    h = bytearray(108)
    struct.pack_into('<II', h, 0, 1, 108)                       # Type=EMR_HEADER, Size
    struct.pack_into('<iiii', h, 8, 0, 0, *bounds_px)           # rclBounds（像素）
    struct.pack_into('<iiii', h, 24, 0, 0, int(frame_mm[0] * 100), int(frame_mm[1] * 100))
    h[40:44] = b' EMF'
    struct.pack_into('<IIIHHII', h, 44, 0x10000, 108, 1, 1, 0, 0, off_desc)
    struct.pack_into('<ii', h, 72, *device)                     # szlDevice
    struct.pack_into('<ii', h, 80, *mm)                         # szlMillimeters
    with open(path, 'wb') as fh:
        fh.write(h)


class TestEmf(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.emf = os.path.join(self.d, 'a.emf')

    def tearDown(self):
        import shutil
        shutil.rmtree(self.d, ignore_errors=True)

    def test_emf_aspect_reads_rclframe(self):
        # 旧实现从签名 +24 读，会得到 szlDevice 的 16:9（或被 offDescription 带偏）
        make_emf(self.emf, frame_mm=(150, 100))
        self.assertAlmostEqual(replace_ole.emf_aspect(self.emf), 1.5, places=6)

    def test_emf_aspect_rejects_non_emf(self):
        with open(self.emf, 'wb') as fh:
            fh.write(b'\x00' * 120)
        with self.assertRaises(SystemExit):
            replace_ole.emf_aspect(self.emf)

    def test_fix_emf_size_scales_png_dpi(self):
        # Visio 栅格导出分辨率设成 192 DPI 时，PNG 像素是 96 DPI 的 2 倍，应折回
        make_emf(self.emf, bounds_px=(500, 300))
        png = os.path.join(self.d, 'a.png')
        Image.new('RGB', (1200, 800), 'white').save(png, dpi=(192, 192))
        visio_lib._fix_emf_size(self.emf, png=png)
        with open(self.emf, 'rb') as fh:
            buf = fh.read()
        self.assertEqual(struct.unpack_from('<iiii', buf, 8), (0, 0, 600, 400))
        self.assertEqual(struct.unpack_from('<ii', buf, 72), (600, 400))
        fw = struct.unpack_from('<iiii', buf, 24)[2] / 100.0
        self.assertAlmostEqual(fw, 600 / (96 / 25.4), delta=0.05)
        # 修正后用 replace_ole 读到的比例应与内容一致
        self.assertAlmostEqual(replace_ole.emf_aspect(self.emf), 1.5, places=2)


class TestTheme(unittest.TestCase):
    def test_com_themes_share_fields(self):
        theme._check_theme_fields()          # 不抛即通过
        for name in ('green_fill', 'cream_fill'):
            for t in theme.THEMES.values():
                self.assertTrue(t.c(name, '').startswith('RGB('), (t.name, name))

    def test_cli_theme_beats_env(self):
        old = os.environ.get('VISIO_THEME')
        self.addCleanup(lambda: os.environ.pop('VISIO_THEME', None) if old is None
                        else os.environ.__setitem__('VISIO_THEME', old))
        self.addCleanup(vlib.set_default_theme, None)
        os.environ['VISIO_THEME'] = 'mono'
        vlib.set_default_theme(None)
        self.assertEqual(vlib.get_default_theme(), 'mono')      # 只有环境变量
        vlib.set_default_theme('tech-cn')
        self.assertEqual(vlib.get_default_theme(), 'tech-cn')   # --theme 优先
        os.environ.pop('VISIO_THEME')
        vlib.set_default_theme(None)
        self.assertEqual(vlib.get_default_theme(), 'tech-cn')   # 默认

    def test_container_without_id(self):
        f = vlib.Fig(100, 60)
        f.container(None, 0, 0, 40, 30, 'A')
        f.container(None, 50, 0, 40, 30, 'B')
        self.assertNotIn(None, f.boxes)


class TestXmlFirst(unittest.TestCase):
    def test_fig_check_overflow(self):
        f = vlib.Fig(80, 40)
        f.box('wide', 0, 0, 20, 8, '这是一段明显超出框宽的中文说明')
        f.box('tall', 30, 0, 20, 8, '一\n二\n三\n四')
        f.box('ok', 0, 20, 40, 10, '读取配置')
        issues = f.check(verbose=False)
        self.assertEqual(len(issues), 2, issues)
        self.assertTrue(any("'wide'" in x for x in issues))
        self.assertTrue(any("'tall'" in x for x in issues))

    def test_example_has_no_overflow(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location(
            'ex', os.path.join(ROOT, 'assets', 'example_xml_flowchart.py'))
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        for _name, _suf, fn in m.FIGS:
            self.assertEqual(fn().check(verbose=False), [])

    def test_visio_finish_standalone_jobs(self):
        import visio_finish
        d = tempfile.mkdtemp()
        self.addCleanup(__import__('shutil').rmtree, d, True)
        for n in ('figA.vsdx', 'figB.VSDX', 'note.txt'):
            open(os.path.join(d, n), 'wb').close()
        jobs = visio_finish.standalone_jobs(d)
        self.assertEqual([os.path.basename(j[0]) for j in jobs], ['figA.vsdx', 'figB.VSDX'])
        self.assertEqual(jobs[0][2], os.path.join(d, 'figA.emf'))
        one = visio_finish.standalone_jobs(os.path.join(d, 'figA.vsdx'), '/tmp/out')
        self.assertEqual(one, [(os.path.join(d, 'figA.vsdx'), '/tmp/out/figA.vsdx', '/tmp/out/figA.emf')])
        self.assertIsNone(visio_finish.standalone_jobs('x.docx'))

    def test_vdraw_is_deprecated(self):
        if visio_lib.win32 is not None:
            self.skipTest('需要无 pywin32 环境，避免真的启动 Visio')
        with self.assertWarns(DeprecationWarning):
            with self.assertRaises(RuntimeError):
                visio_lib.VDraw(10, 10)


class TestFigShapes(unittest.TestCase):
    def fig(self):
        f = vlib.Fig(160, 60)
        f.ellipse('s', 4, 20, 30, 14, '开始')
        f.diamond('d', 46, 14, 40, 26, '通过?', 'key')
        f.cylinder('db', 100, 10, 26, 34, '配置库', 'ext')
        f.box('ok', 132, 22, 24, 10, '执行', 'ok')
        f.conn('s', 'r', 'd', 'l')
        f.conn('d', 'r', 'db', 'l')
        f.conn('db', 'r', 'ok', 'l', fa=0.6)
        f.conn('d', 'b', 'ok', 'b', mid=55)
        return f

    def test_all_ends_glued_and_xml_valid(self):
        import xml.dom.minidom
        f = self.fig()
        self.assertEqual(f.glue_report(), (8, 8))
        x = f.visio_xml()
        xml.dom.minidom.parseString(x if isinstance(x, str) else x.decode('utf8'))
        self.assertIn('T="Ellipse"', x)
        self.assertIn('T="EllipticalArcTo"', x)
        self.assertIn('N="TxtPinY"', x)              # 圆柱文字块在顶盖以下
        self.assertEqual(x.count('<Connect '), 8)

    def test_geometry_is_formula_driven(self):
        x = vlib.shape_geom('cylinder', 1.0, 2.0, 0.1, 0, 0)
        self.assertEqual(x.count('<Section N="Geometry"'), 2)
        self.assertIn('F="Width/(Height*0.2)"', x)
        for shp in ('ellipse', 'diamond', 'cylinder'):
            g = vlib.shape_geom(shp, 1.0, 2.0, 0.1, 0, 0)
            self.assertNotRegex(g, r'<Cell N="[XY]" V="[^"]*"/>', shp)   # 每个点都带公式

    def test_anchor_limits(self):
        f = self.fig()
        with self.assertRaises(ValueError):
            f.anchor('d', 't', 0.3)
        with self.assertRaises(ValueError):
            f.anchor('s', 'l', 0.2)
        with self.assertRaises(ValueError):
            f.anchor('db', 'l', 0.02)               # 落在顶盖椭圆上
        self.assertEqual(f.anchor('db', 'r', 0.6), (126, 10 + 34 * 0.6))

    def test_bad_shape_args(self):
        f = vlib.Fig(50, 50)
        with self.assertRaises(ValueError):
            f.box('a', 0, 0, 10, 10, shape='hexagon')
        with self.assertRaises(ValueError):
            f.ellipse('b', 0, 0, 10, 10, r=2)

    def test_check_uses_inscribed_area(self):
        f = vlib.Fig(80, 40)
        f.box('r', 0, 0, 20, 10, '六个中文字符')   # 矩形内宽 17 mm，6×3.18≈19 mm → 溢出
        f.diamond('d', 30, 0, 40, 20, '四个汉字')   # 菱形内宽 17 mm，4×3.18≈12.7 mm → 通过
        f.diamond('e', 0, 20, 24, 16, '四个汉字')   # 菱形内宽 9 mm → 溢出
        names = sorted(x.split("'")[1] for x in f.check(verbose=False))
        self.assertEqual(names, ['e', 'r'])

    def test_png_renders(self):
        d = tempfile.mkdtemp()
        self.addCleanup(__import__('shutil').rmtree, d, True)
        p = os.path.join(d, 'x.png')
        self.fig().render_png(p, S=4)
        self.assertGreater(os.path.getsize(p), 1000)


if __name__ == '__main__':
    unittest.main()
