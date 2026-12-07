[English](cross-platform.md)

# XML 后端：不依赖 Visio 的跨平台出图

`scripts/xml_backend/` 直接生成 Visio 页面 XML 并打包为 vsdx，不需要 Windows、Visio 或 pywin32，Linux / macOS / Windows 都能运行。产物仍是原生可编辑的 Visio 对象：连接点、端点粘附（`PAR(PNT())` 公式 + `<Connects>`）、连线自带文本都按 Visio 规范写入，拖动形状时连线端点跟随。

## 唯一绘图路线，Visio 只做可选收尾
自 2026-12 起，新图**只用** XML 后端这一套绘图 DSL。不再用 Visio（COM）画图；在装有 Visio 的 Windows 上，它只通过 `visio_finish.py` 做可选的验证与收尾：

| 步骤 | 工具 | 平台 |
|---|---|---|
| 画图 | `vlib.Fig` → `build_vsdx.py` / `build_docx.py`（可编辑 vsdx + PNG，含文字溢出自检） | 任意 |
| 验证（可选） | `visio_finish.py --verify-only`：缓存值、粘附、拖动测试 | Windows + Visio |
| 收尾（可选） | `visio_finish.py`：重算、导出矢量 EMF、Visio 另存、回写 | Windows + Visio |
| 嵌入 | `build_docx.py`（任意平台），或用 EMF 走 `word_insert.py` / `replace_ole.py`（Windows + Word） | — |

收尾失败不影响交付，PNG 预览保留。旧的 COM 绘图 DSL（`visio_lib.py` 的 `VDraw`）**已弃用**：现有脚本仍可运行，会发出 `DeprecationWarning`，但不再加新功能——两套 DSL 并存只会各自漂移。

| | 旧 COM DSL（`VDraw`，已弃用） | XML 后端 |
|---|---|---|
| 运行环境 | Windows + 桌面版 Visio | 任意平台，仅需 Python 3.9+ 和 Pillow |
| 速度与确定性 | 较慢，受 Visio 版本影响 | 秒级，同样输入同样输出，可做差异比对 |
| Word 预览 | 矢量 EMF | 高 DPI PNG；经 `visio_finish.py` 后为矢量 EMF |
| 公式缓存值 | Visio 当场重算 | 脚本算好写入；`visio_finish.py` 会重算 |

## 用法
```bash
pip install pillow
# 1. 独立 vsdx + PNG 预览
python scripts/xml_backend/build_vsdx.py assets/example_xml_flowchart.py out/

# 2. 重绘 docx 里已有的嵌入图（原稿只读）
python scripts/xml_backend/inspect_visio_docx.py 方案.docx              # 诊断现状
python scripts/xml_backend/extract_vsdx.py 方案.docx work/templates     # 解出逐图模板，打印“顺序 → 嵌入后缀”
#    写 work/figspecs.py：FIGS = [(图号, 嵌入后缀, 生成函数), ...]
python scripts/xml_backend/build_docx.py 方案.docx work/figspecs.py work/templates out.docx --preview work/png
python scripts/xml_backend/inspect_visio_docx.py out.docx               # 复查

# 3. 测试（不需要 Visio）
python -m unittest discover -s tests -v

# 4. 可选：Windows + Visio 验证与收尾（需 pywin32）
python scripts/xml_backend/visio_finish.py out.docx --verify-only --report r.json
python scripts/xml_backend/visio_finish.py out.docx final.docx
#    build_vsdx.py 产出的独立图：在每个 vsdx 旁写 out/<名>.emf
python scripts/xml_backend/visio_finish.py out/
python scripts/word_insert.py 方案.docx --placeholder "{{FIG:demo-1}}" --image out/figdemo-1.emf
```

## 定点替换嵌入图

只改现有 Word 中指定的图，并且显示框、预览格式不变时，用本流程。它替换指定的**嵌入图**，并不是对 VSDX 内的部分形状打补丁。这条路线不执行批量 Word 回写，也不在 Word 中重存交付稿。

1. **从当前文档定位。** 根据题注找到对象，用对象的 OLE 和预览关系 ID 分别定位实际部件。不要按图号、数字后缀或旧映射猜路径。既要检查同一关系 ID 是否在源 XML 中复用，也要检查包内是否有其他关系指向同一部件。嵌入对象或预览若被共用，停止原位替换，改用能为目标对象单独分配部件和关系的方式。
2. **保留显示框。** 生成可编辑的 VSDX 和同图预览，保持原格式、宽高比和部件名。原目标是 EMF 就必须写入真实 EMF，不可把 PNG 改后缀塞进去。需要改格式或显示框时，走支持更新关系与尺寸的路线并重验分页。相邻框已对齐时，使用 `f.conn(..., via=[])` 画单段粘附连线；两端必须已经同高或同横坐标。
3. **另存副本。** 只替换已定位的 VSDX 和预览，不改正文 XML、关系、内容类型、页眉页脚、目录及其他图。Python 用 `writestr(copy(info), payload)` 保留条目元数据；`writestr` 会修改传入的 `ZipInfo`，直接复用原对象可能导致后续读取原包时报 CRC 错误。
4. **三项分开验证。**
   - **包结构：** 比较修改前后的 ZIP 部件名和解压后的内容，差异必须只在获准的部件内，并确认每对部件均为本次生成的文件。做 CRC 检查和 OOXML 关系校验；遇到孤立引用先和原件比对，区分历史问题与本次回归。
   - **Word 显示：** 只读打开检查图在文中的实际显示、题注和分页。有条件时分别导出 Word PDF，对比总页数、图所在页和正文；独立 PNG 不能代替这一步。
   - **Visio 编辑：** 检查文字和连线粘附；有桌面 Visio 时运行 `visio_finish.py out.docx --verify-only --report report.json`，看报告中的粘附和拖动检查结果。没有 Visio 时注明未做拖动验证，不用预览或 XML 检查代替。

## 从 VDraw 迁移
| `VDraw`（已弃用） | XML 后端（`Fig`） |
|---|---|
| `VDraw(w, h, theme=...)` | `Fig(W, H, theme=...)`；由 `FIGS` 里登记的函数返回 |
| `rect()` / `box(title, body)` / `step_box(title, body)` | `f.box(id, x, y, w, h, "标题\n说明", style)`；样式 `node` `key` `dark` `ext` `ok` `warn` `soft` |
| `text()` | `f.text(x, y, w, h, text, style)` |
| `lane(...)` | `f.container(id, x, y, w, h, title, dashed=True)` |
| `connect(a, cp, b, cp, via=[...])` | `f.conn(a, side, b, side, fa=, fb=, via=[...], label=...)`；边 `t` `b` `l` `r` |
| `line()` / `poly()` / `h_arrow()` / `v_arrow()` | `f.line([(x1, y1), (x2, y2), ...], arrow='end')` |
| `legend()` | `f.legend(x, y, [(label, dashed, color), ...])` |
| `check()` | `f.check()`（文字溢出）+ `f.glue_report()`；build 脚本会自动调用 `check()` |
| `export_all("out/图N1")` | `build_vsdx.py figspecs.py out/`，要 EMF 再跑 `visio_finish.py out/` |
| `oval()` | `f.ellipse(id, x, y, w, h, text, style)`；另有 `f.diamond(...)`（判定）、`f.cylinder(...)`（数据库 / 存储） |
| `reroute()`、`merge_texts()` | 无需对应：`Fig` 直接写好连线几何与文字位置，不需要这两步 |


## 主题
主题只换颜色，不换语义角色、版式、字号与连线规则；定义在 `scripts/theme.py` 的 `XML_PALETTES`，与 COM 主题共用注册表（`theme.py` 的 `THEMES`），两条路线同名同义。默认 `tech-cn`，不写主题时外观不变。

| 主题 | 适用 | 主色 |
|---|---|---|
| `tech-cn`（默认） | 中文工程文档 | 深蓝 #1F3864 |
| `mono` | 严格黑白印刷 | 全灰阶；ok/warn 只用填充深浅区分 |

```python
f = Fig(150, 70, theme="mono")   # 单图（黑白印刷）
```
```bash
python scripts/xml_backend/build_docx.py 方案.docx work/figspecs.py work/templates out.docx --theme mono
VISIO_THEME=mono python scripts/xml_backend/build_vsdx.py assets/example_xml_flowchart.py out/   # 环境变量也行
```
一份文档只用一套主题（见 `visio-style-rules.zh-CN.md` §6）。ok/warn 是语义色，除 mono 外各主题相同；每套主题的文字/填充对比度均 ≥ 4.5:1（见 `tests/test_xml_backend.py` 的对比度测试）。

## 文件
- `vlib.py`：绘图 DSL（box / ellipse / diamond / cylinder / text / container / line / conn / legend），输出 Visio 页面 XML 与 PNG 预览；单位 mm，左上原点，Y 向下。
- `vsdxpkg.py`：模板目录 + 新 page1.xml → vsdx，按图尺寸改页面大小。
- `extract_vsdx.py`：从 docx 解出全部嵌入 vsdx，保留每张图原有的样式表与窗口部件。
- `build_docx.py`：逐图替换嵌入 vsdx 与预览，设置对象尺寸并锁定纵横比。
- `build_vsdx.py`：不经 docx，直接出独立 vsdx。
- `inspect_visio_docx.py`：只读诊断（尺寸、缩放、拉伸、字号、未粘附连线等）。
- `visio_finish.py`：Windows + Visio 的缓存值核对、粘附核对、连线几何首末点核对、自动拖动测试（拖动后同时核对端点与几何）、重算、EMF 导出、另存与回写。
- `assets/templates/blank_vsdx/`：空白模板（单页、无形状、已去作者信息与缩略图）；原稿没有对应嵌入时自动使用。只支持单页模板，多页模板会直接报错。
- `tests/test_xml_backend.py`：冒烟与回归测试（粘附、零宽/零高连线几何公式、标题带不参与粘附、对齐、错误提示、合成 docx 往返、模板目录清理）。

## 字体
默认字体按操作系统选取（`scripts/font_support.py`，COM 与 XML 两条路线共用）：Windows＝Arial + Microsoft YaHei；macOS＝Helvetica Neue + PingFang SC；Linux＝fontconfig 检测的系统字体（如 Noto Sans CJK）。PNG 预览用同一字体；Visio XML 里 `Font`/`AsianFont` 分别写 Latin/CJK 字体族。可用环境变量覆盖：`VISIO_FONT_LATIN` / `VISIO_FONT_CJK`（字体族）与 `VISIO_FONT_{LATIN,CJK}{,_BOLD}_FILE`（预览度量字体文件）；旧变量 `VISIO_KIT_FONT_R/B`（.ttc 序号 `VISIO_KIT_FONT_INDEX`）仍兼容。找不到字体时报错，不静默换用无关字体。

## 已知限制
- 椭圆、菱形只在四边中点有连接点（`f=0.5`）；圆柱的左右边还可取顶/底椭圆之间的任意 `f`。其他取值直接报错，不会粘到轮廓之外。可放文字的区域按内接区域算（椭圆约 71%、菱形 50%、圆柱为顶盖以下），`check()` 也按它量。
- 只做整页重绘，不在原图上局部修改，也不处理主控形状、主题继承和模具。
- 连线是带显式几何行的 1-D 形状，每个几何点都写公式：拖动时端点和线身一起跟随，中间折点按比例伸缩但不会自动重新走线（与 COM 后端的 connect() 一致）。
- 复杂公式的缓存值由脚本计算，建议有条件时用 `visio_finish.py --verify-only` 核对。
- `visio_finish.py` 已在真实 Visio 上回归（2026-11-19，Visio Pro + Win10）：粘附核对 / 拖动测试 / 缓存值 / EMF 导出 / 回写全链通过；EMF 导出按「白色不透明页框垫底」保证图幅=页面（透明框不扩大导出范围）。

完整的风格规则与审查清单见 `visio-style-rules.zh-CN.md`。
