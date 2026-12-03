# visio-diagram

[English](README.md)

用代码画可编辑的 Visio 图，并嵌进 Word —— 不用再手动拖形状。

每张图产出 `.vsdx`（原生可编辑）和 `.png`（预览）；在装有 Visio 的 Windows 上还可导出 `.emf`（矢量，供 Word / PPT）。

## 为什么用它

- **图一直可编辑：** 连接线胶在连接点上，挪框时端点跟随，不用再手动重画箭头。
- **自动自检：** 出图前做文字溢出自检和箭头对齐审计，提前发现版式问题。
- **Word 就绪：** 按占位符嵌入，或嵌成双击可进 Visio 改图的 OLE 对象。
- **不装 Visio 也能画：** 绘图走 XML 后端，Linux / macOS / Windows 上都只需 Python 和 Pillow；Visio 只在需要矢量 EMF 时用于收尾。

## 快速安装

```bash
git clone https://github.com/syrr/visio-diagram.git
cd visio-diagram
pip install pillow           # 画图只需要它（任意平台）
pip install pywin32          # 可选：Windows + Visio 上导出矢量 EMF、用 Word COM 嵌图
```

## 快速上手

照 `assets/example_xml_flowchart.py` 写一个返回 `Fig` 的函数并登记到 `FIGS`：

```python
from vlib import Fig

def flow():
    f = Fig(150, 70)                              # 画布 mm，左上原点
    f.box("read", 6, 8, 36, 10, "读取配置")
    f.box("chk", 60, 8, 36, 10, "参数校验", "key")
    f.conn("read", "r", "chk", "l", label="下一步")
    return f

FIGS = [("N1", "", flow)]
```

出图（任意平台，自动做文字溢出自检）：

```bash
python scripts/xml_backend/build_vsdx.py figs.py out/     # 写 out/figN1.vsdx + .png
```

可选，Windows + Visio：导出矢量 EMF，再按占位符嵌进 Word：

```bash
python scripts/xml_backend/visio_finish.py out/
python scripts/word_insert.py 方案.docx --placeholder "{{FIG:N1}}" --image out/figN1.emf
```

旧的 COM 绘图接口 `VDraw`（`scripts/visio_lib.py`）已弃用，仅为旧脚本保留；迁移对照见 [cross-platform.zh-CN.md](references/cross-platform.zh-CN.md)。

## 作为 LLM agent 技能

克隆到 agent 的技能目录，然后用一句话要图就行：

```bash
git clone https://github.com/syrr/visio-diagram.git ~/.claude/skills/visio-diagram
```

```
用 Visio 画一张三泳道的系统架构图，按文档栏宽 1:1 出图，自检后嵌到方案 docx 里
```

剩下的 agent 自己做：环境检查、量栏宽、写绘图脚本、溢出自检、对齐审计、出图并嵌入 Word。

## 了解更多

完整参考见 [SKILL.zh-CN.md](SKILL.zh-CN.md) 与 [references/](references/)，包括跨平台 XML 后端（[cross-platform.zh-CN.md](references/cross-platform.zh-CN.md)）和避坑清单（[pitfalls.zh-CN.md](references/pitfalls.zh-CN.md)）。

环境要求：Python 3.9–3.13、`Pillow` 和中文字体；导出 EMF 另需 Windows + 桌面版 Visio 与 `pywin32`。

## 许可证

MIT —— 见 [LICENSE](LICENSE)。
