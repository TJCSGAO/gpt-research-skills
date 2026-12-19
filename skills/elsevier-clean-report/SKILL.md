---
name: elsevier-clean-report
description: "为技术小报告、阶段汇报、论文初稿、Word 或 PDF 文档及科研报告配图提供 Elsevier 极简初稿样式，配图优先调用 Wang。仅在撰写、排版、生成文档或制作相关图件时启用。单纯阅读、抽取、问答与普通代码任务不触发。"
---

# Elsevier 极简报告与科研配图

用户当次指定的期刊、甲方或展示模板优先。默认采用以下初稿样式。只做图时直接走绘图流程。

## 文稿

- 白底、单栏、全文纯黑（`#000000`），标题仅用黑色粗体、适度字号及段前后间距区分。禁用蓝色大标题、彩色底纹与色块、左右分栏、彩色页眉、装饰框及成排 emoji。
- 中文宋体，英文和数字 Times New Roman。Word 明设 `w:eastAsia="SimSun"`、`w:ascii="Times New Roman"`、`w:hAnsi="Times New Roman"`，清除冲突的主题字体与主题色。正文小四 12 pt，按要求切换五号 10.5 pt，1.5 倍行距。
- 无页眉。页脚只留底部居中的黑色 Times New Roman 动态页码，无横线。表格用黑色顶线、表头下线、底线，无竖线和底纹。
- 公式使用 Word 原生可编辑 OMML 或用户要求的 MathType 对象，保留分式、上下标等结构。禁留裸 `$...$`、LaTeX 源码和低清截图。OMML 可在 Word 中直接编辑，需 MathType 时用已安装的兼容插件批量转换并抽查。
- PDF 沿用相同版式，检查字体替换、公式、图表和分页。若从 Word 导出，保留可编辑母稿。

## Word 实现

新建文档优先调用 [scripts/clean_docx_helper.py](scripts/clean_docx_helper.py)（Python + `python-docx`）。已有稿件在工作副本上定向修改，保留原有内容和域。下例把本技能的 `scripts` 目录加入导入路径。

```python
from pathlib import Path
import os, sys
codex_home = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
sys.path.insert(0, str(codex_home / "skills/elsevier-clean-report/scripts"))
from clean_docx_helper import new_document, add_three_line_table, add_equation

doc = new_document()  # 五号用 new_document(body_pt=10.5)
doc.add_heading("阶段报告", level=0)
doc.add_heading("刚度计算", level=1)
doc.add_paragraph("按荷载 F 与位移 u 的比值计算割线刚度。")
add_equation(doc, '<math xmlns="http://www.w3.org/1998/Math/MathML">'
             '<mi>k</mi><mo>=</mo><mfrac><mi>F</mi><mi>u</mi></mfrac></math>')
add_three_line_table(doc, ["符号", "单位"], [("F", "kN"), ("u", "mm")])
with Path("阶段报告.docx").open("xb") as out:
    doc.save(out)
```

`add_equation` 接受原生 `m:oMath` 或 MathML。MathML 使用本地 Office 的 `MML2OMML.XSL`，也可用 `xsl_path` 指定安装位置。缺转换器时直接构造 OMML。交付前抽查标题、混排、动态页码、三线表及实际使用的公式。

## 绘图硬路由

所有科研与报告配图先调用本机 **`Wang`**（大小写准确），读取入口后按图型使用 **`references/figure/MODULE.md`**。仅出图时无需加载写作模块。

按准确名称 `Wang` 在当前可用技能中定位 `SKILL.md`，相对其所在目录打开 `references/figure/MODULE.md`。可从 `$CODEX_HOME/skills/Wang/`、`~/.codex/skills/Wang/` 或 `~/.agents/skills/Wang/` 定位。缺少该模块时，说明绘图依赖并继续完成独立的文稿与表格工作。

不默认优先使用 `nature-figure`、`scientific-visualization` 等通用技能。只有用户明确要求保留可编辑文字、SVG 或 PPTX 文字对象时才追加 `wang-editable-export`。若位置变动，按准确名称重定位 Wang，别默默改用其他风格。
