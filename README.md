# GPT Research Skills

三个面向科研与工程的中文 Codex 技能，可以分别安装、独立使用。

| 技能 | 适用场景 | 调用示例 |
| --- | --- | --- |
| [推推 GPT](skills/gpt-decisive-push/SKILL.md) | 比选技术路线、定位瓶颈、提炼研究副产物 | `$gpt-decisive-push 从这三种拟合方法里选一种，用残差说明依据。` |
| [极简报告](skills/elsevier-clean-report/SKILL.md) | 整理阶段报告和论文初稿，制作含可编辑公式和三线表的 Word 文档 | `$elsevier-clean-report 将试验记录整理成两页 Word 阶段报告。` |
| [龙神模式](skills/dragon-god-mode/SKILL.md) | 显式启动复杂任务，拆分建模、求解、独立验证和交付 | `$dragon-god-mode 用解析解和有限元交叉验证这根梁的跨中挠度，交付复现脚本。` |

## 安装

把下面这段话发给 Codex，可按需删掉不需要的技能。

```text
请从 https://github.com/TJCSGAO/gpt-research-skills 安装以下技能到我的 Codex 个人技能目录，保留已有同名文件。
skills/gpt-decisive-push
skills/elsevier-clean-report
skills/dragon-god-mode
```

也可以[下载 ZIP](https://github.com/TJCSGAO/gpt-research-skills/archive/refs/heads/main.zip)，将解压后 `skills/` 下需要的技能文件夹整个复制到 `~/.codex/skills/`。保留文件夹中的 `scripts/` 或 `agents/` 子目录。使用自定义 `CODEX_HOME` 时，目标目录为 `$CODEX_HOME/skills/`。新开会话后用表中命令调用。

## 极简报告

[Word 辅助脚本](skills/elsevier-clean-report/scripts/clean_docx_helper.py) 使用 Python 3.8+ 和 `python-docx`。需要制作 Word 文档时安装依赖。

```bash
python -m pip install python-docx
```

- 默认 A4、纯黑单栏、宋体与 Times New Roman 混排、小四 12 pt、1.5 倍行距、无页眉、页脚居中动态页码。五号正文用 `new_document(body_pt=10.5)`。排版机需安装对应字体。
- `add_three_line_table` 生成三线表。`add_equation` 可直接插入 Word 原生 OMML。若从 MathML 转换，需要本机 Office 的 `MML2OMML.XSL`。完整代码见[示例](skills/elsevier-clean-report/SKILL.md#word-实现)。
- 科研配图优先使用独立安装的 `Wang` 技能。本仓库未附带该技能。报告排版、三线表和公式可单独使用。
- 这里的 Elsevier 风格指简洁的学术初稿排版。投稿时以目标期刊要求为准。

## 龙神模式

[调用策略](skills/dragon-god-mode/agents/openai.yaml) 关闭隐式触发。直接使用 `$dragon-god-mode` 并写明目标。模型选择、并行数量和工具权限取决于当前运行环境。

如需中文口令，可以在个人 `AGENTS.md` 中按需追加这一行。安装技能本身不会修改全局配置。

> 仅当用户用“启动龙神模式”“召唤龙神”或“许愿”明确委托攻坚时，按显式点名读取 `~/.codex/skills/dragon-god-mode/SKILL.md`。引用、讨论和否定不触发。
