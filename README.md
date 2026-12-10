# 中国大学生创新创业大赛项目计划书生成skill（根据现有ppt自动化生成标准项目计划书）

把 PPT 中的内容、图片、图表与原件材料组织成可编辑 Word 项目计划书的 AI agent skill。

面向中国大学生创新创业大赛项目计划书编写，也适用于创业提案和已有 Word 的限定返工。重点是把反复返工中形成的质量要求变成可复用流程：先核实材料，再写正文，正确处理图组，最后实际检查渲染结果。

文档的具体格式以用户提供的比赛届次、赛道、学校通知及模板为准；未提供时生成通用审阅稿，不自行虚构官方格式要求。

**这是供代理执行的工作流，附带两个 Python 辅助脚本；不是单独运行即可完成整本计划书的转换程序。**

## 核心能力

- 逐页建立内容和视觉对象清单，追踪每个对象的来源与最终去向。
- 连续同名 PPT 标题合并为同节，保留内部顺序和已确认目录。
- 照片独立提取；图表与技术示意完整渲染，保留数字、单位和关系。
- 每个图组用一张无边框 Word 表格；图片、子图说明和总图题分别占行。
- 三图组采用上方两列、下方通栏；两图和四图也使用独立说明行。
- 附录放完整原件图片及必要标题，不把证书墙、PPT截图当作原件。
- 修改已有 Word 时建立基线，保护封面、正文、图片、图号及用户修改。
- 实际渲染并检查全部页面，不以文件可打开或图片数量作为质量验收。

## 开始使用

1. 下载或克隆本仓库。
2. 将整个 `skills/ppt-to-project-plan` 文件夹交给你的代理客户端，按该客户端的安装方式加入技能目录。应保持 `SKILL.md`、`references/`、`scripts/` 和 `agents/` 的相对位置。
3. 在支持此调用形式的 Codex 环境中使用 `$ppt-to-project-plan`；其他代理也可直接读取该文件夹中的 `SKILL.md`。
4. 提供 PPT、明确的原件附件，以及可选的旧版 Word 排版参考。返工时明确指定唯一 Word 底稿。

**新建示例：**

> 使用 $ppt-to-project-plan，将这份 PPT 制作为可编辑 Word 项目计划书。按 PPT 顺序组织内容，连续同名页面合并为同节；照片独立提取，图表完整截图；图片与子图说明分行，附录只放完整原件。原文件不动，另存新稿，完成全部页面的渲染检查。

**限定返工示例：**

> 使用 $ppt-to-project-plan，以我指定的最新 Word 为唯一底稿，只调整正文图组表格。图片和说明分别占行，三图末图及说明分别通栏。保留正文、章节、图号、图片顺序、普通数据表及附录，另存新版本。

## 图组结构

| 图片数 | 表格行顺序 |
| --- | --- |
| 1 | 图片 → 总图题 |
| 2 | a / b 图片 → a / b 说明 → 通栏总图题 |
| 3 | a / b 图片 → a / b 说明 → 通栏 c 图片 → 通栏 c 说明 → 通栏总图题 |
| 4 | a / b 图片 → a / b 说明 → c / d 图片 → c / d 说明 → 通栏总图题 |

所有图片保持独立、嵌入式和原比例。分页可按完整的“图片行＋说明行”拆分，不能把图片与说明分开。

## 辅助脚本

需要 Python 3.10 或更新版本。辅助图组脚本依赖 `python-docx` 与 `Pillow`；基线脚本只使用 Python 标准库。

```bash
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

### 图组构造

```python
import sys
from pathlib import Path
from docx import Document

sys.path.insert(0, str(Path("skills/ppt-to-project-plan/scripts").resolve()))
from figure_groups import add_figure_group

doc = Document()
add_figure_group(
    doc,
    [
        {"path": "photo-a.png", "label": "装配过程"},
        {"path": "photo-b.png", "label": "系统联调"},
        {"path": "photo-c.png", "label": "测试记录", "max_width_cm": 7},
    ],
    "图1-1 项目实践",
    width_cm=15,
    max_height_cm=5,
)
doc.save("review.docx")  # 调用者负责使用尚未存在的新输出文件。
```

### 返工基线

```bash
python skills/ppt-to-project-plan/scripts/docx_baseline.py before.docx
python skills/ppt-to-project-plan/scripts/docx_baseline.py before.docx --after after.docx
```

比较正文非空段落、图片内容哈希顺序、域与书签，另列发生变化的文档包成员。检测到上述比较项变化时退出码为 `2`。结构或格式差异仍须检查，`semantic_equal` 不代表整份文档视觉一致。

## 渲染与数据处理

Word/PPT 渲染需要本地 Office、LibreOffice 或代理环境已有的文档工具；PDF 页面检查另需可用的 PDF 渲染器。本仓库不捆绑这些程序，也不会自动安装它们。

仓库不包含任何项目 PPT、Word、合同、证照、个人照片或真实财务数据。辅助脚本不上传文件；代理如何处理输入材料仍取决于所用模型、客户端和用户授权。

## 测试范围

自动测试使用临时创建的几何图片和最小 DOCX，验证图组结构、合并单元格、独立图片、比例与基线差异检测。不替代真实项目的图文身份核对、完整附录检查和 Word 全篇视觉验收。

## English overview

An agent skill for turning slide decks and supporting evidence into editable Word project plans. It specifies source tracking, narrative writing, independent photo extraction, complete chart captures, structured figure tables, original-document appendices, and visual QA. Two local Python helpers build figure groups and compare DOCX baselines. It is an agent workflow, not a standalone one-command semantic converter.

## License

MIT. See [LICENSE](LICENSE). Third-party Python dependencies retain their own licenses. The license covers this repository's workflow and code, not user-supplied source materials.
