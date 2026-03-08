# lesson-plan-generator

一个用于生成或修订中文教案/教学设计的 Codex skill。

它会依据课程主题、课程大纲、工作区 `EXTEND.md` 和用户提供的模板，输出结构化教案 Markdown、学情分析、教学设计、板书设计、作业设计，以及 `draw.io` 教学流程图源文件。

## 功能

- 生成完整的八部分教案 `教案.md`
- 生成与教学设计一致的 `draw.io` 教学流程图
- 优先对齐学校模板、既有教案、DOCX/PDF/图片版式
- 支持从工作区 `EXTEND.md` 读取课程约束
- 提供辅助脚本导出流程图和填充本地 DOCX 模板

## 目录结构

```text
lesson-plan-generator/
├─ agents/
│  └─ openai.yaml
├─ references/
│  ├─ extend-schema.md
│  ├─ lesson-plan-template.md
│  └─ objective-verb-bank.md
├─ scripts/
│  ├─ export_drawio_flowchart.py
│  └─ fill_health_assessment_template.py
├─ README.md
└─ SKILL.md
```

## 安装

将本目录放到 Codex skills 目录下，例如：

```powershell
Copy-Item -Recurse .\lesson-plan-generator $env:CODEX_HOME\skills\
```

## 使用

在 Codex 中调用：

```text
使用 $lesson-plan-generator 根据这节课的主题生成完整的 8 项教案.md 和 draw.io 流程图，并输出到 教案/主题文件夹。
```

## 运行依赖

- Python 3.10+
- `python-docx`，用于 `scripts/fill_health_assessment_template.py`

安装建议使用项目虚拟环境：

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install python-docx
```

## 主要文件说明

- `SKILL.md`: skill 的主说明与工作流
- `references/lesson-plan-template.md`: 固定章节与输出约定
- `references/objective-verb-bank.md`: 可测量教学目标动词库
- `references/extend-schema.md`: `EXTEND.md` 的建议结构
- `scripts/export_drawio_flowchart.py`: 将布局 JSON 导出为 `draw.io` XML
- `scripts/fill_health_assessment_template.py`: 将现有教案内容填入本地 DOCX 模板

## 注意事项

- 该 skill 假定运行工作区根目录存在或允许创建 `EXTEND.md`
- 最终成品默认输出到工作区 `教案/课程名称-课题名称/`
- 中间文件默认不交付，除非用户明确要求

