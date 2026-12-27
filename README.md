# PPT图片转可编辑PPT技能

本目录是可安装到 Codex 的技能包。

## 安装

### Windows

解压后，将整个 `ppt-image-to-editable-pptx` 文件夹放到：

```text
%USERPROFILE%\.codex\skills\ppt-image-to-editable-pptx\
```

例如：

```text
C:\Users\<你的用户名>\.codex\skills\ppt-image-to-editable-pptx\SKILL.md
```

### macOS / Linux

放到：

```text
~/.codex/skills/ppt-image-to-editable-pptx/
```

重新打开或刷新 Codex 会话，让其发现新技能。

## 使用

在 Codex 对话中输入：

```text
$ppt-image-to-editable-pptx

请将我提供的PPT图片转换为高保真可编辑PPTX。主要文字和结构使用原生PowerPoint对象，复杂图标和截图保留为独立图片对象。请固定文本换行，完成逐页渲染、预览对比和结构检查。
```

## 文件说明

- `SKILL.md`：技能主流程与约束。
- `references/workflow-and-layout.md`：重建流程、坐标映射、两次案例经验。
- `references/qa-checklist.md`：结构、文字、视觉和交付检查清单。
- `references/lessons-learned.md`：两次实际转换的经验沉淀。
- `scripts/audit_pptx.py`：PPTX结构检查。
- `scripts/render_pptx.py`：PPTX渲染与预览总图生成。

## 依赖

核心重建建议使用：
- Python 3
- `python-pptx`
- `Pillow`
- `LibreOffice`（用于PPTX转PDF）
- `PyMuPDF`（用于PDF逐页转PNG）

如需OCR，可根据运行环境安装本地OCR引擎；中文OCR结果必须人工校对。
