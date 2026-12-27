# PPT 图片转可编辑 PPTX

把幻灯片图片、截图或 PDF 页面重建为可编辑的 PowerPoint。标题、段落、数字和常用图形可以直接修改，复杂图标和截图保留为独立图片，方便移动或替换。也可以单独检查已有 PPTX 的文字描边和字体替换。

**v1.1.0** 支持 Codex 和腾讯 WorkBuddy 桌面端。两个安装包共用重建流程和 5 个 Python 辅助脚本，区别在于技能元数据和平台导入说明。

[下载 Codex 安装包](https://github.com/luyangwater-netizen/ppt-image-to-editable-pptx/releases/download/v1.1.0/ppt-image-to-editable-pptx-skill.zip) · [下载 WorkBuddy 安装包](https://github.com/luyangwater-netizen/ppt-image-to-editable-pptx/releases/download/v1.1.0/ppt-image-to-editable-pptx-workbuddy.zip) · [查看所有版本](https://github.com/luyangwater-netizen/ppt-image-to-editable-pptx/releases)

## 安装与调用

### 腾讯 WorkBuddy 桌面端

1. 下载上面的 `ppt-image-to-editable-pptx-workbuddy.zip`，保留 ZIP 格式。
2. 在「专家·技能·连接器」中打开「技能」，选择「添加技能 → 上传技能」，选中下载的 ZIP。
3. 在「已安装」里确认「PPT 图片转可编辑 PPTX」已启用。新建本地任务，选择工作文件夹并附上图片或 PDF。在输入框的技能列表中选中该技能，或直接描述需求。

```text
请用 ppt-image-to-editable-pptx 按附件顺序重建为可编辑 PPTX。
保留原文、数字和版式。先做第一页，检查中文粗体和英文数字的显示，
确认排版后再处理其余页面。输出 PPTX、逐页预览和检查报告。
```

[WorkBuddy 技能安装说明](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market) · [本地任务与技能选择](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Task-Bar)

### Codex

下载 Codex 安装包并解压，将整个 `ppt-image-to-editable-pptx` 文件夹放到以下任一位置。确保打开该文件夹就能看到 `SKILL.md`。

| 安装范围 | 目标目录 |
| --- | --- |
| macOS / Linux 当前用户 | `~/.agents/skills/ppt-image-to-editable-pptx/` |
| Windows 当前用户 | `%USERPROFILE%\.agents\skills\ppt-image-to-editable-pptx\` |
| 仅当前项目 | `<项目根目录>/.agents/skills/ppt-image-to-editable-pptx/` |

从 v1.0.0 升级时，如果 Codex 已从 `~/.codex/skills/` 加载旧版，先备份自定义修改，再在原位置更新同名目录。避免在多个位置安装同名技能。新开会话，输入 `$ppt-image-to-editable-pptx` 并附上任务要求。详见 [Codex 技能文档](https://developers.openai.com/codex/skills/)。

## Mac 上的文字发粗或粘连

文字轮廓会叠加在粗体笔画上。即使 PPTX 指定了某种字体，PowerPoint 也可能在显示或导出时替换它。两种情况可以分别排查。

```text
请检查附件 PPTX 的第 1 页，比较原图与 PowerPoint 导出的 PDF。
找出异常描边和字体替换，先报告原因，不修改原稿。
如果确认存在多余的同色描边，请另存一份对照稿，保留正常粗体和形状边框。
```

- **检查描边**。分别列出文字片段、默认格式和段尾的轮廓。母版与主题中的风险需要人工复核。
- **按页生成副本**。只处理符合条件的同色实色文字描边。同页有刻意保留的同色描边时，逐对象处理。
- **核对导出字体**。分别统计 PDF 中的汉字、英文字母和数字。选择目标软件能正确显示的字族，并明确设置中西文字体和语言。去描边脚本不会自动更换字体。
- **对照预览**。优先用目标 PowerPoint 导出的 PDF，按原图宽度查看。实际显示仍需在目标软件中检查。

## 本地运行环境

图片分析和页面重建由所选助手执行。随包脚本用于检查、局部修复和预览。使用前请确认当前任务可以访问输入文件、写入输出目录并运行 Python。按需准备以下依赖。

| 任务 | 脚本 | 依赖 |
| --- | --- | --- |
| 查找文字描边 | `check_text_outline.py` | Python 3.8+ 标准库 |
| 制作去描边副本 | `remove_text_outline.py` | Python 3.8+ 标准库 |
| 检查 PPTX 结构 | `audit_pptx.py` | `python-pptx` |
| 核实 PDF 字体 | `check_rendered_fonts.py` | `pdfplumber` |
| 生成逐页预览和总图 | `render_pptx.py` | Pillow 9.1+ 及 `pypdfium2` 或 `PyMuPDF` |

可在任务使用的 Python 虚拟环境中安装所需库。Windows 可将下方的 `python3` 换成 `py -3`。

```bash
python3 -m pip install python-pptx "Pillow>=9.1" pdfplumber pypdfium2
```

传入同一份 PPTX 最新导出的 PDF 时无需 LibreOffice。需要脚本直接从 PPTX 生成辅助预览时，请确保能执行 `soffice` 或 `libreoffice`。每轮使用新的输出目录，防止混用旧预览。

## 进一步阅读

[重建流程和版式](references/workflow-and-layout.md) · [文字质量与命令示例](references/typography.md) · [交付检查清单](references/qa-checklist.md) · [案例经验](references/lessons-learned.md) · [参考项目](references/source-inspiration.md)
