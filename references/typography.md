# 文字质量检查

## 为什么生成预览正常，PowerPoint 仍可能显示异常

一个文本框可以同时设置文字填充、文字轮廓和形状轮廓。形状线宽为零，文字仍可能有描边。中文笔画密集，粗体再加同色轮廓会挤掉笔画间的留白。应用也可能替换文件声明的字体，进而改变数字宽度、行尾和混排字形。

## 生成时

- 正文使用常规字重，强调文字使用字重或颜色。保留原图有意设计的描边。
- 对简体中文设置正确的文字语言。为字符及段落设置东亚字体和西文字体。使用已在目标软件中验证的字体。不要改动用户明确指定的字体而不说明。
- 使用 Artifact Tool 时，可以设置 `shape.text.outline = {style:"solid", fill:"none", width:0}`。有不同颜色、字重的片段要分别核实。只改 `shape.line` 无法去掉文字轮廓。导出后检查默认样式是否仍有遗留。
- 以标题、较密的正文和含数字的标签做小样，保存为最终交付格式再打开。对照同一页的原图，查看汉字的留白、粗体边缘、英文与数字宽度、行尾位置和换行。

## 导出后

下方的 `SKILL_DIR` 代表本技能实际安装目录，请替换为绝对路径。从任务工作目录运行，Windows 可将 `python3` 换成 `py -3`。按演示顺序指定页码，从 1 开始。以下为示例，文件名、页码和目标字体应替换为实际值。

```bash
python3 "SKILL_DIR/scripts/check_text_outline.py" deck.pptx --slides 1,2
python3 "SKILL_DIR/scripts/check_text_outline.py" deck.pptx --json > outlines.json
python3 "SKILL_DIR/scripts/audit_pptx.py" deck.pptx --report audit.json
```

两个检查都区分显式文字片段和默认样式。报告中的 `outlined` 指有显式描边的非空片段。`defaults` 和 `paragraph_ends` 指默认样式及段尾，不能和片段数量相加。母版或主题风险单列，需要检查继承关系。审核原图确实有意描边的页时，可用 `--allow-text-outline` 运行总检，并记录保留理由。该选项对整份文稿生效，使用前逐页确认。只读检查器仍会报告这些描边。

在目标演示软件中打开最终 PPTX 并导出同版本 PDF，再执行以下命令。若 PDF 包含演讲者备注或按每张多页打印，先改为每个幻灯片单独一页并保持放映顺序。

```bash
python3 "SKILL_DIR/scripts/check_rendered_fonts.py" exported.pdf --expected "Microsoft YaHei"
python3 "SKILL_DIR/scripts/render_pptx.py" deck.pptx --from-pdf exported.pdf --out-dir review --width 1672
```

`--expected` 可重复传入。若中英文有不同字体要求，核对各文字类别的明细。字体名只证明 PDF 文字层使用的字族，不能排除屏幕显示差异、缺字、字重不当或笔画粘连。没有可读文字层时，改为检查目标软件截图并说明局限。对照截图先去掉软件边框，统一页面宽度，不要拉伸。

## 已有演示文稿的排查顺序

1. 保留原文件。只诊断时先检查文件和相同页面的图像。需要验证修复效果时在临时副本上做单项试验。
2. 仅对确认多余的同色文字轮廓试验以下脚本。它保留全部页面，只处理指定页。每次使用新输出路径。

```bash
python3 "SKILL_DIR/scripts/remove_text_outline.py" deck.pptx test.pptx --slides 1,2
python3 "SKILL_DIR/scripts/check_text_outline.py" test.pptx --slides 1,2
```

3. 若某段文字继承默认轮廓但单独修改过字色，请先核实实际效果。脚本仅处理普通 PPTX 幻灯片内的 `a:rPr`、`a:defRPr`、`a:endParaRPr` 直接子项 `a:ln`，须明确为正线宽、纯色、与文字相同的不透明 RGB。不同色、主题色、渐变、透明、母版、图片、形状边框和连接线均不处理。同一页混有有意设计的同色描边时，应按对象手动处理。不要全局删除 `a:ln`。
4. 若仍有中英文字形差异，核对导出 PDF 的实际字体。针对目标应用设置可用字族，再次导出复核。最后才按需调整字距、字号、文本框和行距。仅运行去描边脚本不会修正字体替换。
5. 若只有在线预览而拿不到最终导出的文件，明确注明检查到哪一步。不要把结构通过等同于在 PowerPoint 中通过视觉检查。
