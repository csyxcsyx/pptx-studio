# PPTX Studio

一个供本地 Codex 使用的 PowerPoint Skill。支持从资料制作可编辑的 PPTX、套用已有模板、复核版式和清理交付文件属性。

## 使用

将 `skills/pptx-studio` 整个目录放到 Codex 的用户技能目录 `~/.codex/skills/`。若设置了 `CODEX_HOME`，则放到其中的 `skills/`。在下一次 Codex 对话中粘贴下面这段提示词，可同时附上资料或模板。

> $pptx-studio 根据我的要求和已提供的资料制作 PowerPoint。沿用指定模板、语言、页数和风格，缺省项自行决定。核对内容和数据，保留可编辑元素，检查渲染效果，清理并验证文档属性，交付最终 .pptx。

属性脚本只需 Python 3.10+ 标准库。新建演示稿可沿用项目已有工具，默认备选为 Node.js 和 PptxGenJS。预览可使用本地 PowerPoint 或 LibreOffice。

## 文档属性

```sh
python skills/pptx-studio/scripts/finalize_pptx.py "presentation.pptx"
python skills/pptx-studio/scripts/finalize_pptx.py --check "presentation.pptx"
```

脚本清理核心、扩展和自定义属性中识别出的工具或生成标识，包括 ChatGPT、Codex、OpenAI、python-docx、python-pptx 和 PptxGenJS。匹配的属性整体移除，例如含匹配字样的标题属性。其他属性和包内幻灯片、备注、媒体、嵌入文件等内容保留。已签名且需要清理的文件应使用明确授权的未签名副本。校验模式返回 `0` 表示无可识别标识，`1` 表示发现标识，`2` 表示文件或处理异常。

## 参考项目

本技能独立实现。借鉴了 PPT Master 的可编辑交付和模板流程、Anthropic PPTX 的按任务选工具与校验流程，以及 Dashi PPT 的预览思路。

- [PPT Master](https://github.com/hugohe3/ppt-master)
- [Anthropic PPTX Skill](https://github.com/anthropics/skills/tree/main/skills/pptx)
- [Dashi PPT](https://github.com/chuspeeism/dashi-ppt-skill)

测试使用 `python -m unittest discover -s tests`。
