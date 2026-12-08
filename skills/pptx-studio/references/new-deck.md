# 新建演示稿

若项目没有现成后端，用 Node.js 和 PptxGenJS。先检查能否解析 `pptxgenjs`，缺少时在任务的工作目录运行 `npm install --no-audit --no-fund --save-exact pptxgenjs@4.0.1`。把生成脚本放在依赖可解析的目录，优先使用一个脚本维护全套页的尺寸、字体、配色与边距。

```js
const pptxgen = require('pptxgenjs');
const pptx = new pptxgen();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = ''; // 有用户指定署名时填写
pptx.company = '';
pptx.title = '项目进展';
pptx.subject = '阶段汇报';
pptx.lang = 'zh-CN';
pptx.theme = {
  headFontFace: 'Microsoft YaHei',
  bodyFontFace: 'Microsoft YaHei',
  lang: 'zh-CN',
};

const slide = pptx.addSlide();
slide.addText('试点进入复盘阶段', {
  x: 0.7, y: 0.5, w: 11.9, h: 0.65, fontSize: 30, bold: true,
  color: '15263A', margin: 0,
});
pptx.writeFile({ fileName: process.argv[2] }).catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
```

- 用目标机器可用的字体。中英文混排时渲染确认字体替换、换行和标点。调整容器、删减文案或拆页，避免用自动缩字掩盖溢出。
- 有源数据时用 `addChart`、`addTable`。关键来源和口播提示可写入 `addNotes`。文字盒与图表单位分别核对。
- Windows 有 PowerPoint 时可用“另存为 PNG”导出全部页，或通过本机 PowerPoint COM 的 `Presentations.Open`（只读、无窗口）和 `Presentation.Export` 批量预览。LibreOffice 可用 `soffice --headless --convert-to pdf --outdir <预览目录> <成品.pptx>`。
- 只有在修改既有文件、项目工具缺位时，再选已安装的 OfficeCLI 或 python-pptx 等可直接打开 PPTX 的工具。复杂图表、媒体或动画最好做最小编辑，并用 PowerPoint 复核。

[PptxGenJS API](https://gitbrent.github.io/PptxGenJS/docs/quick-start/)
