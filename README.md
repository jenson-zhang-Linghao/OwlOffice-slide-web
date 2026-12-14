# OwlOffice Slide

**[在线体验](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=zh-CN)** · 简体中文 · [English](README.en.md)

OwlOffice Slide 是一款在浏览器中运行的幻灯片编辑器。拖入 PPTX 文件即可编辑、放映，再下载为 PPTX。文件解析、渲染和导出都在本机完成，无需后端服务。

![OwlOffice Slide 中文编辑界面，展示 FORMA 示例文稿、幻灯片缩略图和开始工具栏](docs/slide-zh.png)

## 快速开始

使用 Node.js 22.12+ 和 npm，在项目目录运行以下命令。

```sh
npm ci
npm run dev
```

在现代浏览器中打开终端显示的地址，试用内置的 [FORMA 示例文稿](public/forma.pptx)。也可以点击「打开」选择本地文件，或点击「新建」从空白页开始。

点击顶部的 **English** 或 **简体中文** 即可切换界面语言，无需重新打开文稿。浏览器会记住上次选择。也可以在网址末尾加上 `?lang=en` 或 `?lang=zh-CN` 指定语言。切换语言会保留幻灯片原文。

## 常用操作

- **编辑内容**　双击文本框直接修改文字。插入图片、形状、连接线、表格和图表，使用多选、组合、对齐和排列调整布局。
- **整理幻灯片**　拖动左侧缩略图排序，右键可复制、隐藏或分节。
- **设置背景**　在「设计」中修改当前页背景，点击「应用到全部」统一各页。进入「视图 → 幻灯片母版」可修改公共图形与背景。如需覆盖关联页面的独立背景，勾选「清除页面和版式背景，跟随母版」，再点击「应用并返回」。
- **审阅与放映**　添加备注和批注，按 F5 从头放映，按 Shift+F5 从当前页放映，按 Esc 退出。
- **保存与导出**　点击「下载」保存 PPTX 副本。「文件」菜单支持恢复本地草稿、导出当前页 PNG、多页 PNG 压缩包和图片版 PDF。

## 兼容性和存储

旧版 PPT 文件仅支持只读浏览。复杂图表、SmartArt 和部分形状可能简化显示，缺少原字体也会影响排版。PDF 以图片形式保存每页，文字不可选取。

草稿保存在当前浏览器的 IndexedDB 中。清除站点数据会删除草稿，请及时下载重要文稿。

## 开发

```sh
npm test
npm run build
npm run preview
```

项目使用 TypeScript、Vite、Canvas 和 JSZip。生产构建输出到 `dist/`。图元文件渲染代码的许可说明见 [OwlOffice Word Metafile License](public/owloffice-word-metafile-license.txt)。
