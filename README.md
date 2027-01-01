# OwlOffice Slide

简体中文 · [English](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web/blob/main/README.en.md) · [npm](https://www.npmjs.com/package/@owloffice/slide)

OwlOffice Slide 是一款在浏览器中运行的幻灯片编辑器。支持浏览、编辑、放映并按原格式保存 PPT 和 PPTX。文件解析、渲染和导出都在本机完成，无需后端服务。

## 在线 Demo

**[在线编辑](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=zh-CN)** · **[浏览演示](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=zh-CN)** · **[打开旧版 PPT 示例](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?sample=ppt&lang=zh-CN)**

点击截图即可进入对应模式。可以直接体验内置的 5 页示例，也可以拖入本地文稿。

### 打开 PowerPoint 97–2003 文件

点击「打开」或拖入本地 `.ppt` 文件。编辑文字、图片、对象位置或备注后，按 **Ctrl+S / ⌘+S** 保存，或点击「下载」获取副本。两种方式都生成 PowerPoint 97–2003 二进制 `.ppt` 文件。未修改时保留原文件字节。可逐页查找文字、放映、导出图片和 PDF。带有演讲者备注的页面可点击底部「备注」查看。隐藏页保留在缩略图中，连续放映时跳过。

旧版 PPT 支持自动编号、多段线性渐变和竖排文字。分栏、栏间距、小数字号、大小写样式、字偶距、删除线、高亮和字符间距保存在文件内的扩展标签中。本编辑器重新打开时可恢复这些设置，其他软件可能忽略扩展标签或简化排版。

选中图片后，可在「图片格式」中调整裁剪范围或使用「裁剪为形状」。保存时保留原图，重新打开后仍可修改或重置裁剪。需要隐藏敏感内容时，请在插入前从原图中永久移除这些内容。其他软件可能把非矩形图片识别为带图片填充的形状。

保存旧版 PPT 时，编辑器会先回读文件，核对页序、隐藏状态、备注、文字、裁剪和渐变，并检查本次改动涉及的图片引用、重建的表格、图表数据、页内动画对象和内部链接。校验失败时会在写入前停止，保留上一份有效草稿。请按提示检查相关页面和对象，撤销最近一次相关修改后重试。

保存旧版 PPT 时，编辑文字会同步调整已有链接的范围。移动幻灯片后，按页 ID 跳转的链接仍指向原目标页。删除目标页会移除相应的跳转操作。复制整页时，编辑器会把常见的对象动画绑定到副本里的对象。当前仅支持保存这些已有的动画和链接，暂不支持在编辑器里新建动画或预览动画效果。

支持新增、复制、删除、排序和隐藏幻灯片。通过「插入 → 表格」新建表格，或选中已有的原生表格，在「表格」选项卡中增删行列、合并或拆分单元格、调整行高和列宽、设置底色和边框。保存为 `.ppt` 后可重新打开继续编辑。结构不完整或不规则的表格保留为组合对象。

从「插入 → 图表」添加柱形图、条形图、折线图、饼图或圆环图。选中图表后，点击「编辑数据」可直接输入数值或从电子表格粘贴数据。保存时将数据写入嵌入式 OpenDocument 图表，并同步更新预览。重新打开 `.ppt` 后可继续编辑。

支持读取带本地数据表的上述 OpenDocument 图表。对于具有完整本地数据表的部分 Microsoft Graph 二维柱形图、条形图、折线图和单系列饼图、圆环图，可通过**编辑数据**修改现有类别、系列名称和数值。保存时保留 Graph 格式、原有样式记录和排除的数据。表格大小和图表类型固定，编辑器中的配色、坐标轴和预览可能与原图不同。

对于嵌入的 `.xlsx` 单图表对象或当前显示图表工作表的工作簿，选中图表后点击**编辑数据**，可在原区域内修改类别、系列名称和数值。支持上述五种图表，数据必须能对应到同一工作表的本地区域。保存为 `.ppt` 时同步更新工作簿、图表缓存和预览，并保留公式、其他工作表和单元格样式。灰色单元格只读，公式显示上次计算结果，需要在 Excel 中重新计算。粘贴超出范围或覆盖只读数据时，整次粘贴取消。

普通 Excel 工作表、旧版 `.xls`、多图表工作簿、外部引用、复杂 Graph 图表和其他不支持的对象有预览时显示为只读图片。部分桌面软件可能只能显示预览。使用 LibreOffice 将 Graph 图表另存为 PPTX 时，图表可能变为静态图片。旧版 PPT 暂不支持编辑母版、分节和批注，也不支持加密文稿或 PPT 与 PPTX 互转。

## 产品截图

### 编辑模式

[![OwlOffice Slide 中文编辑界面，包含开始工具栏、浏览入口和幻灯片缩略图](https://raw.githubusercontent.com/jenson-zhang-Linghao/OwlOffice-slide-web/main/docs/slide-zh.png)](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=zh-CN)

### 浏览模式

[![OwlOffice Slide 浏览界面，显示幻灯片、缩略图和查找工具](https://raw.githubusercontent.com/jenson-zhang-Linghao/OwlOffice-slide-web/main/docs/browse-zh.png)](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=zh-CN)

点击顶部「浏览」收起编辑工具。使用缩略图、方向键、查找、缩放和全屏放映查看文稿。点击「退出浏览」或按 Esc 返回编辑，保留当前页和撤销记录。放映中按 Esc 会先结束放映。

- [直接进入浏览模式](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=zh-CN) 使用 `?mode=browse`，允许返回编辑。
- [只读界面](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=readonly&lang=zh-CN) 使用 `?mode=readonly`，隐藏退出入口。浏览模式允许导出图片和 PDF。访问控制应由宿主系统负责。

## npm 接入

在支持 ES 模块的前端项目中安装，页面需要一个有高度的容器。

```sh
npm install @owloffice/slide
```

```html
<input id="file" type="file" accept=".ppt,.pptx" />
<div id="slides" style="height: 75vh"></div>
```

```js
import { createSlideViewer } from '@owloffice/slide'

const viewer = createSlideViewer(document.querySelector('#slides'), { locale: 'zh-CN' })
document.querySelector('#file').onchange = async event => {
  const file = event.target.files[0]
  if (file) await viewer.open(file)
}
```

也可以从接口加载。`open` 支持 `File`、`Blob`、`ArrayBuffer` 和 `Uint8Array`，按文件内容识别格式，第二个参数是可选的文件名。

```js
const response = await fetch('/files/report.ppt')
if (!response.ok) throw new Error('读取文稿失败')
await viewer.open(await response.arrayBuffer(), 'report.ppt')
console.log(viewer.format, viewer.slideCount)
```

- `createSlideViewer` 默认锁定只读。需要编辑时，改用同一包的 `createSlideEditor`。可传 `{ browseMode: true }` 从浏览状态启动，或传 `{ showBrowseMode: false }` 隐藏浏览按钮。
- `setBrowseMode(true)` 临时浏览，`setReadOnly(true)` 锁定只读。锁定后只有宿主调用 `setReadOnly(false)` 才能恢复编辑。
- `goToSlide(2)` 跳到第 2 张，`currentSlide` 和 `slideCount` 返回当前页码和总页数。`setLocale('en')` 切换英文。
- `await viewer.exportFile()` 按原格式返回 PPT 或 PPTX 的 `File`。嵌入版不自动保存草稿，宿主需自行保存。卸载时调用 `viewer.destroy()`。
- 组件使用独立的同源 iframe，包含样式、脚本和空白模板，可同时挂载多个实例。页面的内容安全策略需允许组件运行内联脚本和样式。

### 保存编辑结果

网页版点击顶部「保存」或「文件 → 保存」，也可以按 **Ctrl+S / ⌘+S**。支持文件写入的浏览器会在首次保存时让你选择原格式文件的保存位置，本次打开期间后续保存写回该文件。如果检测到文件已被其他程序修改，编辑器会停止写入。再次保存时请选择新文件名。不支持直接写入的浏览器会下载原格式副本。下载和恢复草稿都会保留「文件未保存」提示，只有文件写入完成或宿主确认保存后才会清除对应版本的未保存标记。

嵌入版可以用下面的编辑器替换上面的只读组件。`onSave` 接收 PPT 或 PPTX `File`。示例中的 `/api/slides/current` 需要由宿主应用提供，未配置回调时使用网页版的本地保存方式。

```js
import { createSlideEditor } from '@owloffice/slide'

const editor = createSlideEditor(document.querySelector('#slides'), {
  async onSave(file) {
    const response = await fetch('/api/slides/current', { method: 'PUT', body: file })
    if (!response.ok) throw new Error('Save failed (' + response.status + ')')
  }
})

document.querySelector('#file').onchange = async event => {
  const file = event.target.files[0]
  if (file) await editor.open(file)
}
```

可调用 `await editor.save()` 触发相同流程。成功时返回 `true`，取消文件选择时返回 `false`。写入或回调失败时 Promise 会拒绝。通过 `editor.dirty` 判断是否有未保存的更改。保存过程中继续编辑的内容会保留为未保存状态。`exportFile()` 只生成文件，不改变保存状态。

## 本地运行

使用 Node.js 22.12+ 和 npm，在项目目录运行以下命令。

```sh
npm ci
npm run dev
```

在现代浏览器中打开终端显示的地址，试用内置的 [FORMA 示例文稿](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/forma.pptx)。也可以点击「打开」选择本地文件，或点击「新建」从空白页开始。

点击顶部的 **English** 或 **简体中文** 即可切换界面语言，无需重新打开文稿。浏览器会记住上次选择。也可以在网址末尾加上 `?lang=en` 或 `?lang=zh-CN` 指定语言。切换语言会保留幻灯片原文。

## 常用操作

- **选择窗格**　在「开始 → 排列 → 选择窗格」中，拖动名称调整对象前后顺序，多选后拖动可整批移动。点铅笔或按 F2 重命名，点眼睛隐藏或显示，点锁防止误选和修改。隐藏的对象不参与放映或图片导出。锁定状态由本编辑器保存和识别。
- **组合内对象**　选中组合后再单击内部对象，或点击选择窗格子项右侧的四向箭头。拖动边框移动，拖动锚点缩放或旋转。方向键微调，Alt + 左右方向键旋转，Esc 返回整组选择。支持嵌套组合中的单个对象。
- **组合内文字**　双击组合里的文字，或在选择窗格展开组合并点击可编辑的子项，无需取消组合。SmartArt 节点除外。
- **画布粘贴**　聚焦画布后按 Ctrl/⌘ + V 粘贴截图、PNG、JPEG 或纯文本，也可直接拖入图片。文字编辑中的粘贴仍作用于光标位置。应用内对象复制保留结构，跨应用粘贴文本使用纯文本。

- **编辑内容**　双击文本框直接修改文字。插入图片、形状、连接线、表格和图表，使用多选、组合、对齐和排列调整布局。
- **整理幻灯片**　拖动左侧缩略图排序，右键可复制、隐藏或分节。
- **设置背景**　在「设计」中修改当前页背景，点击「应用到全部」统一各页。
- **母版与版式**　在「视图 → 幻灯片母版」切换母版及其子版式。可为封面和正文分别设置背景和公共图形。右键缩略图可新建、复制、重命名或删除版式。使用中的版式及每套母版最后一个版式不能删除。
- **日期、页脚和编号**　在「视图 → 幻灯片母版」选中母版或子版式，打开「设计 → 日期和页脚」。设置自动或固定日期、页脚文字及幻灯片编号，拖动画布虚线框调整位置。母版可勾选「标题幻灯片不显示」。点击「应用并返回」后保存 PPTX。
- **多母版管理**　在「视图 → 幻灯片母版」选择左侧大缩略图，通过「设计」或右键菜单新建、复制、重命名和删除母版。点击「应用并返回」后，在普通视图选中一页或多页，用「设计」中的母版下拉框切换，或通过「开始 → 版式」指定具体版式。
- **母版主题**　在「视图 → 幻灯片母版」选择左侧母版根节点，通过「设计 → 主题字体」分别设置标题和正文的简体中文、西文字体。在「主题颜色」中用取色器、六位十六进制色值或预设配色修改 12 个主题色。点击「应用并返回」后保存 PPTX。仅影响继承该母版主题的内容。
- **母版正文层级**　在「视图 → 幻灯片母版」选中左侧的母版，点击「设计 → 正文层级」。从画布或右侧选择第 1 至 9 级，可调整字体、字号、字色、粗斜体、缩进和项目符号。点击「应用并返回」后，关联页中继承该级样式的正文会更新。
- **版式占位符**　在母版视图中选中子版式，点击「设计 → 插入占位符」添加标题、副标题、正文或图片。可拖动虚线框、缩放或按 Delete 删除。点击「应用并返回」后，关联页会同步更新，保留单页手动调整的位置。删除占位符时，已填写的文字和图片会保留为普通对象。
- **占位符提示文字**　在子版式双击虚线框或选择「设计 → 编辑提示」，输入每页要填写的内容说明。可用「重置提示」恢复默认提示。自定义文字只在普通页的空占位符中提示填写，浏览、放映和导出图片时隐藏。
- **设置背景格式**　点击「设计 → 设置背景格式」，也可右键单击画布空白处或左侧缩略图。按 Shift 或 Ctrl/⌘ 多选页面后，窗格顶部会显示所选页数。可选纯色、线性渐变、图片、纹理或图案。图片支持填满、完整显示、拉伸、平铺及透明度。「重置背景」恢复继承的背景，「应用到全部」覆盖全部页面的背景，批量操作可一次撤销。
- **背景兼容性**　PPTX 保留原生图案和平铺参数。旧版 PPT 将图案、平铺和完整显示的留白合成为背景图片。重开后可作为图片调整，原图案和排版参数不会保留。
- **母版图片背景**　进入「视图 → 幻灯片母版」，点击「图片背景」选择 PNG 或 JPEG，调整裁剪方式和透明度。若要覆盖关联页及其版式的独立背景，勾选「清除页面和版式背景，跟随母版」。点击「应用并返回」后保存 PPTX。[查看背景继承规则与 PowerPoint 功能对照](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web/blob/main/docs/slide-master.md)
- **审阅与放映**　添加备注和批注，按 F5 从头放映，按 Shift+F5 从当前页放映，按 Esc 退出。
- **保存与导出**　点击「保存」按原格式写入 PPT 或 PPTX，点击「下载」获取副本。「文件」菜单支持恢复本地草稿、导出当前页 PNG、多页 PNG 压缩包和图片版 PDF。

## 兼容性和存储

旧版 PPT 中的复杂动画、特殊文本效果和形状图片填充在其他软件中可能有显示差异。重要文稿建议先下载副本核对。复杂图表、SmartArt 和部分形状可能简化显示，缺少原字体也会影响排版。PDF 以图片形式保存每页，文字不可选取。

草稿保存在当前浏览器的 IndexedDB 中。打开「文件 → 本地草稿」可恢复文稿。如果两个窗口分别修改同一份草稿，后保存的窗口会创建独立副本。清除站点数据会删除草稿，请及时下载重要文稿。

## 开发

```sh
npm test
npm run build
npm run preview
```

项目使用 TypeScript、Vite、Canvas 和 JSZip。生产构建输出到 `dist/`。图元文件渲染代码的许可说明见 [OwlOffice Word Metafile License](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web/blob/main/public/owloffice-word-metafile-license.txt)。
