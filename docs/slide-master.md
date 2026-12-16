# 幻灯片母版与 PowerPoint 的功能对照

本文以桌面版 PowerPoint 为参照。按微软的[网页版功能说明](https://support.microsoft.com/en-us/powerpoint/how-certain-features-behave-in-web-based-powerpoint)，网页版能选用已有版式，修改母版和版式仍需桌面版。OwlOffice Slide 在浏览器里提供了当前母版的公共图形和背景编辑。

## 上传图片作为母版背景

1. 打开 PPTX，选中要修改的一组幻灯片中的任意一页。点击「视图 → 幻灯片母版」。
2. 在「设计」选项卡点击「图片背景」，选择本机 PNG 或 JPEG。默认等比居中裁剪，可改为「完整显示」保留整张图，或用「拉伸铺满」强制匹配页面比例。拖动透明度滑块预览。
3. 查看左上方的关联页数和跟随页数。默认保留已有页面和版式背景。如果要统一当前母版下已关联的页面，勾选「清除页面和版式背景，跟随母版」。此操作会移除这些页面和它们使用的版式上的独立背景，其他母版和未使用的版式不变。
4. 点击「应用并返回」，在普通视图确认效果，再点击「保存」。母版内的「还原母版背景」恢复进入时的背景。「放弃更改」撤销本次母版编辑。返回普通视图后也可一次撤销整次应用。

**为什么换了背景，某一页看起来没变？** 背景按「当前页 → 版式 → 母版」的顺序取第一个已定义的填充。只想让一页恢复继承，可在普通视图点「设计 → 恢复版式背景」。版式仍可能设有独立背景。若页面上有一张铺满的普通图片，也会遮挡背景，可在选择窗格中检查。普通视图的「应用到全部」会给每一页设置独立背景，之后修改母版时，这些页面会优先使用各自的背景。

## 功能差异

| 能力 | 桌面版 PowerPoint | OwlOffice Slide 当前行为 |
| --- | --- | --- |
| [母版与版式层级](https://support.microsoft.com/zh-cn/powerpoint/training/what-is-a-slide-master-in-powerpoint) | 左侧列出母版及其下属版式，可切换编辑 | 读取多套母版并按母版分组展示版式。进入编辑时只显示当前页所属的母版，缺少子版式编辑入口 |
| [背景图片](https://support.microsoft.com/zh-cn/powerpoint/training/add-a-background-picture-to-your-slides) | 可从文件、剪贴板、图库等来源插入，支持图片或纹理填充及透明度 | 可上传 PNG、JPEG，调整显示方式和透明度，保存为 PPTX 原生背景。尚无剪贴板背景、在线图库、纹理平铺编辑 |
| 公共图形 | 可在母版和子版式分别布置标志等，并控制显示 | 可编辑母版公共图形，普通页可隐藏母版图形。尚不能单独编辑子版式图形 |
| [版式管理](https://support.microsoft.com/zh-cn/powerpoint/edit-and-re-apply-a-slide-layout) | 可以修改、命名版式，将修改后的版式重新应用到幻灯片 | 可按现有版式新建、切换和重置页面。缺少创建、复制、重命名、删除版式及批量重新应用 |
| [占位符](https://support.microsoft.com/zh-cn/powerpoint/add-edit-or-remove-a-placeholder-on-a-slide-layout) | 可在版式上增删占位符、调整大小和位置、设置提示文字 | 能解析已有占位符，在普通页填入内容。母版编辑时保留原定义，不能改变定义或多级正文样式 |
| [主题](https://support.microsoft.com/zh-cn/powerpoint/create-your-own-theme-in-powerpoint)与[多母版](https://support.microsoft.com/zh-cn/powerpoint/use-multiple-slide-masters-in-one-presentation) | 可为同一文件插入多个母版，定制主题色、字体和效果 | 支持整篇预设配色和字体，缺少单母版主题编辑和新增、复制、删除母版 |
| [日期、页脚与页码](https://support.microsoft.com/zh-cn/powerpoint/troubleshoot-footers-in-powerpoint) | 可在母版和版式中管理页脚元素的位置与显示 | 缺少日期、页码、页脚的统一设置与标题页例外选项 |
| [模板复用](https://support.microsoft.com/zh-cn/powerpoint/create-and-save-a-powerpoint-template) | 支持保存为 PowerPoint 模板 | 当前保存为 PPTX，旧版 PPT 只读，尚无 POTX 导出 |

## 建议开发顺序

1. **母版和子版式缩略图树**。显示名称、关联页数和背景来源。先让封面、正文、结束页能分别设置背景，并提供「恢复继承母版」。
2. **版式和占位符编辑**。先支持复制版式、标题和正文占位符、图片占位符。重新应用版式时保留用户已填写的内容和单页例外。
3. **主题和页脚**。支持按母版设置主题色、标题字体、正文层级、日期和页码。通过含两套母版的文稿验证互不影响。
4. **模板管理**。补充跨文稿复用母版、主题导入导出与 POTX 保存。
