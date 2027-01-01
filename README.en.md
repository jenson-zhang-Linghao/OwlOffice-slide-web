# OwlOffice Slide

[简体中文](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web#readme) · English · [npm](https://www.npmjs.com/package/@owloffice/slide)

OwlOffice Slide is a browser-based presentation editor. Edit, present, and save both PPT and PPTX files in their original format. The browser handles parsing, rendering, and export locally without a backend.

## Live demo

**[Open editor](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=en)** · **[Browse slides](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=en)** · **[Open a legacy PPT](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?sample=ppt&lang=en)**

Click either screenshot to try the five-slide sample, or drop in a local presentation.

### Opening PowerPoint 97–2003 files

Choose **Open** or drop a local `.ppt` file onto the page. Edit text, pictures, object positions, or notes, then press **Ctrl+S / ⌘+S** or choose **Download**. Both produce a binary PowerPoint 97–2003 `.ppt` file. Unmodified files retain their original bytes. Search text, present slides, or export images and PDFs. Select **Notes** at the bottom of slides that have speaker notes. Hidden slides remain in the thumbnail pane and are skipped during sequential playback.

Legacy PPT supports automatic numbering, multi-stop linear gradients and vertical text. The editor stores columns, column spacing, fractional font sizes, capitalization, kerning, strikethrough, highlighting and character spacing in extension tags. Reopening a file here restores these settings. Other applications may ignore the tags or simplify the layout.

Select a picture and use **Picture Format** to adjust the crop or choose **Crop to Shape**. The file retains the original image so you can change or reset the crop after reopening. Remove sensitive content from the original image before inserting it. Other applications may treat nonrectangular pictures as shapes with picture fills.

Before writing a legacy PPT file, the editor checks slide order, hidden flags, notes, text, crops and gradients. It also verifies affected picture references, rebuilt tables, embedded charts, animation targets and internal links. If validation fails, the editor stops before writing and keeps the previous valid draft. Check the indicated slide or object and undo the most recent related edit before retrying.

When saving a legacy PPT, the editor adjusts existing hyperlink ranges as you edit text. Links that use slide IDs follow their targets when you reorder slides. Deleting a target slide removes the corresponding jump actions. Duplicating a slide binds common object animations to the shapes in the copy. The editor preserves existing animations and links on save. Animation creation and preview are unavailable.

You can add, duplicate, delete, reorder, and hide slides. Choose **Insert → Table** or select an existing native table. Use the **Table** tab to add or delete rows and columns, merge or split cells, resize rows and columns, and change fills and borders. Save as `.ppt` and reopen to keep editing. Incomplete or irregular tables remain grouped shapes.

Choose **Insert → Chart** to add a column, bar, line, pie, or doughnut chart. Choose **Edit Data** to type values or paste a range from a spreadsheet. Saving embeds an OpenDocument chart and updates its preview. Reopen the `.ppt` to edit its data again.

The editor can import those OpenDocument chart types with a local data table. For supported 2D Microsoft Graph column, bar, line, single-series pie and doughnut charts with a complete local datasheet, choose **Edit Data** to change existing category names, series names and values. Saving preserves the Graph format, original style records and excluded data. Table size and chart type are fixed. Colors, axes and previews in the editor may differ from the original.

For an embedded Excel chart object or an active chart sheet in a single-chart `.xlsx` workbook, select **Edit Data** to update category names, series names and values within the existing range. The five chart types above are supported when references resolve to a single local worksheet. Saving the `.ppt` updates the embedded workbook, chart caches and preview while preserving formulas, other sheets and cell styles. Gray cells are read-only. Recalculate in Excel to refresh cached formula results. The entire paste is canceled if it would change a read-only cell or exceed the original range.

Ordinary Excel worksheets, legacy `.xls` files, multi-chart workbooks, external references, complex Graph charts and other unsupported objects appear as read-only images when a preview is available. Some desktop applications may only show a preview. Saving a Graph chart as PPTX in LibreOffice can turn it into a static image. Legacy PPT editing excludes masters, sections, and comments. Encrypted files and conversion between PPT and PPTX are unsupported.

## Product screenshots

### Editor

[![Editing slides with the Home ribbon, Browse button and thumbnails](https://raw.githubusercontent.com/jenson-zhang-Linghao/OwlOffice-slide-web/main/docs/slide-en.png)](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=en)

### Browse mode

[![Browsing a slide with thumbnails, search and slide show controls](https://raw.githubusercontent.com/jenson-zhang-Linghao/OwlOffice-slide-web/main/docs/browse-en.png)](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=en)

Choose **Browse** to hide editing tools. Navigate with thumbnails or arrow keys, find text, zoom, or start a slide show. Select **Exit Browse** or press Esc to resume editing on the same slide with undo history intact. During a slide show, Esc ends the show first.

- [Browse mode](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=en) uses `?mode=browse` and lets the user return to editing.
- [Read-only interface](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=readonly&lang=en) uses `?mode=readonly` and hides the exit button. Image and PDF export remain available. Enforce access permissions in the host application.

## Embed with npm

Install the package in a frontend project that supports ES modules. Give the container a height.

```sh
npm install @owloffice/slide
```

```html
<input id="file" type="file" accept=".ppt,.pptx" />
<div id="slides" style="height: 75vh"></div>
```

```js
import { createSlideViewer } from '@owloffice/slide'

const viewer = createSlideViewer(document.querySelector('#slides'), { locale: 'en' })
document.querySelector('#file').onchange = async event => {
  const file = event.target.files[0]
  if (file) await viewer.open(file)
}
```

You can also load a presentation from an API. `open` accepts a `File`, `Blob`, `ArrayBuffer` or `Uint8Array`. The reader detects the format from the contents. The second argument is an optional filename.

```js
const response = await fetch('/files/report.ppt')
if (!response.ok) throw new Error('Could not load presentation')
await viewer.open(await response.arrayBuffer(), 'report.ppt')
console.log(viewer.format, viewer.slideCount)
```

- `createSlideViewer` starts in locked read-only mode. For editing, import `createSlideEditor` instead. Pass `{ browseMode: true }` to start in temporary browse mode or `{ showBrowseMode: false }` to hide the Browse button.
- `setBrowseMode(true)` enables temporary browsing. `setReadOnly(true)` locks the interface until the host calls `setReadOnly(false)`.
- `goToSlide(2)` jumps to the second slide. Read `currentSlide` and `slideCount` for the one-based slide number and total. Use `setLocale('zh-CN')` to switch to Chinese.
- `await viewer.exportFile()` returns a `File` in the original PPT or PPTX format. Embedded instances leave draft storage to the host. Call `viewer.destroy()` on unmount.
- Each instance uses its own same-origin iframe. Styles, scripts, and the blank template are bundled. The host page's content security policy must allow inline scripts and styles.

### Saving changes

Select **Save** in the top bar or the **File** menu, or press **Ctrl+S / ⌘+S**. In browsers with file system access, choose a destination in the original format on the first save. Later saves reuse it until another presentation is opened. If an external change is detected, saving stops. Save again under a different name. Other browsers download a copy in the original format. Downloads leave pending edits marked as unsaved. Restored drafts also stay unsaved until a file write or host save succeeds.

For an embedded editor, replace the viewer example with the following code. The host supplies the example endpoint `/api/slides/current`. The `onSave` callback receives a PPT or PPTX `File`. Omit it to use local saving.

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

Call `await editor.save()` to trigger the same action. It returns `true` on success and `false` if the picker was cancelled. File or callback errors reject the promise. A download fallback returns `true` without clearing `dirty`. Read `editor.dirty` to detect unsaved changes, including edits made while a save was running. `exportFile()` generates a file without changing this state.

## Run locally

Use Node.js 22.12+ and npm. Run these commands in the project directory.

```sh
npm ci
npm run dev
```

Open the URL printed in the terminal in a modern browser. Try the bundled [FORMA sample presentation](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/forma.pptx), choose **Open** for a local file, or select **New** to start with a blank slide.

Select **English** or **简体中文** in the top bar to switch languages without reopening the presentation. The browser remembers your choice. You can also append `?lang=en` or `?lang=zh-CN` to the URL. The presentation text stays in its original language.

## Working with slides

- **Selection Pane** — Open Home → Arrange → Selection Pane. Drag names to reorder layers, including a selection of several objects. Use the pencil or F2 to rename an object. The eye toggles visibility in the editor, slide show and image exports. The lock protects an object from selection and editing in this editor.
- **Objects in groups** — Select a group and click a member, or use the four-way arrow beside its entry in the Selection Pane. Drag its border to move or its handles to resize and rotate. Use arrow keys to nudge, Alt + Left/Right to rotate, and Esc to return to the group. Works with single objects inside nested groups.
- **Grouped text** — Double-click text within a group or expand the group in the Selection Pane and click an editable text entry. SmartArt nodes are excluded.
- **Canvas paste** — Focus the canvas and press Ctrl/Cmd+V to paste a screenshot, PNG, JPEG or plain text. You can also drop an image onto the slide. Pasting while editing text uses the current caret. Object copies within the same document retain their structure.

- **Edit content.** Double-click a text box to edit it in place. Insert pictures, shapes, connectors, tables, and charts. Select multiple objects to group, align, or reorder them.
- **Organize slides.** Drag thumbnails to reorder slides. Right-click to duplicate or hide slides and manage sections.
- **Change backgrounds.** Choose a background under **Design** for the current slide or select **Apply to All**.
- **Masters and layouts.** In **View → Slide Master**, select a master or an indented child layout to edit its background and shared artwork. Right-click thumbnails to create, duplicate, rename or delete layouts. Layouts in use and the last layout of each master are protected. Choose **Apply & Close** to use the layouts in the Home ribbon.
- **Dates, footers and slide numbers.** In **View → Slide Master**, select a master or layout and open **Design → Date & Footer**. Enable an automatic or fixed date, footer text and slide numbers. Drag the dashed boxes to reposition them. To exclude title slides, select the parent master and check **Don’t show on title slides**. Choose **Apply & Close** and save the PPTX.
- **Multiple masters.** Open **View → Slide Master**, select a parent thumbnail and use **Design** or the context menu to add, duplicate, rename or delete a master. After **Apply & Close**, select one or more slides and use the master selector in **Design** to switch masters. Choose **Home → Layout** to pick a specific layout.
- **Master themes.** In **View → Slide Master**, select a parent master. In **Design → Theme Fonts**, set Latin and Simplified Chinese fonts separately for headings and body text. In **Theme Colors**, edit 12 colors using the picker, six-digit hex codes or a preset palette. Choose **Apply & Close** and save the PPTX. Only content that inherits this master’s theme changes.
- **Body levels.** In **View → Slide Master**, select the parent master, then choose **Design → Body Levels**. Select one of nine levels on the canvas or in the pane. Adjust the font, size, color, bold, italic, indentation and list marker. **Apply & Close** updates body text that inherits that level.
- **Layout placeholders.** Select a child layout in Slide Master view. Use **Design → Insert Placeholder** to add a title, subtitle, body or picture. Drag the frame to move it, use the handles to resize it, or press Delete. **Apply & Close** updates linked slides and preserves manual positioning. Removing a placeholder keeps existing text and pictures as standalone objects.
- **Custom prompts.** Double-click a placeholder on a child layout or choose **Design → Edit Prompt**. Enter instructions and choose **Apply & Close**. Empty placeholders show the instructions during editing only. Use **Reset Prompt** to restore the default hint. Prompts stay out of slide text, browsing, slide shows and image exports.
- **Format Background.** Open **Design → Format Background** or right-click a slide thumbnail or blank canvas area. Select several thumbnails with Shift or Ctrl/⌘ to edit them in one undo step. Choose a solid color, linear gradient, picture, texture or pattern. Adjust picture sizing, tiling and transparency. Reset to the inherited background or apply the current fill to all slides.
- **Background compatibility.** PPTX retains native pattern and tiling settings. Legacy PPT stores patterns, tiled fills and fitted pictures with margins as background images. Reopening allows picture adjustments but loses the original pattern and placement settings.
- **Slide master pictures.** Choose **View → Slide Master → Picture Background**. Select a local PNG or JPEG, choose how it fits, and adjust transparency. To remove existing background overrides, check **Use master background on linked slides and layouts**. Choose **Apply & Close**, then save the PPTX. Other masters are unaffected.
- **Review and present.** Add speaker notes and comments. Press F5 to present from the beginning, Shift+F5 to start from the current slide, and Esc to exit.
- **Save and export.** Choose **Save** to save your changes or **Download** for a separate copy. Use **File** to restore local drafts, export a single PNG, save a ZIP of slide images, or create an image-based PDF.

## Compatibility and storage

Complex animations, text effects and picture fills in legacy PPT files may look different in other applications. For important presentations, download a copy and verify it first. Complex charts, SmartArt, and some shapes may appear simplified. Missing fonts can affect layout. PDF exports contain slide images with no selectable text.

Drafts are stored in IndexedDB in the current browser. Clearing site data removes drafts, so download a copy of important presentations.

## Development

```sh
npm test
npm run build
npm run preview
```

The editor uses TypeScript, Vite, Canvas, and JSZip. Production builds go to `dist/`. See the [OwlOffice Word Metafile License](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web/blob/main/public/owloffice-word-metafile-license.txt) for the metafile rendering code.
