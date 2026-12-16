# OwlOffice Slide

[简体中文](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web#readme) · English · [npm](https://www.npmjs.com/package/@owloffice/slide)

OwlOffice Slide is a browser-based presentation editor. Open legacy PPT files for viewing or edit, present, and save PPTX files. The browser handles parsing, rendering, and export locally without a backend.

## Live demo

**[Open editor](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=en)** · **[Browse slides](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?mode=browse&lang=en)** · **[Open a legacy PPT](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?sample=ppt&lang=en)**

Click either screenshot to try the five-slide sample, or drop in a local presentation.

### Opening PowerPoint 97–2003 files

Choose **Open** or drop a local `.ppt` file onto the page. The browser reads binary PPT files directly in read-only mode. Search text, present slides, or export images and PDFs. Select **Notes** at the bottom of slides that have speaker notes. Hidden slides remain in the thumbnail pane and are skipped during sequential playback.

Opening a `.pptx` restores the previous editing or viewing mode. Editing legacy PPT, converting it to PPTX, and opening encrypted presentations are unsupported.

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
- `setBrowseMode(true)` enables temporary browsing. `setReadOnly(true)` locks the interface until the host calls `setReadOnly(false)`. Legacy PPT files always remain read-only.
- `goToSlide(2)` jumps to the second slide. Read `currentSlide` and `slideCount` for the one-based slide number and total. Use `setLocale('zh-CN')` to switch to Chinese.
- `await viewer.exportFile()` returns a `File` for the open PPTX. Embedded instances leave draft storage to the host. Call `viewer.destroy()` on unmount.
- Each instance uses its own same-origin iframe. Styles, scripts, and the blank template are bundled. The host page's content security policy must allow inline scripts and styles.

### Saving changes

Select **Save** in the top bar or the **File** menu, or press **Ctrl+S / ⌘+S**. In browsers with file system access, choose a PPTX destination on the first save. Later saves reuse it until another presentation is opened. If an external change is detected, saving stops. Save again under a different name. Other browsers download a PPTX copy.

For an embedded editor, replace the viewer example with the following code. The host supplies the example endpoint `/api/slides/current`. The `onSave` callback receives a PPTX `File`. Omit it to use local saving.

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

Call `await editor.save()` to trigger the same action. It returns `true` on success and `false` if the picker was cancelled. File or callback errors reject the promise. Read `editor.dirty` to detect unsaved changes, including edits made while a save was running. `exportFile()` generates a file without changing this state.

## Run locally

Use Node.js 22.12+ and npm. Run these commands in the project directory.

```sh
npm ci
npm run dev
```

Open the URL printed in the terminal in a modern browser. Try the bundled [FORMA sample presentation](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/forma.pptx), choose **Open** for a local file, or select **New** to start with a blank slide.

Select **English** or **简体中文** in the top bar to switch languages without reopening the presentation. The browser remembers your choice. You can also append `?lang=en` or `?lang=zh-CN` to the URL. The presentation text stays in its original language.

## Working with slides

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
- **Slide master pictures.** Choose **View → Slide Master → Picture Background**. Select a local PNG or JPEG, choose how it fits, and adjust transparency. To remove existing background overrides, check **Use master background on linked slides and layouts**. Choose **Apply & Close**, then save the PPTX. Other masters are unaffected.
- **Review and present.** Add speaker notes and comments. Press F5 to present from the beginning, Shift+F5 to start from the current slide, and Esc to exit.
- **Save and export.** Choose **Save** to save your changes or **Download** for a separate copy. Use **File** to restore local drafts, export a single PNG, save a ZIP of slide images, or create an image-based PDF.

## Compatibility and storage

Legacy PPT files open in read-only mode. Complex charts, SmartArt, and some shapes may appear simplified. Missing fonts can affect layout. PDF exports contain slide images with no selectable text.

Drafts are stored in IndexedDB in the current browser. Clearing site data removes drafts, so download a copy of important presentations.

## Development

```sh
npm test
npm run build
npm run preview
```

The editor uses TypeScript, Vite, Canvas, and JSZip. Production builds go to `dist/`. See the [OwlOffice Word Metafile License](https://github.com/jenson-zhang-Linghao/OwlOffice-slide-web/blob/main/public/owloffice-word-metafile-license.txt) for the metafile rendering code.
