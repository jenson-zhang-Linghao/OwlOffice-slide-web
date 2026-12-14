# OwlOffice Slide

**[Live Demo](https://jenson-zhang-linghao.github.io/OwlOffice-slide-web/?lang=en)** · [简体中文](README.md) · English

OwlOffice Slide is a browser-based presentation editor. Drop in a PPTX file, edit your slides, present them, and download a new PPTX. The browser handles parsing, rendering, and export locally without a backend.

![OwlOffice Slide showing the FORMA sample presentation, slide thumbnails and Home ribbon in English](docs/slide-en.png)

## Quick start

Use Node.js 22.12+ and npm. Run these commands in the project directory.

```sh
npm ci
npm run dev
```

Open the URL printed in the terminal in a modern browser. Try the bundled [FORMA sample presentation](public/forma.pptx), choose **Open** for a local file, or select **New** to start with a blank slide.

Select **English** or **简体中文** in the top bar to switch languages without reopening the presentation. The browser remembers your choice. You can also append `?lang=en` or `?lang=zh-CN` to the URL. The presentation text stays in its original language.

## Working with slides

- **Edit content.** Double-click a text box to edit it in place. Insert pictures, shapes, connectors, tables, and charts. Select multiple objects to group, align, or reorder them.
- **Organize slides.** Drag thumbnails to reorder slides. Right-click to duplicate or hide slides and manage sections.
- **Change backgrounds.** Choose a background under **Design** for the current slide or select **Apply to All**. Use **View → Slide Master** to edit shared graphics and backgrounds. To replace individual background overrides, check **Use master background on linked slides and layouts**, then choose **Apply & Close**.
- **Review and present.** Add speaker notes and comments. Press F5 to present from the beginning, Shift+F5 to start from the current slide, and Esc to exit.
- **Save and export.** Choose **Download** for a PPTX copy. Use **File** to restore local drafts, export a single PNG, save a ZIP of slide images, or create an image-based PDF.

## Compatibility and storage

Legacy PPT files open in read-only mode. Complex charts, SmartArt, and some shapes may appear simplified. Missing fonts can affect layout. PDF exports contain slide images with no selectable text.

Drafts are stored in IndexedDB in the current browser. Clearing site data removes drafts, so download a copy of important presentations.

## Development

```sh
npm test
npm run build
npm run preview
```

The editor uses TypeScript, Vite, Canvas, and JSZip. Production builds go to `dist/`. See the [OwlOffice Word Metafile License](public/owloffice-word-metafile-license.txt) for the metafile rendering code.
