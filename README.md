# Aster UI Office

[![npm version of @getaster/office](https://img.shields.io/npm/v/%40getaster%2Foffice)](https://www.npmjs.com/package/@getaster/office)

Preview Word documents, Excel workbooks and PowerPoint slides in the browser. Each format has its own module worker. Opening a workbook loads only the spreadsheet engine. Your application supplies a File or Blob and decides how to display the result.

Install with `npm install @getaster/office`. Copy the complete `wordcraft/browser`, `gridcraft/browser` and `deckcraft/browser` directories from `node_modules/@getaster/office` to your static assets, preserving the directory structure. You can omit the format you do not use. Serve modules as JavaScript over HTTPS or localhost. The workers need WebAssembly, Web Crypto and permission to import a verified JavaScript blob. If you use a Content Security Policy, the workers need `script-src` permission for `blob:` and 'wasm-unsafe-eval'. Serve workers and their assets from the same origin. Keep each version’s workers, manifests and assets together.

The Word engine comes in two parts. Opening a document downloads the viewing
part, `view.wasm.gz.bin`. The editing part, `edit.wasm.gz.bin`, downloads when
someone starts to edit, and joins the engine that is already running, so the
document stays open. A few documents need the editing part to be shown, and the
worker then fetches it by itself. Serve both files with their bytes intact and
no HTTP `Content-Encoding` header. The worker verifies each stored file,
decompresses it with the browser's Decompression Streams API, and verifies the
decoded module before loading it.

Someone can open a document and choose Edit much later, after you have deployed
a new version. Serve each version's workers and assets from their own versioned
URL, such as `/office/1.2.3/wordcraft/browser/`, and never change the files at
that URL. Keep each version there for as long as you support tabs that opened
with it.

## Show download progress

Pass `onProgress` to `openDocument`, `openWorkbook` or `openPresentation` to follow the engine download. It receives `{ loaded, total }` in bytes, about ten times a second and once when the download finishes. It covers the engine and its fonts, not your file. The page keeps each engine after its first file, so later files download nothing and report no progress. It is released when the page closes.

```js
async function openWithProgress(file, bar) {
  const { openDocument } = await import('/office/wordcraft/browser/docx.mjs');
  return openDocument(file, {
    onProgress({ loaded, total }) {
      if (total === undefined) return bar.removeAttribute('value');
      bar.max = total;
      bar.value = loaded;
    },
  });
}
```

`total` can be `undefined`, so show an indeterminate bar then. A few Word documents need the editing part to be shown. For these `total` grows once during `openDocument`. Keep showing your own loading state until the promise settles, since the engine still has to start after the download.

For editing, pass the same callback to `prepareEditing({ onProgress })`. It also follows a download that has already started. If the download fails and you try again, progress starts from 0.

## Read and edit a Word document

```js
async function reviseWordFile(file, original, replacement) {
  const { openDocument } = await import('/office/wordcraft/browser/docx.mjs');
  const doc = await openDocument(file);
  try {
    const paragraphs = await doc.paragraphs();
    const index = paragraphs.findIndex(text => text.includes(original));
    if (index < 0) throw new Error('Text not found');
    const start = paragraphs[index].indexOf(original);
    await doc.replace(index, start, start + original.length, replacement);
    return await doc.saveCopy();
  } finally {
    doc.close();
  }
}
```

Use `doc.pages` for pagination and `await doc.render(0, 800)` for the first page. The result contains an ImageData object named `image` and a `description` of body paragraphs starting on that page. The requested width is in output pixels, capped at the page’s natural 96 dpi width. Pass `{ reflowWidth: 390 }` when opening for a narrow layout.

`replace` and `saveCopy` download the editing part if it isn't loaded yet. To start the download as soon as someone chooses Edit, call `prepareEditing()`. Pages keep drawing while it runs.

```js
async function startEditing(doc, showEditor, showProblem) {
  try {
    await doc.prepareEditing();
    showEditor();
  } catch (error) {
    if (error.code !== 'editing-unavailable') throw error;
    showProblem('Editing could not be loaded. Check your connection and try again.');
  }
}
```

If the download fails, `prepareEditing`, `replace` and `saveCopy` reject with the error code `editing-unavailable`. The document stays open and unchanged, and you can call them again. Edits you sent before the failure fail with it, so a later edit never goes ahead without an earlier one.

`editing-unavailable` is only about editing. When a document needs the editing part to be shown and it can't be downloaded, viewing fails instead. `openDocument` then rejects with an ordinary download error, and no document is open. If the document was already open, `render` rejects in the same way, and you can ask for the page again.

Edits use JavaScript string offsets within a single body paragraph. Call `undo()` or `redo()` to revisit changes. Keep the original and review the saved copy, especially for documents with fields or complex formatting. Use trusted documents. The reader checks declared archive sizes and limits layout to 500 pages. Chinese, Japanese or Korean body text can trigger `fonts-unavailable`.

## Structured editing in Word

In the [Solent Cup example](https://getaster.now/open-source/aster-ui/data-and-reporting/#office), choose **Try it!** under **Structured editing in Word**. Select Aurora and the invitation addresses Sam and names the Aurora crew. You can change the greeting and venue before downloading a Word copy.

The app supplies the crew list, remembers each greeting and decides which paragraphs to update. Aster UI Office reads the DOCX, replaces the text and saves a copy in the browser. The document stays on the device. Editing the copy leaves the crew record unchanged.

Pass the original [invitation template](https://getaster.now/samples/solent/Invitation.docx) as a File or Blob. Its third and fourth paragraphs hold the greeting and invitation. If you change the template layout, check those positions.

```js
async function invite(file, { skipper, boat }, venue, greeting = `Dear ${skipper},`) {
  const { openDocument } = await import('/office/wordcraft/browser/docx.mjs');
  const doc = await openDocument(file);
  try {
    const paragraphs = await doc.paragraphs();
    const invitation = `Congratulations on winning the title! We’d love to see the whole ${boat} crew ${venue} at five to collect the cup.`;
    await doc.replace(2, 0, paragraphs[2].length, greeting);
    await doc.replace(3, 0, paragraphs[3].length, invitation);
    return await doc.saveCopy();
  } finally {
    doc.close();
  }
}
```

## Display a slide

With the directories mounted under `/office/`, pass a presentation file and a canvas to this function. Keep the session open for navigation and call `close()` when the viewer closes.

```js
async function showFirstSlide(file, canvas) {
  const { openPresentation } = await import('/office/deckcraft/browser/pptx.mjs');
  const deck = await openPresentation(file);
  try {
    const { image, description } = await deck.render(0);
    canvas.width = image.width;
    canvas.height = image.height;
    canvas.getContext('2d').putImageData(image, 0, 0);
    canvas.setAttribute('aria-label', description || deck.titles[0] || 'Slide 1');
  } finally {
    deck.close();
  }
}
```

Use `deck.slides` and `deck.titles` to build a slide picker. Slides are static and rendered on request. Descriptions include authored shape text and alternative text. Presentations requiring unavailable Chinese or Japanese fonts can reject with error code `fonts-unavailable`. Offer the original download when preview fails.

## Read a worksheet

```js
async function firstSheet(file) {
  const { openWorkbook } = await import('/office/gridcraft/browser/xlsx.mjs');
  const book = await openWorkbook(file);
  try {
    if (!book.sheets.length) return [];
    const sheet = await book.values(0);
    return sheet.rows;
  } finally {
    book.close();
  }
}
```

The workbook lists visible sheets. Values are formatted strings from the file, including saved formula results. A formula with no saved result is calculated on opening, for up to three seconds in all. One that can't be calculated stays blank, as does every formula that depends on it, and `formulasOmitted` counts them. The preview covers up to 200 rows and 32 columns. Check `clipped` for truncation. Use the returned row heights and column widths to honour hidden rows and columns. Charts may include values from hidden cells.

The `values` result also includes layout and formatting data for the preview:

- `styles` and `presentation` give each cell its font, colours, borders and alignment, including table styles and the rules of conditional formatting. `looks` adds data bars and icons.
- `pictures`, `shapes`, `charts` and `sparklines` each have a `frame`: x, y, width and height in pixels from the sheet's first cell. A picture's `image` is a Blob.
- `objectsOmitted` counts objects on the sheet that can't be drawn. `workbookIncomplete` says that something in the workbook was left out or drawn in a simpler form, such as grouped shapes, embedded objects or a star drawn as a rectangle. Tell people, and offer the original file.

The conversation preview in `@getaster/elements-preview` draws all of this. To use the same view elsewhere, call its `workbookView`.

All three entry points accept files up to 5 MiB and an optional second argument `{ signal }` for cancellation. Sheet and slide indices start at zero. Bundlers that preserve worker URLs and adjacent assets can use the package entry points `@getaster/office/docx`, `@getaster/office/xlsx` and `@getaster/office/pptx`.

## Acknowledgements

Aster UI Office builds on [WordCraft](https://github.com/storytold/wordcraft), [GridCraft](https://github.com/storytold/gridcraft) and [DeckCraft](https://github.com/storytold/deckcraft) by the ArtCraft Team and their contributors. We’re grateful for their work in bringing document processing to the browser.

## Licensing

`@getaster/office` is licensed under Apache-2.0. Each engine includes separate third-party notices and licence texts.
