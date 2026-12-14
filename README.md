# Aster UI Office

[![npm version of @getaster/office](https://img.shields.io/npm/v/%40getaster%2Foffice)](https://www.npmjs.com/package/@getaster/office)

Preview Word documents, Excel workbooks and PowerPoint slides in the browser. Each format has its own module worker. Opening a workbook loads only the spreadsheet engine. Your application supplies a File or Blob and decides how to display the result.

Install with `npm install @getaster/office`. Copy the complete `wordcraft/browser`, `gridcraft/browser` and `deckcraft/browser` directories from `node_modules/@getaster/office` to your static assets, preserving the directory structure. You can omit the format you do not use. Serve modules as JavaScript over HTTPS or localhost. The workers need WebAssembly, Web Crypto and permission to import a verified JavaScript blob. If you use a Content Security Policy, the workers need `script-src` permission for `blob:` and 'wasm-unsafe-eval'. Serve workers and their assets from the same origin. Keep each version’s workers, manifests and assets together.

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

The workbook lists visible sheets. Values are formatted strings from the file, including cached formula results. The preview covers up to 200 rows and 32 columns. Check `clipped` for truncation. Use the returned row heights and column widths to honour hidden rows and columns. Charts may include values from hidden cells.

All three entry points accept files up to 5 MiB and an optional second argument `{ signal }` for cancellation. Sheet and slide indices start at zero. Bundlers that preserve worker URLs and adjacent assets can use the package entry points `@getaster/office/docx`, `@getaster/office/xlsx` and `@getaster/office/pptx`.

## Acknowledgements

Aster UI Office builds on [WordCraft](https://github.com/storytold/wordcraft), [GridCraft](https://github.com/storytold/gridcraft) and [DeckCraft](https://github.com/storytold/deckcraft) by the ArtCraft Team and their contributors. We’re grateful for their work in bringing document processing to the browser.

## Licensing

`@getaster/office` is licensed under Apache-2.0. Each engine includes separate third-party notices and licence texts.
