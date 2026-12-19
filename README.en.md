# dsh-doc-annotate · Sidebar annotations for DSH

[中文](README.md) · [MIT License](LICENSE)

Preview, annotate, and revise Markdown and Word documents **directly in the DeepSeek Harness (DSH) right sidebar**. When you are done, one click turns every note and edit into a single instruction in the composer; the session's AI then applies it to the original file.

![dsh-doc-annotate icon](assets/icon-180.png)

## Features

- **Native Word preview without Office or LibreOffice** — `.docx` / `.docm` files are unpacked in the browser and rendered as paragraphs, headings, lists, quotes, tables, and inline images, sharing the same review surface as Markdown.
- **Two ways to annotate** — hover a paragraph and click `+` for a paragraph note (rewrite / addition / question), or select a sentence or a table-cell range and use the floating toolbar: **delete / rewrite / add / question**. Choosing *delete* draws a strikethrough immediately, no dialog.
- **Revision mode** — toggle **修订** in the bottom bar and click a paragraph or table cell to edit it in place. Deleted text shows as strikethrough, new text as underlined; each edit can be accepted, re-edited, or discarded individually or in bulk.
- **Precise locators** — notes and edits carry locators (`P<n>`, `T<k>·r<i>c<j>`) so the sent instruction points at the exact paragraph, selection, or table cell.
- **One-shot send** — the bottom bar compiles all notes and revisions, with original text and requirements, and appends the instruction to the composer. It never sends automatically.
- **Saved locally** — notes and revisions are stored in browser `localStorage` per file path; they survive refreshes and tab switches.
- **No network, no upload** — documents are parsed in the current DSH view; the plugin itself makes no network requests.

## Screenshots

> Captured from the real DSH interface. The demo files ship with this repository and contain no real research data.

### Word preview: headings, tables, and images

![Word preview](assets/screenshots/01-word-preview.png)

### Paragraph and table annotations: three note kinds, numbered badges

![Annotations](assets/screenshots/02-word-annotations.png)

### Revision mode: edit in place, strikethrough + new text

![Revision mode](assets/screenshots/03-word-revisions.png)

### Send to composer: notes and revisions in one instruction

![Send to composer](assets/screenshots/04-send-to-composer.png)

## Install

Requires DeepSeek Harness (desktop or web) and a `git` executable on PATH (needed to install from GitHub source). The plugin is not published to npm; install it directly from GitHub:

```sh
dsh plugin add github:XIEBINtech/dsh-doc-annotate
```

Restart DSH (or reload the page) afterwards. Uninstall:

```sh
dsh plugin remove dsh-doc-annotate
```

`package.json` declares both `dsh.bundle` and `dsh.client`, so manual profile setup (`dependencies` + `pnpm install`) also works.

## Usage

1. Open a `.md` / `.markdown` / `.docx` / `.docm` file from the file tree. The right sidebar opens the dsh-doc-annotate preview. If a built-in viewer is showing, pick dsh-doc-annotate in the preview title dropdown.
2. **Annotate** — hover a paragraph and click `+`, or select a sentence or a table-cell range and use the floating toolbar. Notes appear as amber numbered badges; click a badge to view, edit, dismiss, or delete the note.
3. **Revise in place** — toggle **修订** in the bottom bar, then click a paragraph or table cell and type, delete, or press Enter for a new paragraph. Click outside or press `Esc` to finish. Old text shows struck through, new text as a blue underline.
4. **Send** — click **发送到输入框**. A grouped instruction appears in the composer; review it and press Enter yourself. The AI applies the changes at the given locators.
5. The plugin never rewrites files on disk by itself; the session's AI performs the actual edit.

See [docs/DETAIL.md](docs/DETAIL.md) (Chinese) for the complete interaction guide, shortcuts, locators, and limits.

## Supported formats

| File | Preview | Annotations | Revision mode |
| --- | --- | --- | --- |
| Markdown (`.md` / `.markdown`) | ✅ | ✅ | ✅ |
| Word (`.docx` / `.docm`) | ✅ | ✅ | ✅ |
| Legacy Word `.doc` | handled by the existing viewer | — | — |
| Excel / PowerPoint / PDF | not handled | — | — |

The Word view reads only `word/document.xml` and body-referenced images and renders paragraph by paragraph: no page layout, headers/footers, footnotes, text boxes, tracked-change history, complex fields, or SmartArt. Paragraphs containing images can only be annotated as a whole.

## Development and tests

```sh
node --check client.js
node test/docx.test.mjs
```

The repository ships a privacy-free Word and Markdown demo in `examples/`.

- `client.js` — all client-side logic (preview registration, DOCX parser, annotation/revision state, composer payload).
- `index.js` — plugin entry (empty `apply`, runtime shell only).
- `cordis.patch.yml` — DSH plugin manifest.
- `locale/` — Chinese and English UI strings.
- `docs/DETAIL.md` — full feature and limitation notes (Chinese).

## License

[MIT](LICENSE) © 2026 XIEBINtech
