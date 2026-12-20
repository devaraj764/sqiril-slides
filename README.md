# Slides for Sqiril Copilot

A PowerPoint editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot). Open a `.pptx` in Sqiril, edit it yourself, and watch the Copilot change slides live, with **Keep** and **Undo** for each change.

## How it works

The Copilot reads and changes the slides of `.pptx` files in the folders you chose, using this app's tools. You open the same file in the editor (the app's screen) and see:

- a strip of slide thumbnails on the left and the slide at its real proportions, with the text, pictures, shapes, tables, fills, outlines and backgrounds the file has, including the decoration that comes from the slide's layout and master;
- the Copilot's changes outlined on the slide, with the old and new wording in a panel and **Keep** or **Undo** for each change (Undo puts the file back exactly as it was);
- your own typing, formatting and moving saved into the same file a moment after you stop.

**Only what changes is touched.** The app patches the XML of the slides, so the theme, the master, the layouts, animations and transitions, charts, SmartArt, embedded media, pictures you do not change and the formatting of every other word stay byte for byte as PowerPoint wrote them.

## In the editor

- **Slides:** click a thumbnail to go to it, drag one to reorder, arrow keys to step. The **Slide** menu adds a slide from any layout of the deck, duplicates the current one or deletes it (a deck keeps at least one slide).
- **Text:** click a text box and type. Enter makes a paragraph, Backspace at the start joins it to the one before. The bar sets font, size, bold, italic, underline and colour for the selected letters (or the whole box when only the box is selected), alignment, bullets and numbers, and the list level. Ctrl+B, I and U work too.
- **Shapes:** click a shape to select it. Drag it to move it, drag a handle to resize it, nudge it with the arrow keys (Shift for bigger steps), change its fill and outline colour, delete it with the Delete key or the bin.
- **Insert:** a text box, a picture (PNG, JPEG or GIF from a file; big photos are brought down to fit) or a shape (rectangle, rounded rectangle, oval, triangle, diamond, arrow, star, line).
- **Tables:** edit the text of each cell, and use the **Table** menu to add a row above or below, add a column left or right, or delete the row or column you are in. The table keeps its width.
- **New presentation:** the button on the file list makes an empty deck (16:9, with a title slide and six layouts) in the folder you have chosen, and opens it.
- **Speaker notes** sit under the slide and are saved with the deck.
- **Undo and redo** of your own edits, with the buttons or Ctrl+Z and Ctrl+Y.
- **Open from the Files page:** "Open in Slides" on a `.pptx` opens that file straight away. Otherwise a small explorer lists the decks in your folders, with search, folder chips and sorting.
- **Empty placeholders** say "Click to add text" in the editor (those words are not in the file).

## Tools for the Copilot

| Tool | What it does |
| --- | --- |
| `slides_read` | the deck as numbered slides with each shape's id, kind, position, size, text, tables and notes, whole or one slide |
| `slides_create` | makes a new, empty deck from the built-in template: 16:9 or 4:3, a palette (blue, green, orange, slate or dark), a font, and the title and subtitle of the first slide; it never replaces a file |
| `slides_apply` | text edits (`set`, `replace`, `cell`, `notes`), table edits (`addrow`, `deleterow`, `addcol`, `deletecol`), look edits (`format`, `paragraph`, `style`), shape edits (`move`, `addtext`, `addshape`, `addpicture`, `deleteshape`) and slide edits (`addslide`, `duplicate`, `deleteslide`, `moveslide`) |
| `slides_check` | looks for trouble from the numbers: shapes off the slide, text that will not fit its box, shapes on top of each other |
| `slides_changes`, `slides_undo`, `slides_keep` | review the Copilot's changes |
| `slides_list`, `slides_load`, `slides_version`, `slides_save_edits`, `slides_media`, `slides_history`, `slides_step_back`, `slides_step_forward` | what the editor screen uses |

Slide numbers in one `slides_apply` call always mean the slides as they were before the call, so adding, moving or deleting slides in the same call never shifts later edits. Shapes are addressed by their id as `slides_read` shows it. Every tool can be switched off, or set to ask every time, on the app's page in Sqiril.

`slides_check` is how the Copilot looks at its own work: this app has no way to hand the Copilot a picture of a slide, so the check works from sizes and positions, and its text-fit estimate is rough.

## What it does not do yet

- **Animations and transitions** are kept in the file but not shown or editable.
- **Charts, SmartArt, embedded video and audio, and other objects** are shown as a labelled box and kept as they are. A group shows as one box; its contents are not drawn separately and cannot be edited here. Rotated and flipped shapes are drawn roughly.
- **Masters, layouts and themes** can be used but not changed. A new slide takes the layout you choose. The built-in template is plain and clean (a title, a text area, a thin accent bar): for a designed deck, give the Copilot a template of yours to work on a copy of.
- **Tables:** rows and columns can be added and deleted, but not in a table with merged cells; merging, widths and shading cannot be changed here.
- **Text fit:** a text box that PowerPoint shrinks to fit (autofit) is drawn at its stored scale and is not shrunk again while you type.
- **One shape at a time:** there is no selecting several shapes, grouping, aligning, layering or copy and paste of shapes between slides.
- **Pictures:** only PNG, JPEG and GIF can be added, up to 8 MB through the Copilot's tool; there is no cropping. Pictures that PowerPoint stores in other formats are shown if the browser can draw them.
- **Fonts:** fonts you do not have installed are drawn with a similar one; the file keeps the font it names.
- Undo and redo follow your own edits, not the Copilot's, and stop at 40 steps; they refuse if something else changed the file since.
- **Presenting** and exporting to PDF are not here.
- Only `.pptx`; `.ppt` and `.odp` do not open.
- It has been checked with LibreOffice, not with Microsoft PowerPoint.

## Safety

The app runs in Sqiril's sandbox: it can read and write only the folders you gave it, cannot reach the network, and cannot start other programs. The editor screen runs in a sandboxed frame with no network and no access to the Sqiril page around it; it talks to the app's tools only.

## Build and test

```bash
npm install
npm run check     # build the app into dist/ and run the tests
npm run compat    # does LibreOffice open and draw what the app writes? needs soffice, pdftotext, pdfimages, pdfinfo
npm run e2e       # real Sqiril + headless Chrome; needs SQIRIL_REPO (a built Sqiril checkout) and CHROME
```

Install it in Sqiril from the Apps page ("Install from a folder": `dist/`), or from the apps list once a release is published. A release is made by pushing a `v<version>` tag; the workflow builds, tests, publishes it as a GitHub release and registers it with the Sqiril site.

MIT licence.
