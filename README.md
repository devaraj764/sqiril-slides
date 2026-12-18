# Slides for Sqiril Copilot

A presentation editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot): build and edit PowerPoint decks with the Copilot, see every slide, and keep or undo its changes.

## What it will do

**Files:** `.pptx`.

**Tools for the Copilot** (planned, names may change):

- `slides_read`: each slide's shapes and text, with stable ids
- `slides_apply`: operations on slides and shapes (add, move, restyle, rewrite, reorder)
- `slides_render`: a picture of a slide, so the Copilot can check its own layout

**Your control:**

- Each slide the Copilot changed shows before and after
- **Keep** or **Undo** for each Copilot turn
- Slides the Copilot may not change

**Built on:** To be chosen in a prototype. Opening existing decks well is the hard part everywhere. [PPTist](https://github.com/pipipi-pikachu/PPTist) is a full web slide editor but AGPL-3.0, which would make this app AGPL; [PptxGenJS](https://github.com/gitbrent/PptxGenJS) (MIT) writes decks but does not edit them.

## Who does what

| | This app | [File tools](https://github.com/devaraj764/sqiril-file-tools) |
|---|---|---|
| Job | Editing inside one document, by you and by the Copilot, with a screen | Work on files and folders in the background, no screen |
| Examples | Draft a deck from a request, rewrite a slide, reorder slides, change the theme | Find, copy, move, rename, delete; make a new file from a request; convert between formats; PDF pages; pictures; zip |
| Your control | You see each Copilot change, keep it or undo it, and edit by hand | Changes are saved as a copy unless you say otherwise; anything that changes a file asks first |

Editing tools that File tools has today for these files (`pptx_replace_text` (and `pptx_create` stays in File tools for quick decks)) move here when this app ships.

## Status

Planned. Nothing here is installable yet, and the app is not on Sqiril's apps list.

It needs two things first:

1. **App screens in Sqiril Copilot**, so an app can show its editor in Sqiril's window (in a sandboxed frame) and its tools can act on the open document.
2. **[sqiril-app-sdk](https://github.com/devaraj764/sqiril-app-sdk)**, the shared code every Sqiril app uses: the folder rules, safe saving, a snapshot and undo for every Copilot turn, and the link between the editor screen and the Copilot.

## Licence

MIT, unless a part it is built on needs otherwise; that will be decided before the first release.
