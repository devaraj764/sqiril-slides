// Slides: a Sqiril Copilot app with a screen. The Copilot reads and changes PowerPoint files with the tools; you open the same files in the editor
// (ui/), edit them by hand and watch the Copilot's changes appear, with Keep and Undo for each.
import slides from './tools/slides.js';
import { serveApp } from './sdk/index.js';
import app from '../app.json' with { type: 'json' };

await serveApp({ name: app.id, version: app.version, tools: slides });
