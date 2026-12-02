# Kinetic v0.1: PowerPoint motion add-in

Select text or objects, pick a motion, press **Apply**. Each object gets ONE
Animation Pane entry holding all of its keyframes (springs, squash, arcs,
unison beats), timed to the total you choose.

## Files
| File | What it is |
|---|---|
| `manifest.xml` | Tells PowerPoint where the add-in lives |
| `taskpane.html / .css` | The panel |
| `src/engine.js` | Motion presets and the animation XML compiler (add new presets here) |
| `src/pptx.js` | Slide pipeline: split letters, append to the timeline |
| `src/preview.js` | Live preview in the panel |
| `src/app.js` | Buttons, selection, Apply and Undo |
| `install-dev.reg` | Registers the add-in in PowerPoint on this PC |

## One-time setup (about 10 minutes)

### 1. Put it on GitHub Pages
1. Create a new repo called **kinetic** under `edu-my` (public).
2. Upload everything in this folder **except** `install-dev.reg`.
3. Repo **Settings > Pages > Deploy from branch > main / root**.
4. Wait a minute, then open `https://edu-my.github.io/kinetic/taskpane.html`
   in Edge. You should see the panel with a working preview.

If your Pages address is different, find-and-replace
`https://edu-my.github.io/kinetic` in `manifest.xml` with yours.

### 2. Register it in PowerPoint (Windows desktop)
1. Close PowerPoint.
2. Double-click `install-dev.reg` and choose **Yes**.
   (It adds one entry under your user's Office settings pointing to
   `manifest.xml` in this folder. Delete that entry to remove Kinetic.)
3. Open PowerPoint. You'll find **Kinetic** on the **Home** tab, far right.

## Use
1. Select a single-line text box (for Letters) or any objects.
2. Pick a motion. The preview plays your own text.
3. Tune Total time / Stagger / Order / Start, then **Apply to slide**.
4. Shift+F5 to watch. **Undo last apply** restores the slide exactly.

## Good to know
- Apply rebuilds the slide behind the scenes, so PowerPoint's Ctrl+Z
  can't undo it. Use **Undo last apply** instead.
- Letters mode replaces the text box with one box per letter.
- Needs Microsoft 365 PowerPoint recent enough for PowerPointApi 1.8.
- After you change files on GitHub, close and reopen the panel
  (sometimes PowerPoint caches; restart PowerPoint if needed).
