/* Script Modes — switches the current paragraph between script styles.
   The style names below must match the styles in Script Template.dotx. */

const VERSION = "1.3";

function setWatch(text) {
  const el = document.getElementById("watch");
  if (el) el.textContent = "Version " + VERSION + " · Return watcher: " + text;
}

const MODES = [
  { id: "CHARACTER",     style: "Character" },
  { id: "PARENTHETICAL", style: "Parenthetical" },
  { id: "DIALOGUE",      style: "Dialogue" },
  { id: "ACTION",        style: "Action", aliases: ["Stage Direction"] },
  { id: "LYRIC",         style: "Lyric" },
  { id: "SONGTITLE",     style: "Song Title" },
  { id: "SCENEHEADING",  style: "Scene Heading" },
];

function findMode(styleName) {
  if (!styleName) return -1;
  const s = styleName.trim().toLowerCase();
  return MODES.findIndex(m => m.style.toLowerCase() === s ||
    (m.aliases || []).some(a => a.toLowerCase() === s));
}

function setStatus(text, isError) {
  const el = document.getElementById("status");
  if (el) { el.textContent = text; el.className = isError ? "error" : ""; }
}

// Applies a mode to every paragraph in the selection.
// `pick` receives the index of the first paragraph's current mode (-1 if none) and returns the new index.
async function applyMode(pick) {
  try {
    await Word.run(async (context) => {
      const paras = context.document.getSelection().paragraphs;
      paras.load("items/style,items/text");
      await context.sync();
      if (paras.items.length === 0) return;
      const target = MODES[pick(findMode(paras.items[0].style))];
      const toParen = isParenthetical(target.style);
      handlingReturn = true;   // our own edits shouldn't trigger the Return logic
      paras.items.forEach(p => {
        const text = p.text.trim();
        const wasParen = isParenthetical(p.style);
        p.style = target.style;
        if (toParen && !wasParen) {
          if (text === "") insertParens(p);
          else if (!text.startsWith("(")) { p.insertText("(", "Start"); p.insertText(")", "End"); }
        } else if (!toParen && wasParen && isBlank(text) && text !== "") {
          p.clear();   // drop an empty "()" when leaving Parenthetical
        }
      });
      await context.sync();
      handlingReturn = false;
      showMode(target.style);
    });
  } catch (err) {
    handlingReturn = false;
    console.error(err);
    setStatus("Error: " + (err.message || err) + ". Couldn't switch mode. Is this document made from Script Template? (The script styles need to be in the document.)", true);
  }
}

const next = i => (i < 0 ? 0 : (i + 1) % MODES.length);
const prev = i => (i < 0 ? MODES.length - 1 : (i - 1 + MODES.length) % MODES.length);

// Ribbon buttons pass an event that must be completed; keyboard shortcuts don't.
function action(fn) {
  return (event) => fn().finally(() => { if (event && event.completed) event.completed(); });
}

function showMode(styleName) {
  const i = findMode(styleName);
  document.querySelectorAll("[data-mode]").forEach(b =>
    b.classList.toggle("active", Number(b.dataset.mode) === i));
  const cur = document.getElementById("current");
  if (cur) cur.textContent = i >= 0 ? MODES[i].style : (styleName || "—") + " (not a script mode)";
  setStatus("", false);
}

async function refreshCurrent() {
  try {
    await Word.run(async (context) => {
      const p = context.document.getSelection().paragraphs.getFirst();
      p.load("style");
      await context.sync();
      showMode(p.style);
    });
  } catch (e) { /* ignore */ }
}

// Return on an empty line moves on without leaving a blank line behind.
// Dialogue and Action continue on Return, so on an empty line they also switch to the next mode.
const DOUBLE_RETURN = {
  "dialogue": "Action",
  "action": "Character",
  "stage direction": "Character",
};
// Modes whose empty lines are removed when you press Return on them. (Lyric is left out, so a blank line can separate verses.)
const SKIP_EMPTY = ["character", "parenthetical", "dialogue", "action", "stage direction", "song title", "scene heading"];
// A line counts as empty if it has no text, or only an empty pair of parentheses.
const isBlank = t => /^\s*(\(\s*\))?\s*$/.test(t || "");
const isParenthetical = st => (st || "").trim().toLowerCase() === "parenthetical";

// Types "()" into an empty paragraph and puts the cursor between them.
function insertParens(p) {
  const open = p.insertText("(", "Start");
  p.insertText(")", "End");
  open.getRange("End").select();
}

let handlingReturn = false;

async function onParagraphAdded(event) {
  if (handlingReturn) return;
  if (event && event.source && event.source !== "Local") return;
  handlingReturn = true;
  setWatch("on (last Return seen " + new Date().toLocaleTimeString() + ")");
  try {
    await Word.run(async (context) => {
      for (const id of (event.paragraphIds || [])) {
        const p = context.document.getParagraphByUniqueLocalId(id);
        const prev = p.getPreviousOrNullObject();
        p.load("style,text");
        prev.load("style,text");
        await context.sync();
        if (prev.isNullObject) continue;
        const key = (prev.style || "").trim().toLowerCase();
        const newKey = (p.style || "").trim().toLowerCase();

        // Return pressed inside a parenthetical, just before its ")": keep the ")" on the parenthetical line.
        if (key === "parenthetical" && /^\s*\)/.test(p.text)) {
          const rest = p.text.replace(/^\s*\)/, "");
          if (isBlank(prev.text + ")")) prev.delete();      // it was an empty "()": drop the line
          else prev.insertText(")", "End");
          if (rest.trim() === "") p.clear(); else p.insertText(rest, "Replace");
          p.getRange("Start").select();
          await context.sync();
          showMode(p.style);
          continue;
        }

        let finalStyle = p.style;
        // Return on an empty line: remove that line, and switch Dialogue/Action on to the next mode.
        if (SKIP_EMPTY.includes(key) && isBlank(prev.text) && isBlank(p.text)) {
          const target = newKey === key ? DOUBLE_RETURN[key] : null;
          prev.delete();
          if (target) { p.style = target; finalStyle = target; }
        }

        // A new, empty Parenthetical line gets its parentheses.
        if (isParenthetical(finalStyle) && p.text.trim() === "") insertParens(p);

        await context.sync();
        showMode(finalStyle);
      }
    });
  } catch (err) {
    console.error(err);
    setWatch("error: " + (err.message || err));
  } finally {
    handlingReturn = false;
  }
}

async function watchReturns() {
  if (!Office.context.requirements.isSetSupported("WordApi", "1.6")) { setWatch("not supported in this Word version"); return; }
  try {
    await Word.run(async (context) => {
      context.document.onParagraphAdded.add(onParagraphAdded);
      await context.sync();
    });
    setWatch("on");
  } catch (err) { console.error(err); setWatch("error: " + (err.message || err)); }
}

Office.onReady(() => {
  // Load the add-in automatically whenever Word opens a document, so double Return always works.
  try { Office.addin.setStartupBehavior(Office.StartupBehavior.load); } catch (e) { /* older Word */ }
  watchReturns();

  Office.actions.associate("NEXTMODE", action(() => applyMode(next)));
  Office.actions.associate("PREVMODE", action(() => applyMode(prev)));
  MODES.forEach((m, i) => Office.actions.associate(m.id, action(() => applyMode(() => i))));

  // Task pane UI
  const list = document.getElementById("modes");
  if (list) {
    const mac = /Mac/.test(navigator.platform);
    const mod = mac ? "⌘⌥⇧" : "Ctrl+Alt+Shift+";
    document.querySelectorAll(".mod").forEach(e => e.textContent = mod);
    MODES.forEach((m, i) => {
      const b = document.createElement("button");
      b.dataset.mode = i;
      b.innerHTML = `<span>${m.style}</span><kbd>${mod}${i + 1}</kbd>`;
      b.onclick = () => applyMode(() => i);
      list.appendChild(b);
    });
    document.getElementById("prev").onclick = () => applyMode(prev);
    document.getElementById("next").onclick = () => applyMode(next);
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, refreshCurrent);
    refreshCurrent();
  }
});
