/* Script Modes — switches the current paragraph between script styles.
   The style names below must match the styles in Script Template.dotx. */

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
      paras.load("items/style");
      await context.sync();
      if (paras.items.length === 0) return;
      const target = MODES[pick(findMode(paras.items[0].style))];
      paras.items.forEach(p => { p.style = target.style; });
      await context.sync();
      showMode(target.style);
    });
  } catch (err) {
    console.error(err);
    setStatus("Couldn't switch mode. Is this document made from Script Template? (The script styles need to be in the document.)", true);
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

Office.onReady(() => {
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
