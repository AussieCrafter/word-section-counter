/*
  Section Word Counter: Stage 1
  ------------------------------
  What this file does:
    1. Wraps your selected text in a Word "content control" (an invisible-when-printed
       marker that Word saves inside the .docx file), named with the title you type.
    2. Finds every marker this add-in created and counts the words inside each one.
    3. Keeps those counts up to date while you type.

  Privacy: all counting happens here, inside your browser. This file contains no
  code that sends anything over the internet (no fetch, no XMLHttpRequest, no forms).
*/
"use strict";

// Every marker this add-in creates is labelled with this tag, so it never touches
// content controls that came from somewhere else (e.g. a university template).
// Later stages add extra details after a "|", e.g. "wcs|target=500".
const TAG = "wcs";

const POLL_FAST_MS = 3000;   // check every 3 s if Word's change events aren't available
const POLL_SLOW_MS = 15000;  // gentle safety check when events are available
const DEBOUNCE_MS = 400;     // wait for a short pause in typing before recounting

let eventsSupported = false;
const watchedIds = new Set(); // markers we're already listening to
let pollHandle = null;
let debounceHandle = null;
let refreshing = false;
let refreshQueued = false;
let lastRenderKey = "";

// A message meant for you, rather than a technical error.
class UserError extends Error {}

// ---------------------------------------------------------------------------
// Start-up
// ---------------------------------------------------------------------------

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) {
    setStatus("This panel is part of a Word add-in. Open it from Word to use it.", true);
    return;
  }

  el("addBtn").disabled = false;
  el("refreshBtn").disabled = false;
  el("addBtn").addEventListener("click", addSection);
  el("refreshBtn").addEventListener("click", () => refresh());
  el("nameInput").addEventListener("keydown", (e) => {
    if (e.key === "Enter") addSection();
  });

  // WordApi 1.5 includes "this marker's contents changed" events.
  eventsSupported = Office.context.requirements.isSetSupported("WordApi", "1.5");

  // Also recount whenever the cursor or selection moves (this fires as you type).
  Office.context.document.addHandlerAsync(
    Office.EventType.DocumentSelectionChanged,
    scheduleRefresh,
    () => { /* if this fails, polling still covers us */ }
  );

  startPolling();
  setStatus("");
  refresh();
});

// ---------------------------------------------------------------------------
// Marking a section
// ---------------------------------------------------------------------------

async function addSection() {
  const nameInput = el("nameInput");
  const name = nameInput.value.trim();

  if (!name) {
    showMessage("Type a name for the section first.", "error");
    nameInput.focus();
    return;
  }

  el("addBtn").disabled = true;
  try {
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text,isEmpty");
      await context.sync();

      if (range.isEmpty || !range.text.trim()) {
        throw new UserError("Select some text in your essay first, then click Add section.");
      }

      const marker = range.insertContentControl();
      marker.title = name;          // the name you see on the marker's tab in Word
      marker.tag = TAG;             // how this add-in recognises its own markers
      marker.appearance = "BoundingBox"; // faint outline only when your cursor is inside; never printed
      marker.color = "#7F9A92";     // colour of that outline only; your text formatting is untouched
      await context.sync();
    });

    nameInput.value = "";
    showMessage(`Marked “${name}”.`, "success");
    await refresh();
  } catch (err) {
    showMessage(friendlyError(err), "error");
  } finally {
    el("addBtn").disabled = false;
  }
}

// ---------------------------------------------------------------------------
// Counting
// ---------------------------------------------------------------------------

async function refresh() {
  // If a count is already running, run one more straight after it finishes.
  if (refreshing) { refreshQueued = true; return; }
  refreshing = true;

  try {
    const sections = await Word.run(async (context) => {
      const markers = context.document.contentControls;
      markers.load("items/id,items/tag,items/title,items/text");
      await context.sync();

      return markers.items
        .filter((m) => isOurs(m.tag))
        .map((m) => ({
          id: m.id,
          name: m.title || "Untitled section",
          words: countWords(m.text),
        }));
    });

    render(sections);
    setStatus("");
    el("lastUpdated").textContent = "Last counted at " + new Date().toLocaleTimeString();

    if (eventsSupported && sections.some((s) => !watchedIds.has(s.id))) {
      watchNewMarkers();
    }
  } catch (err) {
    setStatus("Couldn’t read the document. " + friendlyError(err), true);
  } finally {
    refreshing = false;
    if (refreshQueued) { refreshQueued = false; scheduleRefresh(); }
  }
}

/*
  Word's rule: a word is any run of characters between spaces, tabs, line breaks
  or paragraph breaks. Hyphenated words ("person-centred") and words joined by
  an unspaced dash count as one word; a dash or "&" standing on its own between
  spaces counts as a word. Splitting on whitespace reproduces that.
*/
function countWords(text) {
  if (!text) return 0;
  const cleaned = text
    .replace(/[\r\n\t\v\f]/g, " ")                // paragraph marks, line breaks, tabs: word gaps
    .replace(/[\u0000-\u001F\u200B\uFEFF]/g, ""); // Word's hidden control characters: ignored
  const words = cleaned.split(/\s+/).filter((w) => w.length > 0);
  return words.length;
}

function isOurs(tag) {
  return typeof tag === "string" && (tag === TAG || tag.startsWith(TAG + "|"));
}

// ---------------------------------------------------------------------------
// Live updates
// ---------------------------------------------------------------------------

function scheduleRefresh() {
  clearTimeout(debounceHandle);
  debounceHandle = setTimeout(refresh, DEBOUNCE_MS);
}

function startPolling() {
  clearInterval(pollHandle);
  const interval = eventsSupported ? POLL_SLOW_MS : POLL_FAST_MS;
  pollHandle = setInterval(() => {
    if (document.visibilityState !== "hidden") refresh();
  }, interval);
  el("liveMode").textContent = eventsSupported
    ? "Live updates: Word change events, plus a check every 15 seconds."
    : "Live updates: checking every 3 seconds (Word change events not available here).";
}

// Ask Word to tell us when the text inside any of our markers changes.
async function watchNewMarkers() {
  try {
    await Word.run(async (context) => {
      const markers = context.document.contentControls;
      markers.load("items/id,items/tag");
      await context.sync();

      const added = [];
      for (const m of markers.items) {
        if (isOurs(m.tag) && !watchedIds.has(m.id)) {
          m.onDataChanged.add(onWordChange);
          m.onDeleted.add(onWordChange);
          added.push(m.id);
        }
      }
      if (added.length) {
        await context.sync();
        added.forEach((id) => watchedIds.add(id));
      }
    });
  } catch (err) {
    // Events didn't work in this browser/Word version: fall back to frequent checks.
    eventsSupported = false;
    watchedIds.clear();
    startPolling();
  }
}

async function onWordChange() {
  scheduleRefresh();
}

// ---------------------------------------------------------------------------
// Display
// ---------------------------------------------------------------------------

function render(sections) {
  // Only redraw when something actually changed, so the panel doesn't flicker.
  const key = JSON.stringify(sections);
  if (key === lastRenderKey) return;
  lastRenderKey = key;

  const list = el("sectionList");
  list.replaceChildren();

  if (sections.length === 0) {
    const empty = document.createElement("li");
    empty.className = "empty";
    empty.textContent = "No sections yet. Select some text in your essay and add one above.";
    list.append(empty);
    return;
  }

  for (const s of sections) {
    const item = document.createElement("li");
    item.className = "section-item";

    const name = document.createElement("span");
    name.className = "section-name";
    name.textContent = s.name;

    const count = document.createElement("span");
    count.className = "section-count";
    count.textContent = s.words.toLocaleString();
    const unit = document.createElement("small");
    unit.textContent = s.words === 1 ? "word" : "words";
    count.append(unit);

    item.append(name, count);
    list.append(item);
  }
}

function setStatus(text, isError = false) {
  const status = el("status");
  status.textContent = text;
  status.classList.toggle("error", isError);
}

function showMessage(text, kind) {
  const message = el("message");
  message.textContent = text;
  message.className = "message " + (kind || "");
}

function friendlyError(err) {
  if (err instanceof UserError) return err.message;
  const code = err && err.code;
  if (code === "AccessDenied") {
    return "Word won’t let the add-in change this document. Check you’re in Editing mode (not Viewing) and that the file is a .docx.";
  }
  if (code === "InvalidArgument" || code === "InvalidRequest" || code === "NotAllowed") {
    return "Word couldn’t mark that selection. A section has to sit completely inside, or completely outside, any other section. Try selecting a little more or less text.";
  }
  return "Something went wrong (" + ((err && (err.code || err.message)) || "unknown error") + "). Click Refresh, or reload the page.";
}

function el(id) {
  return document.getElementById(id);
}
