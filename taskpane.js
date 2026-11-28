/*
  Section Word Counter: final version
  -----------------------------------
  How it works:
    - Each section is a Word "content control": a marker Word saves inside the .docx.
      Its title holds the section name; its tag ("wcs" or "wcs|t=500") marks it as one
      of ours and holds the word target.
    - The panel reads the text inside every marker and counts the words.
    - The two counting options are stored in the document's add-in settings.

  Privacy: all counting happens here, inside your browser. This file contains no
  code that sends anything over the internet (no fetch, no XMLHttpRequest, no forms).
*/
"use strict";

const TAG = "wcs";
const KEY_HEADINGS = "wcs.excludeHeadings";
const KEY_CITATIONS = "wcs.excludeCitations";

const POLL_FAST_MS = 3000;   // check every 3 s if Word's change events aren't available
const POLL_SLOW_MS = 15000;  // gentle safety check when events are available
const DEBOUNCE_MS = 400;     // wait for a short pause in typing before recounting
const MAX_TARGET = 100000;

const state = {
  eventsSupported: false,
  watchedIds: new Set(),     // markers we're already listening to
  pollHandle: null,
  debounceHandle: null,
  refreshing: false,
  refreshQueued: false,
  lastRenderKey: "",
  latest: null,              // most recent counts read from Word
  editingId: null,           // the section whose edit box is open, if any
  confirmRemoveId: null,     // the section waiting for a second "remove" click
  options: { excludeHeadings: false, excludeCitations: false },
};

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

  ["addBtn", "refreshBtn", "optHeadings", "optCitations"].forEach((id) => { el(id).disabled = false; });

  el("addBtn").addEventListener("click", addSection);
  el("refreshBtn").addEventListener("click", () => refresh());
  ["nameInput", "targetInput"].forEach((id) =>
    el(id).addEventListener("keydown", (e) => { if (e.key === "Enter") addSection(); })
  );

  loadOptions();
  el("optHeadings").addEventListener("change", (e) => saveOption(KEY_HEADINGS, "excludeHeadings", e.target.checked));
  el("optCitations").addEventListener("change", (e) => saveOption(KEY_CITATIONS, "excludeCitations", e.target.checked));

  // WordApi 1.5 includes "this marker's contents changed" events.
  state.eventsSupported = Office.context.requirements.isSetSupported("WordApi", "1.5");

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
// Counting options (saved in the document)
// ---------------------------------------------------------------------------

function loadOptions() {
  const settings = Office.context.document.settings;
  state.options.excludeHeadings = settings.get(KEY_HEADINGS) === true;
  state.options.excludeCitations = settings.get(KEY_CITATIONS) === true;
  el("optHeadings").checked = state.options.excludeHeadings;
  el("optCitations").checked = state.options.excludeCitations;
}

function saveOption(key, field, value) {
  state.options[field] = value;
  const settings = Office.context.document.settings;
  settings.set(key, value);
  settings.saveAsync((result) => {
    if (result.status === Office.AsyncResultStatus.Failed) {
      setStatus("Couldn’t save that option in this document. Check Word is in Editing mode.", true);
    }
  });
  state.lastRenderKey = "";
  refresh();
}

// ---------------------------------------------------------------------------
// Adding, editing and removing sections
// ---------------------------------------------------------------------------

async function addSection() {
  const nameInput = el("nameInput");
  const targetInput = el("targetInput");
  const name = nameInput.value.trim();

  try {
    if (!name) {
      nameInput.focus();
      throw new UserError("Type a name for the section first.");
    }
    const target = readTarget(targetInput);

    el("addBtn").disabled = true;
    await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text,isEmpty");
      await context.sync();

      if (range.isEmpty || !range.text.trim()) {
        throw new UserError("Select some text in your essay first, then click Add section.");
      }

      // If the selection runs to the last paragraph of the document, add an empty
      // paragraph after it first. Otherwise there'd be nowhere to click outside the
      // new section, and anything typed at the end would land inside it.
      const selectionLast = range.paragraphs.getLast();
      const documentLast = context.document.body.paragraphs.getLast();
      const relation = selectionLast.getRange("Whole").compareLocationWith(documentLast.getRange("Whole"));
      await context.sync();
      if (relation.value === "Equal") {
        documentLast.insertParagraph("", "After");
      }

      const marker = range.insertContentControl();
      marker.title = name;               // the name shown on the marker's tab in Word
      marker.tag = makeTag(target);      // identifies our markers and stores the target
      marker.appearance = "BoundingBox"; // faint outline only when your cursor is inside; never printed
      marker.color = "#7F9A92";          // colour of that outline only; your text formatting is untouched
      await context.sync();
    });

    nameInput.value = "";
    targetInput.value = "";
    showMessage(`Marked “${name}”.`, "success");
    await refresh();
  } catch (err) {
    showMessage(friendlyError(err), "error");
  } finally {
    el("addBtn").disabled = false;
  }
}

async function saveSection(id, nameInput, targetInput, messageEl) {
  try {
    const name = nameInput.value.trim();
    if (!name) throw new UserError("The section needs a name.");
    const target = readTarget(targetInput);

    await withSection(id, (marker) => {
      marker.title = name;
      marker.tag = makeTag(target);
    });

    closeEditor();
    showMessage(`Saved “${name}”.`, "success");
    await refresh();
  } catch (err) {
    messageEl.textContent = friendlyError(err);
  }
}

async function removeSection(id, messageEl) {
  try {
    // delete(true) keeps the content: only the marker goes, never your text.
    await withSection(id, (marker) => marker.delete(true));
    state.watchedIds.delete(id);
    closeEditor();
    showMessage("Marking removed. Your text is unchanged.", "success");
    await refresh();
  } catch (err) {
    messageEl.textContent = friendlyError(err);
  }
}

async function addLineAfter(id, messageEl) {
  try {
    // "After" places the new paragraph outside the section, then the cursor goes there.
    await withSection(id, (marker) => {
      const paragraph = marker.insertParagraph("", "After");
      paragraph.select("Start");
    });
    closeEditor();
    showMessage("Added a blank line after the section. Your cursor is on it, ready to type.", "success");
    await refresh();
  } catch (err) {
    messageEl.textContent = err instanceof UserError
      ? err.message
      : "Word couldn’t add a line after this section (" + ((err && (err.code || err.message)) || "unknown error") + ").";
  }
}

async function goToSection(id) {
  try {
    // Puts the cursor at the start of the section and scrolls there.
    // (It doesn't select the whole section, so typing can't overwrite it by accident.)
    await withSection(id, (marker) => marker.select("Start"));
  } catch (err) {
    setStatus(friendlyError(err), true);
    refresh();
  }
}

// Find one of our markers by its id, run a change on it, and save.
async function withSection(id, change) {
  await Word.run(async (context) => {
    const marker = context.document.contentControls.getByIdOrNullObject(id);
    marker.load("id");
    await context.sync();
    if (marker.isNullObject) {
      throw new UserError("That section no longer exists in the document. The list has been refreshed.");
    }
    change(marker);
    await context.sync();
  });
}

function readTarget(input) {
  const raw = input.value.trim();
  if (!raw) return null;
  const n = Number(raw);
  if (!Number.isInteger(n) || n < 1 || n > MAX_TARGET) {
    throw new UserError("Enter the target as a whole number of words (for example 500), or leave it empty.");
  }
  return n;
}

function makeTag(target) {
  return target ? `${TAG}|t=${target}` : TAG;
}

function targetFromTag(tag) {
  const match = /\|t=(\d+)/.exec(tag || "");
  return match ? Number(match[1]) : null;
}

function isOurs(tag) {
  return typeof tag === "string" && (tag === TAG || tag.startsWith(TAG + "|"));
}

// ---------------------------------------------------------------------------
// Reading the document and counting
// ---------------------------------------------------------------------------

async function refresh() {
  // If a count is already running, run one more straight after it finishes.
  if (state.refreshing) { state.refreshQueued = true; return; }
  state.refreshing = true;

  try {
    const data = await readDocument();
    render(data);
    setStatus("");
    el("lastUpdated").textContent = "Last counted at " + new Date().toLocaleTimeString();

    if (state.eventsSupported && data.sections.some((s) => !state.watchedIds.has(s.id))) {
      watchNewMarkers();
    }
  } catch (err) {
    setStatus("Couldn’t read the document. " + friendlyError(err), true);
  } finally {
    state.refreshing = false;
    if (state.refreshQueued) { state.refreshQueued = false; scheduleRefresh(); }
  }
}

async function readDocument() {
  const { excludeHeadings, excludeCitations } = state.options;
  const clean = (text) => (excludeCitations ? stripCitations(text) : text);

  return Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    const all = context.document.contentControls; // in document order
    all.load("items/id,items/tag,items/title,items/text");
    await context.sync();

    // Ask Word which marker (if any) each marker sits inside, so we can show nesting.
    const parents = all.items.map((marker) => {
      const parent = marker.parentContentControlOrNullObject;
      parent.load("id");
      return parent;
    });

    const ours = all.items.filter((m) => isOurs(m.tag));

    // If headings are excluded, look up the paragraph styles inside each section.
    let paragraphSets = null;
    if (excludeHeadings && ours.length) {
      paragraphSets = ours.map((m) => {
        const paragraphs = m.paragraphs;
        paragraphs.load("items/styleBuiltIn,items/style");
        return paragraphs;
      });
    }
    await context.sync();

    // Get just the part of each heading paragraph that lies inside its section.
    let headingRanges = ours.map(() => []);
    if (paragraphSets) {
      headingRanges = ours.map((m, i) => {
        const sectionRange = m.getRange("Whole");
        return paragraphSets[i].items.filter(isHeading).map((p) => {
          const part = p.getRange("Whole").intersectWithOrNullObject(sectionRange);
          part.load("text");
          return part;
        });
      });
      if (headingRanges.some((list) => list.length)) await context.sync();
    }

    const parentOf = new Map();
    all.items.forEach((m, i) => parentOf.set(m.id, parents[i].isNullObject ? null : parents[i].id));
    const ourIds = new Set(ours.map((m) => m.id));

    const sections = ours.map((m, i) => {
      let words = countWords(clean(m.text));
      for (const part of headingRanges[i]) {
        if (!part.isNullObject) words -= countWords(clean(part.text));
      }

      // Walk up through any containing markers to find nesting depth.
      let depth = 0;
      let insideId = null;
      let step = parentOf.get(m.id);
      for (let guard = 0; step != null && guard < 50; guard++) {
        if (ourIds.has(step)) {
          depth++;
          if (insideId === null) insideId = step;
        }
        step = parentOf.get(step);
      }

      return {
        id: m.id,
        name: m.title || "Untitled section",
        words: Math.max(0, words),
        target: targetFromTag(m.tag),
        depth,
        insideId,
      };
    });

    // Combined total: outermost sections only, so nested words aren't counted twice.
    const combined = sections.filter((s) => s.insideId === null).reduce((sum, s) => sum + s.words, 0);

    return {
      documentWords: countWords(body.text), // Word's method, no exclusions
      combined,
      hasNested: sections.some((s) => s.depth > 0),
      sections,
    };
  });
}

function isHeading(paragraph) {
  const builtIn = paragraph.styleBuiltIn || "";
  return /^Heading[1-9]$/.test(builtIn) || builtIn === "Title" ||
         /^(heading [1-9]|title)$/i.test(paragraph.style || "");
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
  return cleaned.split(/\s+/).filter((w) => w.length > 0).length;
}

/*
  In-text citations: anything in round brackets that contains a year (1600–2099,
  optionally with a letter, e.g. 2021a), "n.d." or "in press".
    (Rogers, 1957)                      -> removed
    (Corey & Corey, 2021, p. 45)        -> removed
    Rogers (1957) argued                -> "Rogers argued"
    (see Table 1)                       -> kept (no year)
  Punctuation straight after a citation stays attached to the word before it,
  so "theory (Rogers, 1957)." counts as one word, "theory.".
*/
const CITATION = /\s*\((?=[^()]*(?:\b(?:1[6-9]|20)\d\d[a-z]?\b|\bn\.\s?d\.|\bin press\b))[^()]*\)/gi;

function stripCitations(text) {
  return text.replace(CITATION, (match, offset, whole) => {
    const next = whole.charAt(offset + match.length);
    return /[\p{L}\p{N}]/u.test(next) ? " " : "";
  });
}

// ---------------------------------------------------------------------------
// Live updates
// ---------------------------------------------------------------------------

function scheduleRefresh() {
  clearTimeout(state.debounceHandle);
  state.debounceHandle = setTimeout(refresh, DEBOUNCE_MS);
}

function startPolling() {
  clearInterval(state.pollHandle);
  const interval = state.eventsSupported ? POLL_SLOW_MS : POLL_FAST_MS;
  state.pollHandle = setInterval(() => {
    if (document.visibilityState !== "hidden") refresh();
  }, interval);
  el("liveMode").textContent = state.eventsSupported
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
        if (isOurs(m.tag) && !state.watchedIds.has(m.id)) {
          m.onDataChanged.add(onWordChange);
          m.onDeleted.add(onWordChange);
          added.push(m.id);
        }
      }
      if (added.length) {
        await context.sync();
        added.forEach((id) => state.watchedIds.add(id));
      }
    });
  } catch (err) {
    // Events didn't work in this browser/Word version: fall back to frequent checks.
    state.eventsSupported = false;
    state.watchedIds.clear();
    startPolling();
  }
}

async function onWordChange() {
  scheduleRefresh();
}

// ---------------------------------------------------------------------------
// Display
// ---------------------------------------------------------------------------

function render(data, force = false) {
  state.latest = data;
  renderTotals(data);

  // While an edit box is open, leave the list alone so your typing isn't interrupted.
  if (state.editingId !== null && !force) return;

  const key = JSON.stringify(data.sections) + JSON.stringify(state.options);
  if (!force && key === state.lastRenderKey) return;
  state.lastRenderKey = key;

  const list = el("sectionList");
  list.replaceChildren();

  if (data.sections.length === 0) {
    const empty = make("li", "empty", "No sections yet. Select text in your essay, then use Mark a section below.");
    list.append(empty);
    return;
  }

  for (const s of data.sections) list.append(buildSectionItem(s));
}

function renderTotals(data) {
  el("docTotal").textContent = wordsLabel(data.documentWords);
  el("sectionTotal").textContent = data.sections.length ? wordsLabel(data.combined) : "–";

  const notes = [];
  if (data.hasNested) notes.push("Words in nested sections are counted once in the marked total.");
  if (state.options.excludeHeadings || state.options.excludeCitations) {
    notes.push("The whole-document figure counts everything, as Word does.");
  }
  el("totalsNote").textContent = notes.join(" ");
}

function buildSectionItem(s) {
  const status = statusOf(s);
  const item = make("li", "section-item" + (s.depth ? " nested" : ""));
  item.style.setProperty("--depth", String(s.depth));
  item.dataset.status = status;

  // Name, count and progress bar: one button that jumps to the section.
  const jump = make("button", "section-jump");
  jump.type = "button";
  jump.title = "Go to this section in the document";
  jump.setAttribute("aria-label", `${s.name}, ${wordsLabel(s.words)}. ${describeTarget(s)}. Go to section.`);

  const top = make("span", "section-top");
  top.append(make("span", "section-name", s.name), make("span", "section-count", s.words.toLocaleString()));
  jump.append(top);

  if (s.target) {
    const bar = make("span", "progress");
    bar.setAttribute("aria-hidden", "true");
    const fill = make("span", "progress-fill");
    fill.style.width = Math.min(100, (s.words / s.target) * 100) + "%";
    bar.append(fill);
    jump.append(bar);
  }
  jump.addEventListener("click", () => goToSection(s.id));
  item.append(jump);

  const meta = make("div", "section-meta");
  meta.append(make("span", "meta-text", describeTarget(s)));
  const editBtn = make("button", "link-btn", state.editingId === s.id ? "Close" : "Edit");
  editBtn.type = "button";
  editBtn.setAttribute("aria-label", `${state.editingId === s.id ? "Close editing for" : "Edit"} ${s.name}`);
  editBtn.addEventListener("click", () => (state.editingId === s.id ? closeEditor() : openEditor(s.id)));
  meta.append(editBtn);
  item.append(meta);

  if (state.editingId === s.id) item.append(buildEditor(s));
  return item;
}

function buildEditor(s) {
  const box = make("div", "editor");

  const nameId = `edit-name-${s.id}`;
  const targetId = `edit-target-${s.id}`;

  const row = make("div", "field-row");
  const nameField = make("div", "field field-grow");
  const nameLabel = make("label", "", "Name");
  nameLabel.htmlFor = nameId;
  const nameInput = document.createElement("input");
  Object.assign(nameInput, { id: nameId, type: "text", value: s.name, maxLength: 60, autocomplete: "off", spellcheck: false });
  nameField.append(nameLabel, nameInput);

  const targetField = make("div", "field field-target");
  const targetLabel = make("label", "", "Target");
  targetLabel.htmlFor = targetId;
  const targetInput = document.createElement("input");
  Object.assign(targetInput, { id: targetId, type: "number", min: 1, step: 1, value: s.target || "", placeholder: "None" });
  targetInput.inputMode = "numeric";
  targetField.append(targetLabel, targetInput);
  row.append(nameField, targetField);

  const message = make("p", "message error");
  message.setAttribute("aria-live", "polite");

  const actions = make("div", "editor-actions");
  const saveBtn = make("button", "primary", "Save");
  saveBtn.type = "button";
  saveBtn.addEventListener("click", () => saveSection(s.id, nameInput, targetInput, message));
  const cancelBtn = make("button", "quiet", "Cancel");
  cancelBtn.type = "button";
  cancelBtn.addEventListener("click", closeEditor);
  actions.append(saveBtn, cancelBtn);

  const removeRow = make("div", "remove-row");
  const confirming = state.confirmRemoveId === s.id;
  const removeBtn = make("button", "link-btn danger",
    confirming ? "Click again to remove the marking (your text stays)" : "Remove marking");
  removeBtn.type = "button";
  removeBtn.addEventListener("click", () => {
    if (state.confirmRemoveId === s.id) {
      removeSection(s.id, message);
    } else {
      state.confirmRemoveId = s.id;
      removeBtn.textContent = "Click again to remove the marking (your text stays)";
    }
  });
  removeRow.append(removeBtn);

  const afterRow = make("div", "remove-row");
  const afterBtn = make("button", "link-btn", "Add a blank line after this section");
  afterBtn.type = "button";
  afterBtn.addEventListener("click", () => addLineAfter(s.id, message));
  afterRow.append(afterBtn);

  [nameInput, targetInput].forEach((input) =>
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") saveSection(s.id, nameInput, targetInput, message);
      if (e.key === "Escape") closeEditor();
    })
  );

  box.append(row, actions, afterRow, removeRow, message);
  setTimeout(() => nameInput.focus(), 0);
  return box;
}

function openEditor(id) {
  state.editingId = id;
  state.confirmRemoveId = null;
  if (state.latest) render(state.latest, true);
}

function closeEditor() {
  state.editingId = null;
  state.confirmRemoveId = null;
  state.lastRenderKey = "";
  if (state.latest) render(state.latest, true);
}

function statusOf(s) {
  if (!s.target) return "none";
  if (s.words > s.target) return "over";
  if (s.words >= s.target * 0.9) return "near";
  return "under";
}

function describeTarget(s) {
  if (!s.target) return "No target";
  const target = s.target.toLocaleString();
  const diff = s.target - s.words;
  if (diff > 0) return `${diff.toLocaleString()} left of ${target}`;
  if (diff === 0) return `Exactly ${target}`;
  return `${(-diff).toLocaleString()} over ${target}`;
}

function wordsLabel(n) {
  return `${n.toLocaleString()} ${n === 1 ? "word" : "words"}`;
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
  if (code === "ItemNotFound") {
    return "That section no longer exists in the document. The list has been refreshed.";
  }
  if (code === "InvalidArgument" || code === "InvalidRequest" || code === "NotAllowed") {
    return "Word couldn’t mark that selection. A section has to sit completely inside, or completely outside, any other section. Try selecting a little more or less text.";
  }
  return "Something went wrong (" + ((err && (err.code || err.message)) || "unknown error") + "). Click Refresh, or reload the page.";
}

function make(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function el(id) {
  return document.getElementById(id);
}
