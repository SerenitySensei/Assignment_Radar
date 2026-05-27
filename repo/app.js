const fileInput = document.querySelector("#fileInput");
const sourceLabel = document.querySelector("#sourceLabel");
const searchInput = document.querySelector("#searchInput");
const statusMessage = document.querySelector("#statusMessage");
const template = document.querySelector("#assignmentTemplate");
const detailDialog = document.querySelector("#detailDialog");
const closeDialog = document.querySelector("#closeDialog");
const detailStatus = document.querySelector("#detailStatus");
const detailTitle = document.querySelector("#detailTitle");
const detailFields = document.querySelector("#detailFields");
const docInput = document.querySelector("#docInput");
const saveDetails = document.querySelector("#saveDetails");
const CACHE_KEY = "assignmentRadar.cachedLog.v2";
const API_BASE = window.location.protocol === "file:" ? "http://127.0.0.1:8765" : "";
let activeDetailAssignment = null;

const lists = {
  inbox: document.querySelector("#inboxList"),
  cv: document.querySelector("#cvList"),
  answered: document.querySelector("#answeredList"),
  inactive: document.querySelector("#inactiveList")
};

const STATUS_BY_CATEGORY = {
  inbox: "Inbox",
  cv: "Skriv CV",
  answered: "Svarat",
  inactive: "Inte aktuell"
};

const totals = {
  inbox: document.querySelector("#inboxCount"),
  cv: document.querySelector("#cvCount"),
  answered: document.querySelector("#answeredCount"),
  inactive: document.querySelector("#inactiveCount"),
  total: document.querySelector("#totalCount")
};

const visibleTotals = {
  inbox: document.querySelector("#inboxVisible"),
  cv: document.querySelector("#cvVisible"),
  answered: document.querySelector("#answeredVisible"),
  inactive: document.querySelector("#inactiveVisible")
};

let assignments = [];
let activeFilter = "all";
let apiAvailable = false;

initializeApp();

fileInput.addEventListener("change", async (event) => {
  const [file] = event.target.files;
  if (!file) return;

  try {
    setMessage("Läser loggen...");
    if (apiAvailable) {
      await importViaApi(file);
      await loadFromApi();
      setMessage(`${assignments.length} uppdrag importerade till databasen.`);
    } else {
      const rows = await readWorkbook(file);
      assignments = normalizeRows(rows);
      sourceLabel.textContent = `${file.name} - ${assignments.length} uppdrag`;
      setMessage(buildImportMessage(assignments, rows.length));
      saveCachedLog(file.name, rows.length);
    }
    render();
  } catch (error) {
    setMessage(`Kunde inte läsa filen: ${error.message}`, true);
  }
});

searchInput.addEventListener("input", render);

document.querySelectorAll(".segment").forEach((button) => {
  button.addEventListener("click", () => {
    activeFilter = button.dataset.filter;
    document.querySelectorAll(".segment").forEach((item) => {
      item.classList.toggle("active", item === button);
    });
    render();
  });
});

closeDialog.addEventListener("click", () => detailDialog.close());
docInput.addEventListener("change", handleDocumentImport);
saveDetails.addEventListener("click", saveAssignmentDetails);
setupDragAndDrop();

async function initializeApp() {
  try {
    await loadFromApi();
    apiAvailable = true;
    setMessage(`${assignments.length} uppdrag lästa från databasen.`);
  } catch {
    apiAvailable = false;
    loadCachedLog();
  }

  render();
}

async function loadFromApi() {
  const response = await fetch(`${API_BASE}/api/assignments`);
  if (!response.ok) throw new Error("API saknas");
  const payload = await response.json();
  assignments = payload.assignments || [];
  sourceLabel.textContent = assignments.length
    ? `SQLite-databas - ${assignments.length} uppdrag`
    : "SQLite-databas - ingen logg importerad";
}

async function importViaApi(file) {
  const formData = new FormData();
  formData.set("file", file);
  formData.set("sheet", "Leads");
  const response = await fetch(`${API_BASE}/api/import`, {
    method: "POST",
    body: formData
  });

  if (!response.ok) {
    const payload = await response.json().catch(() => ({}));
    throw new Error(payload.error || "Importen misslyckades.");
  }
}

function loadCachedLog() {
  try {
    const cached = JSON.parse(localStorage.getItem(CACHE_KEY) || "null");
    if (!cached?.assignments?.length) return;

    assignments = cached.assignments;
    sourceLabel.textContent = `${cached.sourceName} - ${assignments.length} uppdrag`;
    setMessage(`Visar senast inlästa logg från ${formatDateTime(cached.importedAt)}.`);
  } catch {
    localStorage.removeItem(CACHE_KEY);
  }
}

function saveCachedLog(sourceName, rowCount) {
  const payload = {
    sourceName,
    rowCount,
    importedAt: new Date().toISOString(),
    assignments
  };

  try {
    localStorage.setItem(CACHE_KEY, JSON.stringify(payload));
  } catch {
    setMessage("Loggen visas nu, men kunde inte sparas för automatisk omladdning.", true);
  }
}

async function readWorkbook(file) {
  await waitForXlsx();
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rawRows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: false
  });
  return rowsFromDetectedHeader(rawRows);
}

function waitForXlsx() {
  if (window.XLSX) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const started = Date.now();
    const timer = setInterval(() => {
      if (window.XLSX) {
        clearInterval(timer);
        resolve();
      }
      if (Date.now() - started > 5000) {
        clearInterval(timer);
        reject(new Error("Excel-läsaren kunde inte laddas."));
      }
    }, 80);
  });
}

function normalizeRows(rows) {
  return rows
    .map((row, index) => normalizeRow(row, index))
    .filter((item) => Object.values(item.raw).some((value) => clean(value)));
}

function rowsFromDetectedHeader(rawRows) {
  const headerIndex = findHeaderIndex(rawRows);
  const headers = rawRows[headerIndex].map((value, index) => clean(value) || `Kolumn ${index + 1}`);
  return rawRows.slice(headerIndex + 1)
    .map((row) => Object.fromEntries(headers.map((header, index) => [header, row[index] ?? ""])))
    .filter((row) => Object.values(row).some((value) => clean(value)));
}

function findHeaderIndex(rawRows) {
  const requiredHeaders = ["datum", "kund organisation", "uppdrag roll"];
  let bestIndex = 0;
  let bestScore = -1;

  rawRows.forEach((row, index) => {
    const normalized = new Set(row.map(normalizeHeader));
    const score = requiredHeaders.filter((header) => normalized.has(header)).length;
    if (score > bestScore) {
      bestScore = score;
      bestIndex = index;
    }
  });

  return bestIndex;
}

function normalizeRow(row, index) {
  const get = (...patterns) => findValue(row, patterns);
  const customer = findExactValue(row, "Kund/organisation", "kund organisation") || get("kund", "organisation", "bolag", "myndighet");
  const role = findExactValue(row, "Uppdrag/roll", "uppdrag roll") || get("uppdrag", "roll", "titel", "beskrivning");
  const status = get("status", "läge", "lage", "beslut");
  const nextStep = get("nästa", "nasta", "cv", "todo", "att göra", "att gora");
  const comment = get("kommentar", "anledning", "orsak", "notering", "anteckning");
  const source = get("annons", "url", "länk", "link");
  const date = get("datum", "date", "skapad");
  const tippedBy = get("tipsad", "källa", "kalla", "säljare", "saljare", "rekryterare");
  const category = classifyAssignment({ status, nextStep, comment });

  return {
    id: index + 1,
    category,
    customer: customer || "Okänd kund",
    role: role || firstUsefulValue(row) || `Uppdrag ${index + 1}`,
    status,
    nextStep,
    comment,
    source,
    date,
    tippedBy,
    raw: row
  };
}

function findValue(row, patterns) {
  const entries = Object.entries(row);

  for (const pattern of patterns) {
    const found = entries.find(([key]) => normalizeHeader(key) === normalizeHeader(pattern));
    if (found && clean(found[1])) return clean(found[1]);
  }

  for (const pattern of patterns) {
    const normalizedPattern = normalizeText(pattern);
    const found = entries.find(([key]) => normalizeText(key).includes(normalizedPattern));
    if (found && clean(found[1])) return clean(found[1]);
  }
  return "";
}

function findExactValue(row, ...headers) {
  const entries = Object.entries(row);
  for (const header of headers) {
    const found = entries.find(([key]) => normalizeHeader(key) === normalizeHeader(header));
    if (found && clean(found[1])) return clean(found[1]);
  }
  return "";
}

function normalizeHeader(value) {
  return normalizeText(value).replace(/[^a-z0-9]+/g, " ").trim();
}

function firstUsefulValue(row) {
  return clean(Object.values(row).find((value) => clean(value).length > 2));
}

function classifyAssignment(item) {
  const text = normalizeText([item.status, item.nextStep, item.comment].join(" "));

  if (containsAny(text, ["skriv cv", "skriva cv", "cv ska", "cv behov", "anpassa cv", "uppdatera cv"])) {
    return "cv";
  }

  if (containsAny(text, ["inte aktuell", "ej aktuell", "avbojt", "avböjt", "nej", "passar inte", "dublett", "stopp"])) {
    return "inactive";
  }

  if (containsAny(text, ["svarat", "skickat", "ja", "gått vidare", "gatt vidare", "avvaktar", "intresse"])) {
    return "answered";
  }

  if (containsAny(text, ["cv"])) return "cv";
  return "inbox";
}

function containsAny(text, needles) {
  return needles.some((needle) => text.includes(normalizeText(needle)));
}

function render() {
  const query = normalizeText(searchInput.value);
  const filtered = assignments.filter((item) => {
    const haystack = normalizeText([
      item.customer,
      item.role,
      item.status,
      item.nextStep,
      item.comment,
      item.tippedBy
    ].join(" "));
    const matchesQuery = !query || haystack.includes(query);
    const matchesFilter = activeFilter === "all" || item.category === activeFilter;
    return matchesQuery && matchesFilter;
  });

  for (const list of Object.values(lists)) list.replaceChildren();

  const counts = { inbox: 0, cv: 0, answered: 0, inactive: 0 };
  const visibleCounts = { inbox: 0, cv: 0, answered: 0, inactive: 0 };

  assignments.forEach((item) => {
    counts[item.category] += 1;
  });

  filtered.forEach((item) => {
    visibleCounts[item.category] += 1;
    lists[item.category].append(createCard(item));
  });

  for (const [category, list] of Object.entries(lists)) {
    if (!list.children.length) {
      list.append(createEmptyState(category));
    }
  }

  totals.inbox.textContent = counts.inbox;
  totals.cv.textContent = counts.cv;
  totals.answered.textContent = counts.answered;
  totals.inactive.textContent = counts.inactive;
  totals.total.textContent = assignments.length;

  visibleTotals.inbox.textContent = visibleCounts.inbox;
  visibleTotals.cv.textContent = visibleCounts.cv;
  visibleTotals.answered.textContent = visibleCounts.answered;
  visibleTotals.inactive.textContent = visibleCounts.inactive;
}

function createCard(item) {
  const fragment = template.content.cloneNode(true);
  const card = fragment.querySelector(".assignment-card");
  card.classList.add(item.category);
  card.draggable = true;
  card.dataset.assignmentId = item.id;
  card.dataset.category = item.category;
  card.querySelector(".pill").textContent = labelFor(item.category, item.status);
  card.querySelector("time").textContent = item.date;
  card.querySelector("h3").textContent = item.role;
  card.querySelector(".customer").textContent = item.customer;
  card.querySelector(".reason").textContent = reasonFor(item);
  const folderButton = card.querySelector(".folder-link");
  if (item.folderPath) {
    folderButton.hidden = false;
    folderButton.title = item.folderPath;
    folderButton.addEventListener("click", (event) => {
      event.stopPropagation();
      openFolder(item);
    });
  }
  card.addEventListener("dragstart", (event) => handleDragStart(event, item));
  card.addEventListener("dragend", handleDragEnd);
  card.addEventListener("click", () => showDetails(item));
  return fragment;
}

async function openFolder(item) {
  try {
    if (!apiAvailable) {
      setMessage("Starta servern via http://127.0.0.1:8765 för att öppna mappar.", true);
      return;
    }

    const response = await fetch(`${API_BASE}/api/assignments/${item.id}/open-folder`, {
      method: "POST"
    });
    const payload = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(payload.error || "Kunde inte öppna mappen.");
    setMessage(`Öppnade mappen för "${item.role}".`);
  } catch (error) {
    setMessage(error.message, true);
  }
}

function setupDragAndDrop() {
  for (const [category, list] of Object.entries(lists)) {
    list.dataset.category = category;
    list.addEventListener("dragover", handleDragOver);
    list.addEventListener("dragleave", handleDragLeave);
    list.addEventListener("drop", handleDrop);
  }
}

function handleDragStart(event, item) {
  event.dataTransfer.effectAllowed = "move";
  event.dataTransfer.setData("text/plain", String(item.id));
  event.dataTransfer.setData("application/x-assignment-category", item.category);
  event.currentTarget.classList.add("dragging");
}

function handleDragEnd(event) {
  event.currentTarget.classList.remove("dragging");
  document.querySelectorAll(".cards.drop-target").forEach((list) => {
    list.classList.remove("drop-target");
  });
}

function handleDragOver(event) {
  event.preventDefault();
  event.dataTransfer.dropEffect = "move";
  event.currentTarget.classList.add("drop-target");
}

function handleDragLeave(event) {
  if (!event.currentTarget.contains(event.relatedTarget)) {
    event.currentTarget.classList.remove("drop-target");
  }
}

async function handleDrop(event) {
  event.preventDefault();
  const targetList = event.currentTarget;
  targetList.classList.remove("drop-target");

  const assignmentId = Number(event.dataTransfer.getData("text/plain"));
  const targetCategory = targetList.dataset.category;
  const assignment = assignments.find((item) => item.id === assignmentId);
  if (!assignment || !targetCategory || assignment.category === targetCategory) return;

  await moveAssignment(assignment, targetCategory);
}

async function moveAssignment(assignment, targetCategory) {
  const previousCategory = assignment.category;
  const previousStatus = assignment.status;
  const newStatus = STATUS_BY_CATEGORY[targetCategory];

  assignment.category = targetCategory;
  assignment.status = newStatus;
  render();

  try {
    if (!apiAvailable) {
      saveCachedLog("Lokal cache", assignments.length);
      setMessage(`Flyttade "${assignment.role}" till ${newStatus}.`);
      return;
    }

    const response = await fetch(`${API_BASE}/api/assignments/${assignment.id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ status: newStatus, note: "Flyttad i kanbanvyn" })
    });

    if (!response.ok) {
      const payload = await response.json().catch(() => ({}));
      throw new Error(payload.error || "Status kunde inte sparas.");
    }

    setMessage(`Flyttade "${assignment.role}" till ${newStatus}.`);
  } catch (error) {
    assignment.category = previousCategory;
    assignment.status = previousStatus;
    render();
    setMessage(`Kunde inte flytta kortet: ${error.message}`, true);
  }
}

function createEmptyState(category) {
  const empty = document.createElement("div");
  empty.className = "empty-state";
  empty.textContent = {
    inbox: "Inga uppdrag i inboxen.",
    cv: "Inga CV-uppdrag i urvalet.",
    answered: "Inga besvarade uppdrag i urvalet.",
    inactive: "Inga inaktuella uppdrag i urvalet."
  }[category];
  return empty;
}

function showDetails(item) {
  activeDetailAssignment = item;
  detailStatus.textContent = labelFor(item.category, item.status);
  detailTitle.textContent = item.role;
  detailFields.replaceChildren();

  const fields = [
    { key: "customer", label: "Kund", value: item.customer },
    { key: "role", label: "Roll", value: item.role },
    { key: "date", label: "Datum", value: item.date },
    { key: "tippedBy", label: "Tipsad av", value: item.tippedBy },
    { key: "status", label: "Status", value: item.status },
    { key: "nextStep", label: "Nästa steg", value: item.nextStep },
    { key: "comment", label: "Kommentar", value: item.comment, multiline: true },
    { key: "source", label: "Annons", value: item.source },
    { key: "folderPath", label: "Mapp", value: item.folderPath }
  ];

  for (const field of fields) {
    if (!clean(field.value)) continue;
    appendField(field.label, field.value, field.key, Boolean(field.multiline));
  }

  for (const [key, value] of Object.entries(item.raw)) {
    if (!clean(value) || fields.some((field) => normalizeText(field.label) === normalizeText(key))) continue;
    appendField(key, value, undefined, true, false);
  }

  detailDialog.showModal();
}

function appendField(label, value, name, multiline = false, editable = true) {
  const dt = document.createElement("dt");
  const dd = document.createElement("dd");
  dt.textContent = label;

  if (!editable) {
    dd.textContent = value;
  } else if (multiline) {
    const textarea = document.createElement("textarea");
    textarea.name = name;
    textarea.value = value;
    dd.append(textarea);
  } else {
    const input = document.createElement("input");
    input.type = "text";
    input.name = name;
    input.value = value;
    dd.append(input);
  }

  detailFields.append(dt, dd);
}

function saveAssignmentDetails() {
  if (!activeDetailAssignment) return;

  const values = Array.from(detailFields.querySelectorAll("input[name],textarea[name]")).reduce((acc, field) => {
    acc[field.name] = field.value.trim();
    return acc;
  }, {});

  activeDetailAssignment.customer = values.customer || activeDetailAssignment.customer;
  activeDetailAssignment.role = values.role || activeDetailAssignment.role;
  activeDetailAssignment.date = values.date || activeDetailAssignment.date;
  activeDetailAssignment.tippedBy = values.tippedBy || activeDetailAssignment.tippedBy;
  activeDetailAssignment.status = values.status || activeDetailAssignment.status;
  activeDetailAssignment.nextStep = values.nextStep || activeDetailAssignment.nextStep;
  activeDetailAssignment.comment = values.comment || activeDetailAssignment.comment;
  activeDetailAssignment.source = values.source || activeDetailAssignment.source;
  activeDetailAssignment.folderPath = values.folderPath || activeDetailAssignment.folderPath;
  activeDetailAssignment.category = classifyAssignment(activeDetailAssignment);

  render();
  saveCachedLog("Lokal cache", assignments.length);
  setMessage(`Uppdraget "${activeDetailAssignment.role}" sparades.`);
  detailDialog.close();
  activeDetailAssignment = null;
}

function handleDocumentImport(event) {
  const [file] = event.target.files;
  if (!file) return;
  event.target.value = "";
  const supported = [".txt", ".md"];
  const extension = file.name.slice(file.name.lastIndexOf(".")).toLowerCase();
  if (!supported.includes(extension)) {
    setMessage("Endast .txt och .md dokument stöds för automatisk ifyllning.", true);
    return;
  }

  const reader = new FileReader();
  reader.onload = () => {
    const text = String(reader.result || "");
    const parsed = parseAssignmentDocumentText(text, file.name);
    if (!parsed.role && !parsed.customer && !parsed.source) {
      setMessage("Dokumentet kunde inte tolkas som ett uppdrag.", true);
      return;
    }

    const newItem = createParsedAssignment(parsed, file.name);
    assignments.unshift(newItem);
    render();
    saveCachedLog("Lokal cache", assignments.length);
    setMessage(`Uppdraget "${newItem.role}" skapades från dokumentet.`);
  };
  reader.onerror = () => setMessage("Kunde inte läsa dokumentet.", true);
  reader.readAsText(file, "utf-8");
}

function parseAssignmentDocumentText(text, filename) {
  const lines = text.replace(/\r/g, "").split("\n").map((line) => line.trim()).filter(Boolean);

  const customer = extractDocumentField(text, ["Kund/organisation", "Kund", "Organisation", "Företag"]);
  const role = extractDocumentField(text, ["Uppdrag/roll", "Uppdrag", "Roll", "Titel", "Position"])
    || lines.find((line) => line && !line.includes(":") && !line.toLowerCase().startsWith("annons")) || "";
  const status = extractDocumentField(text, ["Status", "Läge", "Beslut"]);
  const nextStep = extractDocumentField(text, ["Nästa steg", "Nästa", "Todo", "Att göra", "Att gora", "Åtgärd"]);
  const comment = extractDocumentField(text, ["Kommentar", "Anledning", "Orsak", "Notering", "Anteckning", "Beskrivning"]);
  const source = extractDocumentField(text, ["Annons", "Annonslänk", "Länk", "URL", "Webb"]) || findFirstUrl(text);
  const date = extractDocumentField(text, ["Datum", "Date", "Skapad"]);
  const tippedBy = extractDocumentField(text, ["Tipsad av", "Källa", "Rekryterare", "Säljare", "Saljare"]);

  return { customer, role, status, nextStep, comment, source, date, tippedBy, filename };
}

function extractDocumentField(text, labels) {
  const lines = text.replace(/\r/g, "").split("\n");

  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed) continue;
    const match = trimmed.match(/^([^:\-]+)[:\-]\s*(.+)$/);
    if (!match) continue;

    const key = normalizeHeader(match[1]);
    const value = match[2].trim();
    if (!value) continue;

    for (const label of labels) {
      const normalizedLabel = normalizeHeader(label);
      if (key === normalizedLabel || key.includes(normalizedLabel) || normalizedLabel.includes(key)) {
        return value;
      }
    }
  }

  return "";
}

function findFirstUrl(text) {
  const match = text.match(/https?:\/\/[^\s]+/i);
  return match ? match[0] : "";
}

function createParsedAssignment(parsed, filename) {
  const lastId = assignments.reduce((max, item) => Math.max(max, item.id || 0), 0);
  const id = lastId + 1;
  const assignment = {
    id,
    customer: parsed.customer || "Okänd kund",
    role: parsed.role || `Uppdrag ${id}`,
    status: parsed.status || "",
    nextStep: parsed.nextStep || "",
    comment: parsed.comment || "",
    source: parsed.source || filename,
    date: parsed.date || new Date().toLocaleDateString("sv-SE"),
    tippedBy: parsed.tippedBy || "",
    folderPath: "",
    category: classifyAssignment(parsed),
    raw: {
      ...parsed,
      sourceDocument: filename
    }
  };

  return assignment;
}

function isUrl(value) {
  try {
    const url = new URL(clean(value));
    return url.protocol === "http:" || url.protocol === "https:";
  } catch {
    return false;
  }
}

function labelFor(category, status) {
  if (clean(status)) return status;
  return {
    inbox: STATUS_BY_CATEGORY.inbox,
    answered: STATUS_BY_CATEGORY.answered,
    cv: STATUS_BY_CATEGORY.cv,
    inactive: STATUS_BY_CATEGORY.inactive
  }[category];
}

function reasonFor(item) {
  if (item.category === "inactive") return item.comment || item.status || "Anledning saknas i loggen.";
  if (item.category === "cv") return item.nextStep || item.comment || "CV-arbete markerat.";
  if (item.category === "inbox") return item.nextStep || item.comment || "Behöver sorteras.";
  return item.nextStep || item.comment || "Svar finns registrerat.";
}

function buildImportMessage(items, rowCount) {
  if (!items.length) return `Filen hade ${rowCount} rader men inga uppdrag kunde tolkas.`;
  return `${items.length} uppdrag inlästa. Status tolkas från kolumner som Status, Nästa steg och Kommentar.`;
}

function setMessage(message, isError = false) {
  statusMessage.textContent = message;
  statusMessage.style.color = isError ? "#9d3f47" : "";
}

function formatDateTime(value) {
  if (!value) return "tidigare session";
  return new Intl.DateTimeFormat("sv-SE", {
    dateStyle: "short",
    timeStyle: "short"
  }).format(new Date(value));
}

function clean(value) {
  return String(value ?? "").trim();
}

function normalizeText(value) {
  return clean(value)
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");
}
