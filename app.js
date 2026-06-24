const config = window.SIL_ARCHIVE_CONFIG;

const state = {
  allItems: [],
  folderStack: [],
  currentFolderLabel: config.sharePoint.folderPath || "Archive",
  currentFolderId: "",
  activePdfId: ""
};

const els = {
  accountLabel: document.querySelector("#accountLabel"),
  signInButton: document.querySelector("#signInButton"),
  signOutButton: document.querySelector("#signOutButton"),
  refreshButton: document.querySelector("#refreshButton"),
  backButton: document.querySelector("#backButton"),
  searchInput: document.querySelector("#searchInput"),
  statusPanel: document.querySelector("#statusPanel"),
  siteSummary: document.querySelector("#siteSummary"),
  librarySummary: document.querySelector("#librarySummary"),
  folderSummary: document.querySelector("#folderSummary"),
  pdfList: document.querySelector("#pdfList"),
  emptyState: document.querySelector("#emptyState"),
  readerTitle: document.querySelector("#readerTitle"),
  pdfViewer: document.querySelector("#pdfViewer"),
  viewerEmpty: document.querySelector("#viewerEmpty"),
  openInSharePointLink: document.querySelector("#openInSharePointLink"),
  expandReaderButton: document.querySelector("#expandReaderButton")
};

initialize();

function initialize() {
  renderConfigSummary();
  bindEvents();
  setGuestUi();
  loadArchive();
}

function bindEvents() {
  els.refreshButton.addEventListener("click", loadArchive);
  els.backButton.addEventListener("click", goBackFolder);
  els.searchInput.addEventListener("input", renderItemList);
  els.expandReaderButton.addEventListener("click", toggleExpandedReader);
}

function setGuestUi() {
  els.accountLabel.textContent = "Guest access";
  els.signInButton.hidden = true;
  els.signOutButton.hidden = true;
  els.refreshButton.disabled = false;
  updateBackButton();
}

function renderConfigSummary() {
  els.siteSummary.textContent = `${config.sharePoint.hostname}${config.sharePoint.sitePath}`;
  els.librarySummary.textContent = config.sharePoint.libraryName || "Documents";
  els.folderSummary.textContent = config.sharePoint.folderPath || "Root";
}

async function loadArchive() {
  try {
    els.refreshButton.disabled = true;
    state.folderStack = [];
    state.currentFolderId = "";
    setStatus("Loading archive folder...");

    const folder = await apiGet(`/api/folder`);
    setFolderItems(folder.items, folder.label || config.sharePoint.folderPath || "Archive", "");
  } catch (error) {
    showError("The folder could not be loaded.", error);
  } finally {
    els.refreshButton.disabled = false;
  }
}

async function openFolder(item) {
  try {
    state.folderStack.push({
      id: state.currentFolderId,
      label: state.currentFolderLabel,
      items: state.allItems
    });
    updateBackButton();
    setStatus(`Loading ${item.name}...`);

    const folder = await apiGet(`/api/folder?folderId=${encodeURIComponent(item.id)}`);
    setFolderItems(folder.items, item.name, item.id);
  } catch (error) {
    state.folderStack.pop();
    updateBackButton();
    showError(`The folder ${item.name} could not be loaded.`, error);
  }
}

function goBackFolder() {
  const previous = state.folderStack.pop();

  if (!previous) {
    return;
  }

  setFolderItems(previous.items, previous.label, previous.id);
}

function setFolderItems(items, label, folderId) {
  state.currentFolderLabel = label;
  state.currentFolderId = folderId;
  state.allItems = sortArchiveItems(items);
  els.searchInput.value = "";
  renderItemList();
  updateBackButton();

  const folderCount = state.allItems.filter((item) => item.type === "folder").length;
  const pdfCount = state.allItems.filter((item) => item.type === "pdf").length;
  const itemLabel = state.allItems.length === 1 ? "item" : "items";
  setStatus(`${label}: ${folderCount} folder${folderCount === 1 ? "" : "s"}, ${pdfCount} PDF${pdfCount === 1 ? "" : "s"}, ${state.allItems.length} ${itemLabel}.`);
}

function updateBackButton() {
  els.backButton.disabled = state.folderStack.length === 0;
}

function renderItemList() {
  const query = els.searchInput.value.trim().toLowerCase();
  const items = state.allItems.filter((item) => item.name.toLowerCase().includes(query));

  els.pdfList.innerHTML = "";
  els.emptyState.hidden = items.length > 0;
  els.emptyState.textContent = state.allItems.length ? "No items match that search." : "No folders or PDFs in this folder.";

  const fragment = document.createDocumentFragment();

  for (const item of items) {
    const li = document.createElement("li");
    const button = document.createElement("button");
    const title = document.createElement("span");
    const meta = document.createElement("span");

    button.className = item.type === "folder" ? "pdf-item folder-item" : "pdf-item";
    button.type = "button";
    title.className = "pdf-title";
    meta.className = "pdf-meta";
    title.textContent = item.type === "folder" ? `Folder: ${item.name}` : item.name;
    meta.textContent = item.type === "folder"
      ? `${item.childCount ?? 0} item${item.childCount === 1 ? "" : "s"} - ${formatDate(item.lastModifiedDateTime)}`
      : `${formatDate(item.lastModifiedDateTime)} - ${formatBytes(item.size)}`;

    button.append(title, meta);
    button.addEventListener("click", () => item.type === "folder" ? openFolder(item) : openPdf(item));
    li.append(button);
    fragment.append(li);
  }

  els.pdfList.append(fragment);
}

function toggleExpandedReader() {
  setReaderExpanded(!document.body.classList.contains("reader-expanded"));
}

function setReaderExpanded(expanded) {
  document.body.classList.toggle("reader-expanded", expanded);
  els.expandReaderButton.textContent = expanded ? "Close reader" : "Expand reader";
}

function openPdf(item) {
  state.activePdfId = item.id;
  const pdfUrl = `${apiBaseUrl()}/api/pdf?id=${encodeURIComponent(item.id)}`;
  els.pdfViewer.src = pdfUrl;
  els.viewerEmpty.hidden = true;
  els.readerTitle.textContent = item.name;
  els.openInSharePointLink.href = item.webUrl || pdfUrl;
  els.openInSharePointLink.hidden = false;
  setReaderExpanded(true);
  setStatus(`Viewing ${item.name}.`);
}

async function apiGet(path) {
  const response = await fetch(`${apiBaseUrl()}${path}`, {
    headers: {
      Accept: "application/json"
    }
  });

  if (!response.ok) {
    const detail = await response.text();
    throw new Error(`${response.status} ${response.statusText}${detail ? `: ${detail}` : ""}`);
  }

  return response.json();
}

function apiBaseUrl() {
  return (config.api?.baseUrl || "").replace(/\/+$/, "");
}

function sortArchiveItems(items) {
  return [...items].sort((a, b) => {
    if (a.type === "folder" && b.type !== "folder") {
      return -1;
    }
    if (a.type !== "folder" && b.type === "folder") {
      return 1;
    }
    if (a.type === "folder" && b.type === "folder") {
      return a.name.localeCompare(b.name, undefined, { numeric: true });
    }

    const dateCompare = new Date(b.lastModifiedDateTime) - new Date(a.lastModifiedDateTime);
    return dateCompare || a.name.localeCompare(b.name, undefined, { numeric: true });
  });
}

function setStatus(message, tone = "info") {
  els.statusPanel.textContent = message;
  els.statusPanel.dataset.tone = tone;
}

function showError(message, error) {
  console.error(error);
  setStatus(`${message} ${error.message || error}`, "error");
}

function formatDate(value) {
  if (!value) {
    return "Unknown date";
  }

  return new Intl.DateTimeFormat(undefined, {
    year: "numeric",
    month: "short",
    day: "numeric"
  }).format(new Date(value));
}

function formatBytes(value) {
  if (!Number.isFinite(value)) {
    return "Unknown size";
  }

  const units = ["B", "KB", "MB", "GB"];
  let size = value;
  let unit = 0;

  while (size >= 1024 && unit < units.length - 1) {
    size /= 1024;
    unit += 1;
  }

  return `${size.toFixed(unit === 0 ? 0 : 1)} ${units[unit]}`;
}