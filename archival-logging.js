const LOGGER_BUILD = "1.34";
const MAX_BATCH_FILES = 200;

/*
  Google Sheets connection for The Lovely Runner.

  Before using this page, add a Google OAuth web client ID and API key below.
  These are browser-safe identifiers. Never put a Google client secret here.
*/
const GOOGLE_CLIENT_ID = "154634144934-9hg9o4ra7uriu5hrivaaj73mduj7udf4.apps.googleusercontent.com";
const GOOGLE_API_KEY = "AIzaSyCh8ia27PwiWJkPCypoUyvj5TD8YJVjJSc";
const SHEETS_DISCOVERY_DOC = "https://sheets.googleapis.com/$discovery/rest?version=v4";
const SHEETS_SCOPE = "https://www.googleapis.com/auth/spreadsheets";

const $ = (id) => document.getElementById(id);
const state = {
  spreadsheetId: "",
  spreadsheetTitle: "",
  tabs: [],
  tokenClient: null,
  gapiReady: false,
  gisReady: false,
  accessToken: null,
  clipFiles: [],
  clipRows: [],
  sourceDirectoryHandle: null,
  undoSnapshot: null,
  renameRecords: [],
  manualVendors: [],
  manualOverrides: {},
  arcBaseNumber: 1,
  previewTimer: null,
  previewRequestId: 0,
  trackerOptions: { hires: [], archivalClass: [], episode: [] },
};

function setStatus(message, kind = "") {
  $("loggerStatus").textContent = message;
  $("connectionDot").className = ("connection-dot " + kind).trim();
}

function setWriteStatus(message, kind = "") {
  $("writeStatus").textContent = message;
  $("writeStatus").className = ("logger-status " + kind).trim();
}

function parseSheetUrl(value) {
  const url = String(value || "").trim();
  const match = url.match(/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (!match) throw new Error("Please enter a valid Google Sheets URL.");
  return match[1];
}

function ensureCredentials() {
  if (GOOGLE_CLIENT_ID.includes("PASTE_") || GOOGLE_API_KEY.includes("PASTE_")) {
    throw new Error("Google credentials have not been added to archival-logging.js yet.");
  }
}

function initializeGoogle() {
  if (state.tokenClient || state.gapiReady) return;
  if (!window.gapi || !window.google?.accounts?.oauth2) {
    setTimeout(initializeGoogle, 250);
    return;
  }

  gapi.load("client", async () => {
    try {
      await gapi.client.init({
        apiKey: GOOGLE_API_KEY,
        discoveryDocs: [SHEETS_DISCOVERY_DOC],
      });
      state.gapiReady = true;
      maybeEnableConnection();
    } catch (error) {
      setStatus("Google API setup error: " + getErrorMessage(error), "error");
    }
  });

  state.tokenClient = google.accounts.oauth2.initTokenClient({
    client_id: GOOGLE_CLIENT_ID,
    scope: SHEETS_SCOPE,
    callback: "",
  });
  state.gisReady = true;
  maybeEnableConnection();
}

function maybeEnableConnection() {
  $("connectButton").disabled = !(state.gapiReady && state.gisReady);
}

async function loadManualVendors() {
  if (!state.spreadsheetId) return;
  const [vendorResponse, hiresResponse] = await Promise.all([
    gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: state.spreadsheetId,
      range: quoteSheetName("VENDOR INFO AND RATES") + "!A2:A",
    }),
    gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: state.spreadsheetId,
      range: quoteSheetName("TAPE LOG") + "!K2:K",
    }),
  ]);
  const uniqueValues = (values) => [...new Set((values || []).flat()
    .map((value) => String(value || "").trim()).filter(Boolean))]
    .sort((a, b) => a.localeCompare(b));
  state.manualVendors = uniqueValues(vendorResponse.result.values);
  $("manualVendorOptions").innerHTML = state.manualVendors
    .map((vendor) => '<option value="' + escapeAttribute(vendor) + '"></option>').join("");
  $("manualVendor").disabled = false;
  const hires = uniqueValues(hiresResponse.result.values);
  state.trackerOptions.hires = hires;
  $("manualHires").innerHTML = '<option value="">Choose a HIRES value</option>' +
    hires.map((value) => '<option value="' + escapeAttribute(value) + '">' + escapeHtml(value) + '</option>').join("");
  $("manualHires").disabled = false;

  const archivalClasses = ["C", "E", "FU", "PD", "AIGEN"];
  state.trackerOptions.archivalClass = archivalClasses;
  $("manualClass").innerHTML = '<option value="">Choose an archival class</option>' +
    archivalClasses.map((value) => '<option value="' + escapeAttribute(value) + '">' + value + '</option>').join("");
  $("manualClass").disabled = false;

  await loadManualEpisodeOptions();
  $("applyManualVendorButton").disabled = false;
}

async function loadManualEpisodeOptions() {
  const tapeLog = state.tabs.find((tab) => tab.title === "TAPE LOG");
  if (!tapeLog) {
    setManualEpisodeControl(false, []);
    return;
  }
  const lastRow = Math.max(2, Number(tapeLog.gridProperties?.rowCount) || 1000);
  let response;
  try {
    response = await gapi.client.sheets.spreadsheets.get({
      spreadsheetId: state.spreadsheetId,
      ranges: [quoteSheetName("TAPE LOG") + "!H2:H" + lastRow],
      includeGridData: true,
      fields: "sheets(properties(title),data(rowData(values(dataValidation))))",
    });
  } catch (error) {
    console.warn("Could not read Episode/Segment validation; using manual text:", getErrorMessage(error));
    setManualEpisodeControl(false, []);
    return;
  }
  const sheet = (response.result.sheets || []).find((item) => item.properties?.title === "TAPE LOG");
  const rules = (sheet?.data || []).flatMap((grid) => grid.rowData || [])
    .map((row) => row.values?.[0]?.dataValidation).filter(Boolean);
  const options = [];
  const rangeReferences = new Set();
  rules.forEach((rule) => {
    const condition = rule.condition || {};
    if (condition.type === "ONE_OF_LIST") {
      (condition.values || []).forEach((item) => {
        if (item.userEnteredValue) options.push(item.userEnteredValue);
      });
    } else if (condition.type === "ONE_OF_RANGE") {
      const range = String(condition.values?.[0]?.userEnteredValue || "").replace(/^=/, "").trim();
      if (range) rangeReferences.add(range);
    }
  });
  for (const range of rangeReferences) {
    try {
      const valuesResponse = await gapi.client.sheets.spreadsheets.values.get({
        spreadsheetId: state.spreadsheetId,
        range,
      });
      (valuesResponse.result.values || []).flat().forEach((value) => {
        if (value !== undefined && value !== null && String(value).trim()) options.push(String(value));
      });
    } catch (error) {
      console.warn("Could not read the Episode/Segment dropdown source:", getErrorMessage(error));
    }
  }
  const uniqueOptions = [...new Set(options.map((value) => String(value).trim()).filter(Boolean))];
  state.trackerOptions.episode = uniqueOptions;
  setManualEpisodeControl(uniqueOptions.length > 0, uniqueOptions);
}

function setManualEpisodeControl(hasDropdown, options) {
  const current = $("manualEpisode");
  if (!current) return;
  const previousValue = current.value;
  const replacement = document.createElement(hasDropdown ? "select" : "input");
  replacement.id = "manualEpisode";
  if (hasDropdown) {
    replacement.innerHTML = '<option value="">Choose an Episode/Segment</option>' +
      options.map((value) => '<option value="' + escapeAttribute(value) + '">' + escapeHtml(value) + '</option>').join("");
  } else {
    replacement.type = "text";
    replacement.placeholder = "Optional episode or segment";
  }
  if (options.includes(previousValue)) replacement.value = previousValue;
  current.replaceWith(replacement);
}

function requestGoogleAccess() {
  if (!state.tokenClient) {
    setStatus("Google sign-in is still loading. Please try again in a moment.", "working");
    return;
  }

  state.tokenClient.callback = async (response) => {
    if (response.error) {
      setStatus("Google authorization failed: " + response.error, "error");
      return;
    }
    state.accessToken = response.access_token;
    gapi.client.setToken({ access_token: state.accessToken });
    $("signOutButton").disabled = false;
    await loadTracker();
  };

  state.tokenClient.requestAccessToken({
    prompt: gapi.client.getToken() ? "" : "consent",
  });
}

async function loadTracker() {
  try {
    state.spreadsheetId = parseSheetUrl($("sheetUrl").value);
    setStatus("Reading tracker information…", "working");

    const response = await gapi.client.sheets.spreadsheets.get({
      spreadsheetId: state.spreadsheetId,
      includeGridData: false,
      fields: "properties(title),sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)))",
    });

    state.spreadsheetTitle = response.result.properties.title;
    state.tabs = response.result.sheets.map((sheet) => sheet.properties);
    await Promise.all([loadArcNumberBase(), loadManualVendors()]);
    $("trackerSummary").textContent = state.spreadsheetTitle + " is connected with read/write authorization.";
    const trackerDetails = $("trackerDetails");
    if (trackerDetails) {
      trackerDetails.innerHTML =
        '<div><span>Spreadsheet</span><strong>' + escapeHtml(state.spreadsheetTitle) + '</strong></div>' +
        '<div><span>Tabs found</span><strong>' + state.tabs.length + '</strong></div>';
    }

    $("trackerCard").classList.remove("hidden");
    $("clipLogCard").classList.remove("hidden");
    if (state.clipFiles.length) updateClipPreview();
    setStatus("Connected", "connected");
  } catch (error) {
    setStatus("Could not read this sheet: " + getErrorMessage(error), "error");
    $("trackerCard").classList.add("hidden");
    $("clipLogCard").classList.add("hidden");
  }
}

// Find the ARC ID represented by the first data row. Standard trackers begin
// with ARC0001 at row 2; sequels can begin at a later ARC while still using the
// same compact tracker rows and the same filename formula.
async function loadArcNumberBase() {
  state.arcBaseNumber = 1;
  const tapeLog = state.tabs.find((tab) => tab.title === "TAPE LOG");
  // The first existing ARC entry establishes the tracker offset. Read a small
  // leading window instead of the entire 40,000-row column during startup.
  const lastRow = Math.min(250, Math.max(2, Number(tapeLog?.gridProperties?.rowCount) || 250));
  try {
    const response = await gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: state.spreadsheetId,
      range: quoteSheetName("TAPE LOG") + "!A2:A" + lastRow,
      valueRenderOption: "FORMATTED_VALUE",
    });
    const values = response.result.values || [];
    for (let index = 0; index < values.length; index++) {
      const match = String(values[index]?.[0] || "").match(/ARC(\d+)_/i);
      if (!match) continue;
      const arcAtRow = Number(match[1]);
      const sheetRow = index + 2;
      const inferredBase = arcAtRow - (sheetRow - 2);
      if (Number.isSafeInteger(inferredBase) && inferredBase >= 1) {
        state.arcBaseNumber = inferredBase;
        return;
      }
    }
  } catch (error) {
    console.warn("Could not infer the tracker ARC starting number; using standard ARC0001 mapping:", getErrorMessage(error));
  }
}

function classifyClip(fileName) {
  const extension = String(fileName).split(".").pop().toLowerCase();
  const videoExtensions = ["mov", "mp4", "mxf", "m4v", "avi", "mts", "m2ts", "wmv", "webm"];
  const imageExtensions = ["jpg", "jpeg", "png", "tif", "tiff", "webp", "heic", "gif", "bmp"];
  if (videoExtensions.includes(extension)) return "F";
  if (imageExtensions.includes(extension)) return "S";
  return "";
}

async function collectSourceFiles(directoryHandle) {
  const files = [];
  async function walk(handle) {
    for await (const entry of handle.values()) {
      if (entry.kind === "file") {
        files.push({ name: entry.name, handle: entry, parentHandle: handle });
      } else if (entry.kind === "directory") {
        await walk(entry);
      }
    }
  }
  await walk(directoryHandle);
  files.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" }));
  return files;
}

async function useSelectedFolderFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) {
    $("sourceFolderName").textContent = "No files were selected.";
    return;
  }
  state.sourceDirectoryHandle = null;
  state.clipFiles = files.map((file) => ({
    name: file.name,
    file,
    relativePath: file.webkitRelativePath || file.name,
    handle: null,
    parentHandle: null,
  })).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" }));
  const folderName = (files[0].webkitRelativePath || "").split("/")[0] || "Selected files";
  $("sourceFolderName").textContent = folderName + " selected · " + files.length + " file" + (files.length === 1 ? "" : "s") + " found.";
  await updateClipPreview();
}

function sourceFileName(fileName) {
  const stem = String(fileName).replace(/\.[^.]+$/, "");
  if (/^gettyimages-/i.test(stem)) {
    let id = stem.replace(/^gettyimages-/i, "");
    // Remove only unambiguous delivery suffixes. This preserves legitimate
    // hyphenated IDs such as 670-70, 717-40, and 717-43.
    id = id.replace(/-(?:\d+x\d+|\d+_adpp)$/i, "");
    return id;
  }
  const alamyVideoMatch = stem.match(/^(?!shutterstock(?:_|$))([A-Z0-9]{5,12})_\d+$/i);
  if (alamyVideoMatch) return alamyVideoMatch[1];
  const shutterstockMatch = stem.match(/^shutterstock(?:_editorial)?_(\d+[a-z]*)(?:-.+)?$/i);
  if (shutterstockMatch) return shutterstockMatch[1];
  const pond5Match = stem.match(/^(\d{6,})-.+$/);
  if (pond5Match) return pond5Match[1];
  const pond5FormatMatch = stem.match(/^(\d{6,})_[A-Za-z0-9]+(?:[-_][A-Za-z0-9]+)*$/);
  if (pond5FormatMatch) return pond5FormatMatch[1];
  return stem;
}

function descriptionFromFileName(fileName) {
  const stem = String(fileName).replace(/\.[^.]+$/, "");
  const pond5Match = stem.match(/^\d{6,}-(.+)$/);
  const shutterstockMatch = stem.match(/^shutterstock(?:_editorial)?_\d+[a-z]*-(.+)$/i);
  const description = pond5Match?.[1] || shutterstockMatch?.[1] || "";
  if (!description) return "";
  const words = description.replace(/[-_]+/g, " ").trim();
  return words ? words.charAt(0).toUpperCase() + words.slice(1) : "";
}

function parseArcStart(value) {
  const raw = String(value ?? "").trim();
  if (!/^\d+$/.test(raw)) return null;
  const numericValue = Number(raw);
  return Number.isSafeInteger(numericValue) && numericValue >= 0 ? numericValue : null;
}

function arcNumberForIndex(startValue, index) {
  const start = parseArcStart(startValue);
  return start === null ? "" : formatArcNumber(start + index);
}

function trackerRowForArc(arcNumber) {
  return Number(arcNumber) - state.arcBaseNumber + 2;
}

function trackerRowsForArcRange(start, end) {
  return Array.from({ length: end - start + 1 }, (_, index) => {
    const arc = start + index;
    return { arc, row: trackerRowForArc(arc) };
  });
}

function getClipRows() {
  const startValue = $("arcStart").value.trim();
  const start = parseArcStart(startValue);
  if (start === null) return [];
  return state.clipFiles.filter((file) => classifyClip(file.name)).map((file, index) => {
    const type = classifyClip(file.name);
    const arc = start + index;
    return {
      file,
      arc,
      row: trackerRowForArc(arc),
      sourceName: sourceFileName(file.name),
      type,
    };
  });
}

// Rebuild batch targets from the current ARC start and full selected file list.
// Do not use the async preview cache here: it can lag behind a changed ARC start
// or a newly selected folder while the preview metadata is still loading.
function getCurrentBatchRows() {
  return getClipRows();
}

async function prepareClipRows({ readEmbeddedMetadata = true } = {}) {
  const baseRows = await Promise.all(getClipRows().map(async (row) => ({
    ...row,
    alamyMetadata: readEmbeddedMetadata ? await readAlamyMetadata(row.file) : null,
  })));
  const linkedRows = await readSourceLinks(baseRows);
  const folderFiles = baseRows.map((row) => ({
    file: row.file,
    id: sourceFileName(row.file.name),
    metadata: row.alamyMetadata,
  }));
  // Pass 1: every valid asset ID from Column O is reserved first.
  const linkedIds = linkedRows
    .map((row) => assetIdFromSourceLink(row.sourceLink))
    .filter(Boolean);
  const linkedIdSet = new Set(linkedIds);
  const assignedFiles = new Set();

  // Match linked rows to their physical source files, without allowing those
  // files or IDs to flow into an unlinked row later.
  const rowsWithLinks = linkedRows.map((row) => {
    const linkedId = assetIdFromSourceLink(row.sourceLink);
    const matchingFile = linkedId
      ? folderFiles.find((entry) => !assignedFiles.has(entry.file) && (
        entry.id === linkedId || alamyLinkMatchesFile(row.sourceLink, linkedId, entry)
      ))
      : null;
    if (matchingFile) assignedFiles.add(matchingFile.file);
    return { row, linkedId, matchingFile };
  });

  // Pass 2: only IDs not accounted for by links may fill empty-link rows.
  const remainingFiles = folderFiles.filter((entry) =>
    !assignedFiles.has(entry.file) && !linkedIdSet.has(entry.id)
  );
  let remainingIndex = 0;
  return rowsWithLinks.map(({ row, linkedId, matchingFile }) => {
    if (linkedId) {
      return {
        ...row,
        file: matchingFile?.file || row.file,
        sourceName: matchingFile && /alamy/i.test(row.sourceLink) ? matchingFile.id : linkedId,
        alamyMetadata: matchingFile?.metadata || row.alamyMetadata,
      };
    }
    const remaining = remainingFiles[remainingIndex++];
    if (remaining) assignedFiles.add(remaining.file);
    return {
      ...row,
      file: remaining?.file || row.file,
      sourceName: remaining?.id || "",
      alamyMetadata: remaining?.metadata || row.alamyMetadata,
    };
  });
}

function isLikelyAlamyFile(fileName) {
  const stem = String(fileName).replace(/\.[^.]+$/, "");
  if (/^(?:gettyimages|shutterstock)(?:[-_]|$)/i.test(stem)) return false;
  return /^[A-Z0-9]{5,12}(?:_\d+)?$/i.test(stem);
}

async function readAlamyMetadata(fileEntry) {
  try {
    const file = fileEntry.file || await fileEntry.handle.getFile();
    const bytes = new Uint8Array(await file.arrayBuffer());
    const printableRuns = [];
    let run = "";
    for (const byte of bytes) {
      if (byte >= 32 && byte <= 126) run += String.fromCharCode(byte);
      else {
        if (run.length >= 4) printableRuns.push(run);
        run = "";
      }
    }
    if (run.length >= 4) printableRuns.push(run);
    const text = printableRuns.join("\n");
    const urlMatch = text.match(/https?:\/\/www\.alamy\.com\/([A-Z0-9]{5,12})/i);
    const assetId = urlMatch?.[1] || "";
    const titleMatch = assetId && text.match(new RegExp(assetId + "\\s+([A-Z][^\\r\\n]{12,240})", "i"));
    const description = titleMatch?.[1]?.replace(/\s+/g, " ").trim() || "";
    return { assetId, description, isAlamy: Boolean(assetId) };
  } catch (error) {
    return { assetId: "", description: "", isAlamy: false };
  }
}

function normalizeMatchText(value) {
  return String(value || "").toLowerCase().replace(/[-_]+/g, " ").replace(/\s+/g, " ").trim();
}

function alamyLinkMatchesFile(sourceLink, linkedId, entry) {
  if (!/alamy/i.test(sourceLink)) return false;
  if (new RegExp("(?:_|-)" + String(linkedId).replace(/\D/g, "") + "(?:\\.|$)", "i").test(entry.file.name)) return true;
  const linkedDescription = descriptionFromSourceLink(sourceLink);
  return Boolean(entry.metadata?.description && linkedDescription &&
    normalizeMatchText(entry.metadata.description) === normalizeMatchText(linkedDescription));
}

async function readSourceLinks(rows) {
  if (!state.spreadsheetId || !rows.length) return rows.map((row) => ({ ...row, sourceLink: "" }));
  const valueRanges = [];
  for (let offset = 0; offset < rows.length; offset += 100) {
    const rowChunk = rows.slice(offset, offset + 100);
    const response = await gapi.client.sheets.spreadsheets.values.batchGet({
      spreadsheetId: state.spreadsheetId,
      ranges: rowChunk.map((item) => quoteSheetName("TAPE LOG") + "!O" + item.row),
      valueRenderOption: "FORMULA",
    });
    valueRanges.push(...(response.result.valueRanges || []));
  }
  return rows.map((row, index) => ({
    ...row,
    sourceLink: valueRanges[index]?.values?.[0]?.[0] || "",
  }));
}

function vendorFromSource(sourceLink, fileName, alamyMetadata) {
  const link = String(sourceLink || "");
  const name = String(fileName || "");
  if (/gettyimages|Getty Images/i.test(link) || /gettyimages/i.test(name)) return "Getty Images";
  if (/pond5\.com|Pond5/i.test(link) || /^\d{6,}-(?:.+)\.[A-Za-z0-9]+$/i.test(name) || /^\d{6,}_[A-Za-z0-9]+(?:[-_][A-Za-z0-9]+)*\.[A-Za-z0-9]+$/i.test(name)) return "Pond5";
  if (/shutterstock/i.test(link) || /shutterstock/i.test(name)) return "Shutterstock";
  if (alamyMetadata?.isAlamy || isLikelyAlamyFile(name)) return "Alamy";
  return "";
}

function archivalClassFromSource(sourceLink, fileName, alamyMetadata) {
  if (/alamy/i.test(sourceLink) || alamyMetadata?.isAlamy || isLikelyAlamyFile(fileName)) return "E";
  const isShutterstock = /shutterstock/i.test(sourceLink) || /shutterstock/i.test(fileName);
  if (!isShutterstock) return "";
  return /editorial/i.test(sourceLink) || /editorial/i.test(fileName) ? "E" : "C";
}

function sourceUrl(sourceLink) {
  const raw = String(sourceLink || "");
  // Capture the URL cleanly from plain text, Markdown links, or a
  // HYPERLINK-style cell value without including brackets or punctuation.
  const match = raw.match(/https?:\/\/[^\s\]\)"']+/i);
  if (!match) return "";
  const candidate = match[0].replace(/[\\]+$/, "");
  try {
    const wrapper = new URL(candidate);
    const wrappedUrl = wrapper.searchParams.get("url");
    if (wrappedUrl) return wrappedUrl;
  } catch (error) {
    // Keep ordinary links unchanged.
  }
  return candidate;
}

function assetIdFromSourceLink(sourceLink) {
  const rawUrl = sourceUrl(sourceLink);
  if (!rawUrl) return "";
  try {
    const url = new URL(rawUrl);
    const parts = url.pathname.split("/").filter(Boolean);
    const itemIndex = parts.findIndex((part) => part.toLowerCase() === "item");
    if (itemIndex >= 0 && parts[itemIndex + 1]) {
      const pond5Match = parts[itemIndex + 1].match(/^(\d+)-/);
      if (pond5Match) return pond5Match[1];
    }
    if (/alamy/i.test(url.hostname + url.pathname)) {
      const alamyMatch = url.pathname.match(/(?:image|video)?(\d+)\.html\/?$/i);
      if (alamyMatch) return alamyMatch[1];
    }
    if (/shutterstock/i.test(url.hostname + url.pathname)) {
      const videoMatch = url.pathname.match(/\/clip-(\d+)(?:-|$)/i);
      if (videoMatch) return videoMatch[1];
      const imageMatch = url.pathname.match(/(?:--|-)(\d+[a-z]+)\/?$/i);
      if (imageMatch) return imageMatch[1];
    }
    const lastPart = parts[parts.length - 1] || "";
    return /^(?:\d+-?)+$/.test(lastPart) ? lastPart : "";
  } catch (error) {
    return "";
  }
}

function descriptionFromSourceLink(sourceLink) {
  if (!sourceLink) return "";
  try {
    const url = new URL(sourceUrl(sourceLink));
    const parts = url.pathname.split("/").filter(Boolean);
    const itemIndex = parts.findIndex((part) => part.toLowerCase() === "item");
    if (itemIndex >= 0 && parts[itemIndex + 1]) {
      const pond5Match = parts[itemIndex + 1].match(/^\d+-(.+)$/);
      if (pond5Match) {
        const words = decodeURIComponent(pond5Match[1]).replace(/[-_]+/g, " ").trim();
        return words ? words.charAt(0).toUpperCase() + words.slice(1) : "";
      }
    }
    if (/alamy/i.test(url.hostname + url.pathname)) {
      const alamyMatch = url.pathname.match(/\/([^/]+)-(?:image|video)?\d+\.html\/?$/i);
      if (alamyMatch) {
        const words = decodeURIComponent(alamyMatch[1]).replace(/[-_]+/g, " ").replace(/\s+/g, " ").trim();
        return words ? words.charAt(0).toUpperCase() + words.slice(1) : "";
      }
    }
    if (/shutterstock/i.test(url.hostname + url.pathname)) {
      const videoMatch = url.pathname.match(/\/clip-\d+-(.+)\/?$/i);
      const imageMatch = url.pathname.match(/\/([^/]+)--\d+[a-z]+\/?$/i) ||
        url.pathname.match(/\/([^/]+)-\d+[a-z]+\/?$/i);
      const match = videoMatch || imageMatch;
      if (match) {
        const words = decodeURIComponent(match[1]).replace(/[-_]+/g, " ").replace(/\s+/g, " ").trim();
        return words ? words.charAt(0).toUpperCase() + words.slice(1) : "";
      }
    }
    // Getty uses /detail/video/<description>/<asset-id> URLs.
    // Keep support for the alternate detail-video form as well.
    const match = url.pathname.match(/\/detail(?:\/[^/]+|-video)\/([^/]+)\/[^/]+\/?$/i);
    if (!match) return "";
    const words = decodeURIComponent(match[1]).replace(/[-_]+/g, " ").trim();
    return words ? words.charAt(0).toUpperCase() + words.slice(1) : "";
  } catch (error) {
    return "";
  }
}

function scheduleClipPreview() {
  if (state.previewTimer) clearTimeout(state.previewTimer);
  state.previewRequestId++;
  $("logClipButton").disabled = true;
  state.previewTimer = setTimeout(() => updateClipPreview(), 220);
}

async function updateClipPreview() {
  const requestId = ++state.previewRequestId;
  const startValue = $("arcStart").value.trim();
  const start = parseArcStart(startValue);
  const preview = $("clipPreview");
  const files = state.clipFiles;
  updateAssetRangeFields(files.filter((file) => classifyClip(file.name)).length, startValue);

  if (!files.length) {
    $("clipSelectionStatus").textContent = "Choose a source folder containing one or more clips.";
    preview.classList.add("hidden");
    $("logClipButton").disabled = true;
    return;
  }
  const folderWarning = $("sourceFolderWarning");
  if (files.length > MAX_BATCH_FILES) {
    if (folderWarning) {
      folderWarning.textContent = "This source folder contains " + files.length + " files. The recommended maximum is " + MAX_BATCH_FILES + " files per batch. Please choose a smaller folder before logging.";
      folderWarning.classList.remove("hidden");
    }
    $("clipSelectionStatus").textContent = "Batch paused: reduce the source folder to " + MAX_BATCH_FILES + " files or fewer.";
    preview.innerHTML = "";
    preview.classList.add("hidden");
    $("logClipButton").disabled = true;
    return;
  }
  if (folderWarning) folderWarning.classList.add("hidden");
  if (start === null) {
    $("clipSelectionStatus").textContent = "Enter the ARC number to start at.";
    const arcReadback = $("arcStartReadback");
    if (arcReadback) arcReadback.textContent = "Enter a starting ARC number to calculate the first row.";
    preview.classList.add("hidden");
    $("logClipButton").disabled = true;
    return;
  }

  $("clipSelectionStatus").textContent = "Preparing tracker preview…";
  $("logClipButton").disabled = true;

  const arcReadback = $("arcStartReadback");
  if (arcReadback) {
    const firstRow = trackerRowForArc(start);
    arcReadback.textContent = "First asset: ARC" + formatArcNumber(start) + " · tracker row " + firstRow + " (asset slot " + (firstRow - 1) + ").";
  }

  const allRows = files.map((file, index) => ({
    file,
    arc: start + index,
    row: trackerRowForArc(start + index),
    sourceName: sourceFileName(file.name),
    type: classifyClip(file.name),
  }));
  const unsupported = allRows.filter((item) => !item.type).length;
  const rows = allRows.filter((item) => item.type);
  updateAssetRangeFields(rows.length, startValue);
  state.clipFiles = rows.map((item) => item.file);
  const adjustedRows = await prepareClipRows({ readEmbeddedMetadata: false });
  if (requestId !== state.previewRequestId) return;
  state.clipRows = adjustedRows;

  $("clipSelectionStatus").textContent =
    adjustedRows.length + " file" + (adjustedRows.length === 1 ? "" : "s") + " ready. " +
    (unsupported ? unsupported + " unsupported file" + (unsupported === 1 ? " was" : "s were") + " ignored." : "");
  preview.innerHTML =
    '<table class="clip-preview-table"><thead><tr>' +
    '<th>Row</th><th>ARC Number</th><th>Source File Name (D)</th><th>Vendor/Source (F)</th>' +
    '<th>Episode/Segment (H)</th><th>File Description (I)</th><th>Description (J)</th><th>HIRES (K)</th><th>Archival Class (L)</th><th>Still/Footage (M)</th></tr></thead><tbody>' +
    adjustedRows.map((item, index) => {
    const vendor = vendorFromSource(item.sourceLink, item.file.name, item.alamyMetadata);
    const description = descriptionFromSourceLink(item.sourceLink) || item.alamyMetadata?.description || descriptionFromFileName(item.file.name);
    const archivalClass = archivalClassFromSource(item.sourceLink, item.file.name, item.alamyMetadata);
    const overrides = state.manualOverrides[item.row] || {};
    const arcNumber = arcNumberForIndex(startValue, index);
    return "<tr><td>" + item.row + "</td><td>ARC" + arcNumber + "</td><td><strong>" + escapeHtml(item.sourceName) +
      "</strong><span class=\"original-file\">" + escapeHtml(item.file.name) + "</span></td><td>" + escapeHtml((overrides.F ?? vendor) || "Unable to classify") +
      "</td><td>" + escapeHtml(overrides.H ?? "—") + "</td><td>" + escapeHtml(overrides.I ?? "—") + "</td><td>" + escapeHtml(description || "—") +
      "</td><td>" + escapeHtml(overrides.K ?? "—") + "</td><td>" + escapeHtml((overrides.L ?? archivalClass) || "—") + "</td><td>" + escapeHtml(item.type) + "</td></tr>";
  }).join("") + '</tbody></table>';
  preview.classList.toggle("hidden", !adjustedRows.length);
  $("logClipButton").disabled = !adjustedRows.length;
}

function updateAssetRangeFields(count, startValue) {
  const countField = $("assetCount");
  const finishField = $("arcFinish");
  if (countField) countField.value = count || 0;
  if (finishField) {
    const start = parseArcStart(startValue);
    finishField.value = start !== null && count > 0 ? formatArcNumber(start + count - 1) : "";
  }
}

function formatArcNumber(value) {
  const numericValue = Number(value);
  if (!Number.isInteger(numericValue) || numericValue < 0) return String(value || "");
  return numericValue < 1000 ? String(numericValue).padStart(4, "0") : String(numericValue);
}

async function applyManualVendor() {
  const vendor = $("manualVendor").value.trim();
  if (!vendor) {
    $("manualVendorStatus").textContent = "Choose a Vendor/Source first.";
    return;
  }
  const mode = document.querySelector('input[name="manualApplyMode"]:checked')?.value || "batch";
  let rows;
  if (mode === "batch") {
    rows = getCurrentBatchRows();
  } else {
    const start = Number($("manualStart").value);
    const end = Number($("manualEnd").value);
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start) {
      $("manualVendorStatus").textContent = "Enter a valid Manual ARC Start and Manual ARC End.";
      return;
    }
    rows = trackerRowsForArcRange(start, end);
  }
  if (!rows.length) {
    $("manualVendorStatus").textContent = "Choose a Source Folder or enter an ARC range first.";
    return;
  }
  try {
    $("applyManualVendorButton").disabled = true;
    const data = rows.map((row) => ({
      range: quoteSheetName("TAPE LOG") + "!F" + row.row,
      values: [[vendor]],
    }));
    await batchUpdateSheetValues(data);
    rows.forEach((row) => { state.manualOverrides[row.row] = { ...(state.manualOverrides[row.row] || {}), F: vendor }; });
    if (mode === "batch") await updateClipPreview();
    $("manualVendorStatus").textContent = "Applied " + vendor + " to " + rows.length + " row" + (rows.length === 1 ? "" : "s") + ".";
  } catch (error) {
    $("manualVendorStatus").textContent = "Manual source update failed: " + getErrorMessage(error);
  } finally {
    $("applyManualVendorButton").disabled = false;
  }
}

async function applyTrackerAdjustment(type) {
  const config = {
    episode: { column: "H", input: "manualEpisode", mode: "manualEpisodeMode" },
    description: { column: "I", input: "manualDescription", mode: "manualDescriptionMode" },
    hires: { column: "K", input: "manualHires", mode: "manualHiresMode" },
    class: { column: "L", input: "manualClass", mode: "manualClassMode" },
  }[type];
  const value = $(config.input).value;
  if (!value.trim()) {
    $("adjustmentStatus").textContent = "Enter or choose a value before applying it.";
    return;
  }
  const mode = $(config.mode).value;
  let rows;
  if (mode === "batch") {
    rows = getCurrentBatchRows();
  } else {
    const start = Number($("adjustmentStart").value);
    const end = Number($("adjustmentEnd").value);
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start) {
      $("adjustmentStatus").textContent = "Enter a valid Adjustment ARC Start and Adjustment ARC End.";
      return;
    }
    rows = trackerRowsForArcRange(start, end);
  }
  if (!rows.length) {
    $("adjustmentStatus").textContent = "Choose a Source Folder or enter an ARC range first.";
    return;
  }
  try {
    const data = rows.map((row) => ({
      range: quoteSheetName("TAPE LOG") + "!" + config.column + row.row,
      values: [[value]],
    }));
    await batchUpdateSheetValues(data);
    rows.forEach((row) => { state.manualOverrides[row.row] = { ...(state.manualOverrides[row.row] || {}), [config.column]: value }; });
    if (mode === "batch") await updateClipPreview();
    const arcStart = rows.length ? rows[0].arc : null;
    const arcEnd = rows.length ? rows[rows.length - 1].arc : null;
    const arcSpan = rows.length
      ? " (ARC" + formatArcNumber(arcStart) + (arcEnd === arcStart ? "" : "–ARC" + formatArcNumber(arcEnd)) + ")"
      : "";
    $("adjustmentStatus").textContent = "Applied " + value + " to " + rows.length + " row" + (rows.length === 1 ? "" : "s") + " in Column " + config.column + arcSpan + ".";
  } catch (error) {
    $("adjustmentStatus").textContent = "Adjustment failed: " + getErrorMessage(error);
  }
}

function resetSourceFolder() {
  state.sourceDirectoryHandle = null;
  state.clipFiles = [];
  state.clipRows = [];
  state.manualOverrides = {};
  $("sourceFolderName").textContent = "No source folder selected.";
  $("clipFolder").value = "";
  $("sourceFolderWarning").textContent = "";
  $("sourceFolderWarning").classList.add("hidden");
  $("clipSelectionStatus").textContent = "Choose a source folder containing one or more clips.";
  $("clipPreview").innerHTML = "";
  $("clipPreview").classList.add("hidden");
  $("assetCount").value = 0;
  $("arcFinish").value = "";
  $("manualVendor").value = "";
  $("manualEpisode").value = "";
  $("manualDescription").value = "";
  $("manualHires").value = "";
  $("manualClass").value = "";
  $("manualStart").value = "";
  $("manualEnd").value = "";
  $("adjustmentStart").value = "";
  $("adjustmentEnd").value = "";
  $("logClipButton").disabled = true;
  $("renamePanel").classList.add("hidden");
  $("manualVendorStatus").textContent = "";
  $("adjustmentStatus").textContent = "";
}

async function logTestClips() {
  const startValue = $("arcStart").value.trim();
  if (parseArcStart(startValue) === null || !state.clipFiles.length) {
    $("clipWriteStatus").textContent = "Choose a supported clip folder and enter an ARC number.";
    return;
  }

  try {
    // Re-read Column O immediately before writing so a link added after the
    // preview is still used for Vendor/Source and Description.
    const rows = await prepareClipRows();
    const expectedRows = getCurrentBatchRows();
    if (rows.length !== expectedRows.length || rows.some((item, index) => item.row !== expectedRows[index].row)) {
      throw new Error("The selected files or ARC start changed while the preview was loading. Refresh the preview and try again.");
    }
    state.clipRows = rows;
    const previous = await readTrackerValues(rows);
    state.undoSnapshot = { rows: previous, renameRecords: [] };
    state.renameRecords = [];
    const data = rows.map((item) => {
      const overrides = state.manualOverrides[item.row] || {};
      const vendor = overrides.F ?? vendorFromSource(item.sourceLink, item.file.name, item.alamyMetadata);
      const description = descriptionFromSourceLink(item.sourceLink) || item.alamyMetadata?.description || descriptionFromFileName(item.file.name);
      const archivalClass = overrides.L ?? archivalClassFromSource(item.sourceLink, item.file.name, item.alamyMetadata);
      return [
        { range: quoteSheetName("TAPE LOG") + "!D" + item.row, values: [[item.sourceName]] },
        { range: quoteSheetName("TAPE LOG") + "!M" + item.row, values: [[item.type]] },
        ...(vendor ? [{ range: quoteSheetName("TAPE LOG") + "!F" + item.row, values: [[vendor]] }] : []),
        ...(overrides.H !== undefined ? [{ range: quoteSheetName("TAPE LOG") + "!H" + item.row, values: [[overrides.H]] }] : []),
        ...(overrides.I !== undefined ? [{ range: quoteSheetName("TAPE LOG") + "!I" + item.row, values: [[overrides.I]] }] : []),
        ...(description ? [{ range: quoteSheetName("TAPE LOG") + "!J" + item.row, values: [[description]] }] : []),
        ...(overrides.K !== undefined ? [{ range: quoteSheetName("TAPE LOG") + "!K" + item.row, values: [[overrides.K]] }] : []),
        ...(archivalClass ? [{ range: quoteSheetName("TAPE LOG") + "!L" + item.row, values: [[archivalClass]] }] : []),
      ];
    }).flat();
    $("logClipButton").disabled = true;
    $("clipWriteStatus").textContent = "Writing " + state.clipFiles.length + " test row" + (state.clipFiles.length === 1 ? "" : "s") + " to TAPE LOG…";
    await batchUpdateSheetValues(data, (completed, total) => {
      $("clipWriteStatus").textContent = "Writing batch " + completed + " of " + total + " to TAPE LOG…";
    });
    $("clipWriteStatus").textContent = "Success. Wrote source filename(s), footage/still type, vendor, archival class, and link/filename description to TAPE LOG.";
    $("renamePanel").classList.remove("hidden");
    $("renameButton").disabled = false;
    $("undoButton").disabled = false;
  } catch (error) {
    $("clipWriteStatus").textContent = "Write failed: " + getErrorMessage(error);
    $("logClipButton").disabled = false;
  }
}

async function readTrackerValues(rows) {
  const columns = ["D", "F", "H", "I", "J", "K", "L", "M"];
  const values = [];
  for (let offset = 0; offset < rows.length; offset += 25) {
    const rowChunk = rows.slice(offset, offset + 25);
    const response = await gapi.client.sheets.spreadsheets.values.batchGet({
      spreadsheetId: state.spreadsheetId,
      ranges: rowChunk.flatMap((row) => columns.map((column) => quoteSheetName("TAPE LOG") + "!" + column + row.row)),
    });
    values.push(...(response.result.valueRanges || []));
  }
  return rows.map((row, rowIndex) => ({
    row: row.row,
    values: columns.map((column, columnIndex) => values[rowIndex * columns.length + columnIndex]?.values?.[0]?.[0] || ""),
  }));
}

async function undoLastLog() {
  if (!state.undoSnapshot) return;
  if (!window.confirm("Undo the last logging action and reverse any file renames?")) return;
  try {
    $("undoButton").disabled = true;
    const data = state.undoSnapshot.rows.flatMap((item) => [
      { range: quoteSheetName("TAPE LOG") + "!D" + item.row, values: [[item.values[0]]] },
      { range: quoteSheetName("TAPE LOG") + "!F" + item.row, values: [[item.values[1]]] },
      { range: quoteSheetName("TAPE LOG") + "!H" + item.row, values: [[item.values[2]]] },
      { range: quoteSheetName("TAPE LOG") + "!I" + item.row, values: [[item.values[3]]] },
      { range: quoteSheetName("TAPE LOG") + "!J" + item.row, values: [[item.values[4]]] },
      { range: quoteSheetName("TAPE LOG") + "!K" + item.row, values: [[item.values[5]]] },
      { range: quoteSheetName("TAPE LOG") + "!L" + item.row, values: [[item.values[6]]] },
      { range: quoteSheetName("TAPE LOG") + "!M" + item.row, values: [[item.values[7]]] },
    ]);
    await batchUpdateSheetValues(data);
    for (const record of state.renameRecords) {
      const renamed = await record.parentHandle.getFileHandle(record.newName);
      const originalFile = await renamed.getFile();
      const original = await record.parentHandle.getFileHandle(record.originalName, { create: true });
      const writable = await original.createWritable();
      await writable.write(originalFile);
      await writable.close();
      await record.parentHandle.removeEntry(record.newName);
    }
    $("renameStatus").textContent = "Undo complete. Tracker values and file renames were restored.";
    $("renameButton").disabled = true;
    state.undoSnapshot = null;
  } catch (error) {
    $("renameStatus").textContent = "Undo failed: " + getErrorMessage(error);
    $("undoButton").disabled = false;
  }
}

async function readFinalNames(rows) {
  const valueRanges = [];
  for (let offset = 0; offset < rows.length; offset += 25) {
    const rowChunk = rows.slice(offset, offset + 25);
    const response = await gapi.client.sheets.spreadsheets.values.batchGet({
      spreadsheetId: state.spreadsheetId,
      ranges: rowChunk.map((item) => quoteSheetName("TAPE LOG") + "!B" + item.row),
    });
    valueRanges.push(...(response.result.valueRanges || []));
  }
  return rows.map((row, index) => ({
    ...row,
    finalName: valueRanges[index]?.values?.[0]?.[0]?.trim() || "",
  }));
}

function sourceIdMatchesFile(sourceId, fileName) {
  const escaped = String(sourceId).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp("(^|[^A-Za-z0-9])" + escaped + "(?=$|[^A-Za-z0-9])", "i").test(fileName);
}

function finalFileName(value, originalName) {
  const desired = String(value || "").trim();
  if (!desired) return "";
  if (/\.[A-Za-z0-9]{2,5}$/.test(desired)) return desired;
  const extension = String(originalName).match(/\.[^.]+$/)?.[0] || "";
  return desired + extension;
}

async function renameLoggedFiles() {
  if (!window.confirm("Rename the matching files in the selected source folder using the names in Column B?")) {
    return;
  }
  try {
    $("renameButton").disabled = true;
    if (!state.sourceDirectoryHandle) {
      if (!window.showDirectoryPicker) {
        throw new Error("File renaming requires direct folder access in Chrome or Edge. The selected files can still be logged to the sheet.");
      }
      $("renameStatus").textContent = "Choose the source folder to enable file renaming…";
      state.sourceDirectoryHandle = await window.showDirectoryPicker({ mode: "readwrite" });
      state.clipFiles = await collectSourceFiles(state.sourceDirectoryHandle);
    }
    $("renameStatus").textContent = "Reading final filenames from Column B…";
    const rows = await readFinalNames(state.clipRows?.length ? state.clipRows : getClipRows());
    const results = [];
    const usedFiles = new Set();

    for (const row of rows) {
      if (!row.sourceName) {
        results.push("Row " + row.row + " — source filename missing in D — Not renamed");
        continue;
      }
      if (!row.finalName) {
        results.push("Row " + row.row + " — final filename missing in B — Not renamed");
        continue;
      }
      const matches = state.clipFiles.filter((file) =>
        !usedFiles.has(file) && sourceIdMatchesFile(row.sourceName, file.name)
      );
      if (matches.length !== 1) {
        results.push("Row " + row.row + " — found " + matches.length + " matching source files for " + row.sourceName + " — Not renamed");
        continue;
      }

      const sourceFile = matches[0];
      const newName = finalFileName(row.finalName, sourceFile.name);
      if (!newName || newName === sourceFile.name) {
        results.push("Row " + row.row + " — already named " + newName + " — No change needed");
        usedFiles.add(sourceFile);
        continue;
      }
      try {
        await sourceFile.parentHandle.getFileHandle(newName);
        results.push("Row " + row.row + " — " + newName + " already exists — Not renamed");
        usedFiles.add(sourceFile);
        continue;
      } catch (error) {
        // The destination does not exist, so it is safe to create it below.
      }

      const originalFile = await sourceFile.handle.getFile();
      const newFileHandle = await sourceFile.parentHandle.getFileHandle(newName, { create: true });
      const writable = await newFileHandle.createWritable();
      await writable.write(originalFile);
      await writable.close();
      await sourceFile.parentHandle.removeEntry(sourceFile.name);
      usedFiles.add(sourceFile);
      state.renameRecords.push({
        parentHandle: sourceFile.parentHandle,
        originalName: sourceFile.name,
        newName,
      });
      results.push("Row " + row.row + " — renamed to " + newName + " — Successfully renamed");
    }

    $("renameStatus").textContent = results.join("\n");
  } catch (error) {
    $("renameStatus").textContent = "Rename failed: " + getErrorMessage(error);
    $("renameButton").disabled = false;
  }
}

async function writeTestValue() {
  try {
    const tab = $("sheetTab").value;
    const cell = $("testCell").value.trim();
    const value = $("testValue").value;
    if (!tab || !cell) throw new Error("Choose a tab and enter a cell.");

    setWriteStatus("Writing test value…", "working");
    await gapi.client.sheets.spreadsheets.values.update({
      spreadsheetId: state.spreadsheetId,
      range: quoteSheetName(tab) + "!" + cell,
      valueInputOption: "USER_ENTERED",
      resource: { values: [[value]] },
    });
    setWriteStatus("Write successful: " + tab + "!" + cell, "success");
  } catch (error) {
    setWriteStatus("Write failed: " + getErrorMessage(error), "error");
  }
}

function disconnect() {
  const token = gapi.client.getToken();
  if (token) google.accounts.oauth2.revoke(token.access_token);
  gapi.client.setToken("");
  state.accessToken = null;
  state.spreadsheetId = "";
  $("trackerCard").classList.add("hidden");
  $("signOutButton").disabled = true;
  setStatus("Disconnected");
  setWriteStatus("");
}

async function batchUpdateSheetValues(data, onProgress) {
  const batchSize = 100;
  const totalBatches = Math.max(1, Math.ceil(data.length / batchSize));
  for (let offset = 0; offset < data.length; offset += batchSize) {
    await gapi.client.sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: state.spreadsheetId,
      resource: {
        valueInputOption: "USER_ENTERED",
        data: data.slice(offset, offset + batchSize),
      },
    });
    if (onProgress) onProgress(Math.floor(offset / batchSize) + 1, totalBatches);
  }
}

function getErrorMessage(error) {
  return error?.result?.error?.message || error?.body?.error?.message || error?.message ||
    (typeof error === "string" ? error : "Google Sheets returned an unspecified error.");
}

function quoteSheetName(name) {
  return "'" + String(name).replaceAll("'", "''") + "'";
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;",
  }[char]));
}

function escapeAttribute(value) {
  return escapeHtml(value);
}

window.addEventListener("load", () => {
  $("loggerStatus").textContent = "Build " + LOGGER_BUILD + " loaded. Enter a sheet link, then connect your Google account.";
  $("connectButton").addEventListener("click", () => {
    try {
      ensureCredentials();
      parseSheetUrl($("sheetUrl").value);
      requestGoogleAccess();
    } catch (error) {
      setStatus(getErrorMessage(error), "error");
    }
  });
  $("signOutButton").addEventListener("click", disconnect);
  $("resetSourceButton").addEventListener("click", resetSourceFolder);
  $("clipFolder").addEventListener("change", async (event) => {
    // Copy the FileList before clearing the input. Clearing it lets the user
    // choose the same folder again and still trigger another change event.
    const selectedFiles = Array.from(event.target.files || []);
    event.target.value = "";
    try {
      await useSelectedFolderFiles(selectedFiles);
    } catch (error) {
      $("sourceFolderName").textContent = "Could not read selected folder: " + getErrorMessage(error);
      $("clipSelectionStatus").textContent = "Folder selected, but its contents could not be prepared.";
    }
  });
  $("chooseSourceButton").addEventListener("click", () => {
    // Use the standard folder input for asset loading. Direct folder access is
    // requested only if the user later chooses to rename the selected files.
    $("sourceFolderName").textContent = "Opening source folder picker…";
    $("clipFolder").value = "";
    $("clipFolder").click();
  });
  $("arcStart").value = "";
  $("arcStart").addEventListener("input", scheduleClipPreview);
  document.querySelectorAll('input[name="manualApplyMode"]').forEach((radio) => {
    radio.addEventListener("change", () => {
      $("manualRangeFields").classList.toggle("hidden", radio.value !== "range" || !radio.checked);
    });
  });
  $("applyManualVendorButton").addEventListener("click", applyManualVendor);
  document.querySelectorAll("[data-adjustment]").forEach((button) => {
    button.addEventListener("click", () => applyTrackerAdjustment(button.dataset.adjustment));
  });
  $("logClipButton").addEventListener("click", logTestClips);
  $("renameButton").addEventListener("click", renameLoggedFiles);
  $("undoButton").addEventListener("click", undoLastLog);
  initializeGoogle();
});
