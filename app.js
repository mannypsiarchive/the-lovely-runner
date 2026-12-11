const FPS = 24;
const EDL_CLEANER_VERSION = "1.1.2";

// Reuse the browser-safe Google OAuth configuration already used by the
// Lovely Runner Archival Logging Helper. Never add a Google client secret to
// browser code.
const GOOGLE_CLIENT_ID = "154634144934-9hg9o4ra7uriu5hrivaaj73mduj7udf4.apps.googleusercontent.com";
const GOOGLE_API_KEY = "AIzaSyCh8ia27PwiWJkPCypoUyvj5TD8YJVjJSc";
const GOOGLE_APP_ID = "154634144934";
const GOOGLE_SCOPES = [
  "https://www.googleapis.com/auth/drive.file",
  "https://www.googleapis.com/auth/spreadsheets",
].join(" ");
const GOOGLE_SHEETS_MIME = "application/vnd.google-apps.spreadsheet";

const REVIEW_CATEGORIES = [
  "Production Shot Footage",
  "Effect",
  "Graphics",
  "AI Generated Material",
  "Archival",
  "Texted Element",
  "Other",
];

const state = {
  events: [],
  rows: [],
  reviewQueue: [],
  reviewIndex: 0,
  history: [],
  outputName: "EDL_Cleaned.xlsx",
  originalEdlName: "",
  finishing: false,
  lastWorkbook: null,
  lastOutputName: "",
  google: {
    tokenClient: null,
    accessToken: null,
    pickerReady: false,
    folderId: "",
    folderName: "",
    sheetId: "",
    sheetUrl: "",
    sheetName: "",
    activePicker: null,
  },
};

const $ = (id) => document.getElementById(id);

function setStatus(text, percent = null) {
  $("statusPill").textContent = text;
  $("progressText").textContent = text;
  if (percent !== null) {
    $("progressBar").style.width = `${Math.max(0, Math.min(100, percent))}%`;
  }
}


function saveToDriveEnabled() {
  return Boolean($("saveToDrive")?.checked);
}

function outputFileName() {
  return ($("outputName").value.trim() || "EDL_Cleaned.xlsx").replace(/\.xlsx$/i, "") + ".xlsx";
}

function googleSheetName() {
  return outputFileName().replace(/\.xlsx$/i, "");
}

function updateDriveControls() {
  const enabled = saveToDriveEnabled();
  const googleReady = Boolean(state.google.tokenClient);
  const connected = Boolean(state.google.accessToken);

  $("drivePanel").classList.toggle("is-disabled", !enabled);
  $("driveConnectButton").disabled = !enabled || !googleReady;
  $("driveConnectButton").textContent = connected ? "Reconnect Google Drive" : "Connect Google Drive";
  $("chooseFolderButton").disabled = !enabled || !connected || !state.google.pickerReady;
  $("useMyDriveRootButton").disabled = !enabled || !connected;
  $("driveDisconnectButton").disabled = !enabled || !connected;
  $("changeFolderButton").disabled = !enabled || !connected || !state.google.pickerReady;

  const hasFolder = Boolean(state.google.folderId);

  if (!enabled) {
    $("driveConnectionStatus").textContent = "Turn on Google Drive saving to connect an account.";
  } else if (!googleReady) {
    $("driveConnectionStatus").textContent = "Google authorization is still loading…";
  } else if (!connected) {
    $("driveConnectionStatus").textContent = "Connect Google Drive, then choose the folder where the native Google Sheet should be saved.";
  } else if (!state.google.pickerReady) {
    $("driveConnectionStatus").textContent = "Google Drive connected. The folder picker is still loading…";
  } else if (hasFolder) {
    $("driveConnectionStatus").textContent = `Google Drive connected. Selected folder: ${state.google.folderName || "Google Drive folder"}.`;
  } else {
    $("driveConnectionStatus").textContent = "Google Drive connected. Choose a destination folder.";
  }

  $("driveFolderCard").classList.toggle("hidden", !hasFolder);
  if (hasFolder) {
    $("driveFolderName").textContent = state.google.folderName || "Selected Google Drive folder";
    $("driveFolderStatus").textContent = "The cleaned native Google Sheet will be created in this folder.";
    $("driveFolderId").textContent = state.google.folderId;
  }
}

function initializeGoogleIntegration() {
  if (window.gapi) {
    gapi.load("picker", {
      callback: () => {
        state.google.pickerReady = true;
        updateDriveControls();
      },
      onerror: () => {
        state.google.pickerReady = false;
        if (saveToDriveEnabled()) {
          $("driveConnectionStatus").textContent = "Google Picker could not load. Confirm that the Google Picker API is enabled for this project.";
        }
        updateDriveControls();
      },
    });
  }

  if (window.google?.accounts?.oauth2) {
    state.google.tokenClient = google.accounts.oauth2.initTokenClient({
      client_id: GOOGLE_CLIENT_ID,
      scope: GOOGLE_SCOPES,
      callback: () => {},
      error_callback: (error) => {
        console.error("Google authorization error", error);
      },
    });
  }

  updateDriveControls();
}

function requestGoogleAccessToken(forceConsent = false) {
  if (state.google.accessToken && !forceConsent) {
    return Promise.resolve(state.google.accessToken);
  }

  if (!state.google.tokenClient) {
    return Promise.reject(new Error("Google authorization is still loading. Refresh the page and try again."));
  }

  return new Promise((resolve, reject) => {
    state.google.tokenClient.callback = (response) => {
      if (response?.error) {
        reject(new Error(response.error_description || response.error));
        return;
      }

      state.google.accessToken = response.access_token;
      updateDriveControls();
      resolve(state.google.accessToken);
    };

    state.google.tokenClient.error_callback = (error) => {
      reject(new Error(error?.message || error?.type || "Google authorization was cancelled or blocked."));
    };

    state.google.tokenClient.requestAccessToken({
      prompt: forceConsent || !state.google.accessToken ? "consent" : "",
    });
  });
}

async function connectGoogleDrive() {
  try {
    $("driveConnectionStatus").textContent = "Connecting Google Drive…";
    await requestGoogleAccessToken(Boolean(state.google.accessToken));
    $("driveConnectionStatus").textContent = "Google Drive connected. Choose a destination folder.";
    updateDriveControls();
  } catch (error) {
    $("driveConnectionStatus").textContent = `Google Drive connection failed: ${error.message || error}`;
  }
}

function disconnectGoogleDrive() {
  const token = state.google.accessToken;
  if (token && window.google?.accounts?.oauth2) {
    google.accounts.oauth2.revoke(token, () => {});
  }

  state.google.accessToken = null;
  state.google.folderId = "";
  state.google.folderName = "";
  state.google.sheetId = "";
  state.google.sheetUrl = "";
  state.google.sheetName = "";
  updateDriveControls();
}

function setPickerRecoveryVisible(visible) {
  const button = $("pickerRecoveryButton");
  if (!button) return;
  button.classList.toggle("hidden", !visible);
}

function closeGoogleFolderPicker(message = "") {
  try {
    state.google.activePicker?.setVisible(false);
  } catch (error) {
    console.warn("Could not hide Google Picker cleanly", error);
  }
  state.google.activePicker = null;
  setPickerRecoveryVisible(false);
  if (message) {
    $("driveConnectionStatus").textContent = message;
  }
}

function useMyDriveRoot() {
  state.google.folderId = "root";
  state.google.folderName = "My Drive";
  $("driveConnectionStatus").textContent = "Google Drive connected. The cleaned Google Sheet will be saved in My Drive.";
  updateDriveControls();
}

async function openGoogleFolderPicker() {
  try {
    await requestGoogleAccessToken();
  } catch (error) {
    $("driveConnectionStatus").textContent = `Google Drive connection failed: ${error.message || error}`;
    return;
  }

  if (!state.google.pickerReady || !window.google?.picker) {
    $("driveConnectionStatus").textContent = "The Google Drive folder picker is not ready. Confirm that the Google Picker API is enabled.";
    return;
  }

  const makeFolderView = () => new google.picker.DocsView(google.picker.ViewId.FOLDERS)
    .setIncludeFolders(true)
    .setSelectFolderEnabled(true)
    .setMimeTypes("application/vnd.google-apps.folder")
    .setMode(google.picker.DocsViewMode.LIST);

  // Separate views: shared-drive mode must not be combined with setParent or setOwnedByMe.
  const myDriveView = makeFolderView();
  myDriveView.setParent("root");
  const sharedDrivesView = makeFolderView().setEnableDrives(true);
  const sharedWithMeView = makeFolderView().setOwnedByMe(false);
  // Labels are best-effort: Google may use its own localized navigation labels.
  for (const [view, label] of [[myDriveView, "My Drive"], [sharedDrivesView, "Shared Drives"], [sharedWithMeView, "Shared with me"]]) {
    if (typeof view.setLabel === "function") view.setLabel(label);
  }

  let builder = new google.picker.PickerBuilder()
    .addView(myDriveView)
    .addView(sharedDrivesView)
    .addView(sharedWithMeView)
    .setOAuthToken(state.google.accessToken)
    .setDeveloperKey(GOOGLE_API_KEY)
    .setAppId(GOOGLE_APP_ID)
    .setTitle("Choose a Google Drive folder")
    .setCallback((data) => {
      const action = data[google.picker.Response.ACTION];

      if (action === google.picker.Action.CANCEL) {
        closeGoogleFolderPicker("Folder selection cancelled. You can choose a folder again or use My Drive.");
        return;
      }

      if (action !== google.picker.Action.PICKED) return;

      const documents = data[google.picker.Response.DOCUMENTS] || [];
      const folder = documents[0];
      if (!folder) {
        closeGoogleFolderPicker("No Google Drive folder was selected.");
        return;
      }

      state.google.folderId = folder[google.picker.Document.ID] || folder.id || "";
      state.google.folderName = folder[google.picker.Document.NAME] || folder.name || "Selected Google Drive folder";
      closeGoogleFolderPicker();
      $("driveConnectionStatus").textContent = `Selected Google Drive folder: ${state.google.folderName}`;
      updateDriveControls();
    });

  if (window.location.origin && window.location.origin !== "null") {
    builder = builder.setOrigin(window.location.origin);
  }

  state.google.activePicker = builder.build();
  setPickerRecoveryVisible(true);
  state.google.activePicker.setVisible(true);
}

async function googleApiFetch(url, options = {}, retryAuthorization = true) {
  if (!state.google.accessToken) {
    await requestGoogleAccessToken();
  }

  const headers = new Headers(options.headers || {});
  headers.set("Authorization", `Bearer ${state.google.accessToken}`);

  const response = await fetch(url, {
    ...options,
    headers,
  });

  if (response.status === 401 && retryAuthorization) {
    state.google.accessToken = null;
    updateDriveControls();
    await requestGoogleAccessToken();
    return googleApiFetch(url, options, false);
  }

  if (!response.ok) {
    let detail = "";
    try {
      const payload = await response.json();
      detail = payload?.error?.message || payload?.error_description || JSON.stringify(payload);
    } catch {
      detail = await response.text();
    }
    throw new Error(detail || `Google API request failed (${response.status}).`);
  }

  if (response.status === 204) return null;
  return response.json();
}

function workbookArrays() {
  const headers = ["Num", "Reel", "Type", "Tracks", "Src In", "Src Out", "Dst In", "Dst Out", "Src Dur", ""];
  return {
    original: [
      headers,
      ...state.events.map((e) => [
        e.num,
        e.reel,
        e.type,
        e.tracks,
        e.srcIn,
        e.srcOut,
        e.dstIn,
        e.dstOut,
        e.srcDur,
        e.comment,
      ]),
    ],
    cleaned: [
      headers,
      ...state.rows.map((row) => row.slice(0, 10)),
    ],
  };
}

async function ensureGoogleSheetStructure(spreadsheetId) {
  let spreadsheet = await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=sheets.properties`
  );

  const sheets = spreadsheet.sheets || [];
  const titles = new Set(sheets.map((sheet) => sheet.properties?.title));
  const requests = [];

  if (!titles.has("EDL")) {
    const firstSheet = sheets[0]?.properties;
    if (firstSheet) {
      requests.push({
        updateSheetProperties: {
          properties: {
            sheetId: firstSheet.sheetId,
            title: "EDL",
          },
          fields: "title",
        },
      });
    } else {
      requests.push({ addSheet: { properties: { title: "EDL" } } });
    }
  }

  if (!titles.has("EDL - Cleaned")) {
    requests.push({ addSheet: { properties: { title: "EDL - Cleaned" } } });
  }

  if (requests.length) {
    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ requests }),
      }
    );
  }

  spreadsheet = await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=sheets.properties`
  );
  return spreadsheet.sheets || [];
}

function quotedSheetName(name) {
  return `'${String(name).replaceAll("'", "''")}'`;
}

async function writeRowsToGoogleSheet(spreadsheetId, sheetName, rows) {
  const chunkSize = 500;
  for (let offset = 0; offset < rows.length; offset += chunkSize) {
    const chunk = rows.slice(offset, offset + chunkSize);
    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          valueInputOption: "RAW",
          data: [
            {
              range: `${quotedSheetName(sheetName)}!A${offset + 1}`,
              majorDimension: "ROWS",
              values: chunk,
            },
          ],
        }),
      }
    );
  }
}


async function resizeGoogleSheets(spreadsheetId, sheets, data) {
  const targetRows = {
    "EDL": Math.max(1000, data.original.length),
    "EDL - Cleaned": Math.max(1000, data.cleaned.length),
  };
  const requests = [];

  for (const sheet of sheets) {
    const properties = sheet.properties || {};
    if (!targetRows[properties.title]) continue;
    requests.push({
      updateSheetProperties: {
        properties: {
          sheetId: properties.sheetId,
          gridProperties: {
            rowCount: targetRows[properties.title],
            columnCount: Math.max(10, properties.gridProperties?.columnCount || 0),
          },
        },
        fields: "gridProperties(rowCount,columnCount)",
      },
    });
  }

  if (!requests.length) return;
  await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ requests }),
    }
  );
}

async function formatGoogleSheets(spreadsheetId, sheets) {
  const requests = [];
  for (const sheet of sheets) {
    const properties = sheet.properties || {};
    if (!['EDL', 'EDL - Cleaned'].includes(properties.title)) continue;

    requests.push(
      {
        updateSheetProperties: {
          properties: {
            sheetId: properties.sheetId,
            gridProperties: { frozenRowCount: 1 },
          },
          fields: "gridProperties.frozenRowCount",
        },
      },
      {
        repeatCell: {
          range: {
            sheetId: properties.sheetId,
            startRowIndex: 0,
            endRowIndex: 1,
            startColumnIndex: 0,
            endColumnIndex: 10,
          },
          cell: {
            userEnteredFormat: {
              textFormat: { bold: true },
              backgroundColor: { red: 0.88, green: 0.91, blue: 0.98 },
            },
          },
          fields: "userEnteredFormat(textFormat,backgroundColor)",
        },
      },
      {
        autoResizeDimensions: {
          dimensions: {
            sheetId: properties.sheetId,
            dimension: "COLUMNS",
            startIndex: 0,
            endIndex: 10,
          },
        },
      }
    );
  }

  if (!requests.length) return;
  await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ requests }),
    }
  );
}

function rememberLovelyRunnerWorkspace() {
  if (!state.google.sheetId || !state.google.sheetUrl) return;

  const workspace = {
    cleanedSheetId: state.google.sheetId,
    cleanedSheetUrl: state.google.sheetUrl,
    cleanedSheetName: state.google.sheetName,
    driveFolderId: state.google.folderId,
    driveFolderName: state.google.folderName,
    originalEdlName: state.originalEdlName,
    outputName: state.lastOutputName,
    cleanerVersion: EDL_CLEANER_VERSION,
    updatedAt: new Date().toISOString(),
  };

  localStorage.setItem("lovelyRunnerWorkspace", JSON.stringify(workspace));
  updateNextToolLinks();
}

function updateNextToolLinks() {
  const sheetId = state.google.sheetId;
  document.querySelectorAll("[data-tool-path]").forEach((card) => {
    const path = card.dataset.toolPath;
    card.href = sheetId
      ? `${path}?cleanedSheetId=${encodeURIComponent(sheetId)}`
      : path;
  });
}

async function createNativeGoogleSheet() {
  if (!saveToDriveEnabled()) return null;
  if (!state.google.folderId) {
    throw new Error("Choose a Google Drive folder before saving the cleaned EDL as a Google Sheet.");
  }

  await requestGoogleAccessToken();
  const sheetName = googleSheetName();

  if (!state.google.sheetId) {
    const created = await googleApiFetch(
      "https://www.googleapis.com/drive/v3/files?fields=id,name,webViewLink&supportsAllDrives=true",
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          name: sheetName,
          mimeType: GOOGLE_SHEETS_MIME,
          ...(state.google.folderId && state.google.folderId !== "root"
            ? { parents: [state.google.folderId] }
            : {}),
        }),
      }
    );

    state.google.sheetId = created.id;
    state.google.sheetName = created.name || sheetName;
    state.google.sheetUrl = created.webViewLink || `https://docs.google.com/spreadsheets/d/${created.id}/edit`;
  }

  const sheets = await ensureGoogleSheetStructure(state.google.sheetId);
  const data = workbookArrays();
  await resizeGoogleSheets(state.google.sheetId, sheets, data);
  await writeRowsToGoogleSheet(state.google.sheetId, "EDL", data.original);
  await writeRowsToGoogleSheet(state.google.sheetId, "EDL - Cleaned", data.cleaned);
  await formatGoogleSheets(state.google.sheetId, sheets);
  rememberLovelyRunnerWorkspace();

  return {
    id: state.google.sheetId,
    name: state.google.sheetName,
    url: state.google.sheetUrl,
  };
}

function resetDriveCompletion() {
  $("costReportTool").href = "cost-legal.html";
  $("driveResult").className = "drive-result hidden";
  $("driveResultTitle").textContent = "Google Drive";
  $("driveResultText").textContent = "";
  $("openSheetButton").classList.add("hidden");
  $("copySheetLinkButton").classList.add("hidden");
  $("retryDriveButton").classList.add("hidden");
}

function showDriveSuccess(result) {
  $("costReportTool").href = "cost-legal.html?edl=" + encodeURIComponent(result.url);
  $("driveResult").className = "drive-result success";
  $("driveResultTitle").textContent = "Google Sheet created";
  $("driveResultText").textContent = `${result.name} was saved to ${state.google.folderName || "the selected Google Drive folder"}.`;
  $("openSheetButton").href = result.url;
  $("openSheetButton").classList.remove("hidden");
  $("copySheetLinkButton").classList.remove("hidden");
  $("retryDriveButton").classList.add("hidden");
}

function showDriveError(error) {
  $("driveResult").className = "drive-result error";
  $("driveResultTitle").textContent = "The Excel was created, but Google Drive needs attention";
  $("driveResultText").textContent = error.message || String(error);
  $("openSheetButton").classList.add("hidden");
  $("copySheetLinkButton").classList.add("hidden");
  $("retryDriveButton").classList.remove("hidden");
}

async function retryGoogleDriveSave() {
  try {
    $("retryDriveButton").disabled = true;
    $("driveResultTitle").textContent = "Saving to Google Drive…";
    $("driveResultText").textContent = "Creating and populating the native Google Sheet.";
    const result = await createNativeGoogleSheet();
    showDriveSuccess(result);
  } catch (error) {
    showDriveError(error);
  } finally {
    $("retryDriveButton").disabled = false;
  }
}

async function copyGoogleSheetLink() {
  if (!state.google.sheetUrl) return;
  try {
    await navigator.clipboard.writeText(state.google.sheetUrl);
    $("copySheetLinkButton").textContent = "Link Copied";
    setTimeout(() => {
      $("copySheetLinkButton").textContent = "Copy Google Sheet Link";
    }, 1600);
  } catch {
    window.prompt("Copy this Google Sheet link:", state.google.sheetUrl);
  }
}

function normalizeTimecode(tc) {
  return String(tc).replaceAll(";", ":");
}

function timecodeToFrames(tc) {
  const parts = normalizeTimecode(tc).split(":").map(Number);
  if (parts.length !== 4 || parts.some(Number.isNaN)) {
    throw new Error(`Invalid timecode: ${tc}`);
  }
  const [h, m, s, f] = parts;
  return (((h * 60) + m) * 60 + s) * FPS + f;
}

function framesToTimecode(frames) {
  frames = Math.max(0, frames);
  const h = Math.floor(frames / (FPS * 3600));
  frames %= FPS * 3600;
  const m = Math.floor(frames / (FPS * 60));
  frames %= FPS * 60;
  const s = Math.floor(frames / FPS);
  const f = frames % FPS;
  return [h, m, s, f].map((n) => String(n).padStart(2, "0")).join(":");
}

function calculateDuration(srcIn, srcOut) {
  return framesToTimecode(timecodeToFrames(srcOut) - timecodeToFrames(srcIn));
}

function parseEventLine(line) {
  const re = /^\s*(\d+)\s+(\S+)\s+(\S+)\s+(\S+)\s+(\d{2}:\d{2}:\d{2}[:;]\d{2})\s+(\d{2}:\d{2}:\d{2}[:;]\d{2})\s+(\d{2}:\d{2}:\d{2}[:;]\d{2})\s+(\d{2}:\d{2}:\d{2}[:;]\d{2})\s*$/;
  const m = line.match(re);
  if (!m) return null;
  return {
    num: Number(m[1]),
    reel: m[2],
    tracks: m[3],
    type: m[4],
    srcIn: normalizeTimecode(m[5]),
    srcOut: normalizeTimecode(m[6]),
    dstIn: normalizeTimecode(m[7]),
    dstOut: normalizeTimecode(m[8]),
  };
}

function removeAvidNewSuffixes(value) {
  // Avid may append .NEW.01, .NEW.02, etc. when clips are copied,
  // duplicated, or turned into subclips. These tokens are not part of the
  // actual source filename, so remove every occurrence before matching,
  // classification, review, or Excel export.
  return String(value ?? "")
    .replace(/\.NEW\.\d+/gi, "")
    .trim();
}

function normalizeClipNameForMatch(value) {
  return removeAvidNewSuffixes(
    String(value ?? "")
      .replace(/^\*\s*(?:FROM|TO)\s+CLIP\s+NAME\s*:?\s*/i, "")
  )
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, "");
}

function cleanComment(commentLines, eventReel = "") {
  if (!commentLines.length) return "";

  let fromClipName = "";
  let toClipName = "";

  for (const line of commentLines) {
    const fromMatch = line.match(/^\*\s*FROM\s+CLIP\s+NAME\s*:?\s*(.*)$/i);
    if (fromMatch) fromClipName = removeAvidNewSuffixes(fromMatch[1]);

    const toMatch = line.match(/^\*\s*TO\s+CLIP\s+NAME\s*:?\s*(.*)$/i);
    if (toMatch) toClipName = removeAvidNewSuffixes(toMatch[1]);
  }

  // Avid writes FROM/TO clip-name pairs around dissolves and other transitions.
  // Match the current event's Reel to the correct side of the transition.
  if (fromClipName && toClipName) {
    const reelKey = normalizeClipNameForMatch(eventReel);
    const fromKey = normalizeClipNameForMatch(fromClipName);
    const toKey = normalizeClipNameForMatch(toClipName);

    if (reelKey && toKey && (toKey.startsWith(reelKey) || reelKey.startsWith(toKey))) {
      return toClipName;
    }

    if (reelKey && fromKey && (fromKey.startsWith(reelKey) || reelKey.startsWith(fromKey))) {
      return fromClipName;
    }

    // The comments follow the incoming transition event, so TO is the safer
    // fallback when neither name can be matched cleanly to the Reel field.
    return toClipName;
  }

  if (fromClipName) return fromClipName;
  if (toClipName) return toClipName;

  return commentLines.map((x) => x.trim()).filter(Boolean).join(" ");
}

function parseEDL(text) {
  const lines = text.split(/\r?\n/);
  const events = [];
  let i = 0;

  while (i < lines.length) {
    const parsed = parseEventLine(lines[i]);
    if (!parsed) { i++; continue; }

    const commentLines = [];
    let j = i + 1;
    while (j < lines.length) {
      if (parseEventLine(lines[j])) break;
      if (lines[j].trim().startsWith("*")) commentLines.push(lines[j].trim());
      j++;
    }

    events.push({
      ...parsed,
      srcDur: calculateDuration(parsed.srcIn, parsed.srcOut),
      comment: cleanComment(commentLines, parsed.reel),
      // Preserve whether any Avid metadata line marked this event as a freeze
      // frame, even if FROM/TO clip-name selection chooses a different comment.
      freezeFrame: commentLines.some((line) => isFreezeFrameEffect(line)),
    });

    i++;
  }

  return events;
}

function isArchival(reel) {
  // Standard archival names have four characters before ARC. One production
  // used a five-character show prefix (for example, CRIMEARC1234). Allow only
  // those two exact prefix lengths so the exception stays deliberately narrow.
  return /^.{4,5}ARC/i.test(String(reel ?? "").trim());
}

function audioChannel(track) {
  const t = String(track ?? "").trim().toUpperCase();
  if (t === "A") return -1;
  const m = t.match(/^A(\d+)$/);
  return m ? Number(m[1]) : null;
}

function isAudio(track) {
  return audioChannel(track) !== null;
}

function removeNonArchivalAudio(rows) {
  let removed = 0;
  const out = [];
  for (const row of rows) {
    if (isAudio(row[3])) {
      if (isArchival(row[1])) out.push(row);
      else removed++;
    } else out.push(row);
  }
  return [out, removed];
}

function removeDuplicateArchivalAudio(rows) {
  const out = [];
  let removed = 0;
  let i = 0;
  while (i < rows.length) {
    const a = rows[i];
    const b = rows[i + 1];
    if (!b) { out.push(a); break; }

    const ac = audioChannel(a[3]);
    const bc = audioChannel(b[3]);
    const sameTiming = JSON.stringify(a.slice(4, 9)) === JSON.stringify(b.slice(4, 9));
    const duplicate = ac !== null && bc !== null && isArchival(a[1]) && isArchival(b[1]) && sameTiming;

    if (duplicate && ac >= 0 && bc >= 0) {
      out.push(ac <= bc ? a : b);
      removed++;
      i += 2;
      continue;
    }

    out.push(a);
    i++;
  }
  return [out, removed];
}

const DELETE_PATTERNS = [
  /_BG/i,
  /BACKGROUND/i,
  /BACKPLATE/i,
  /BACKPLATES/i,
  /GREY[ _-]+BG/i,
  /FLICKER[ _-]+LIGHT/i,
  /FAST[ _-]+LIGHT/i,
  /TEST[ _-]+BAR/i,
  /(?<![A-Z0-9])UNTITLED(?![A-Z0-9])/i,
  /(?<![A-Z0-9])BL(?![A-Z0-9])/i,
  /CAMERA[ _-]*JAM/i,
  /ROTATING[ _-]*LENS/i,
  /LENS/i,
  /LIGHT[ _-]*LEAK/i,
  /ROLL[ _-]*OUT/i,
  /BCC[ _+_-]*FILM[ _+_-]*STYLE/i,
  /BCC[ _+_-]*FILM[ _+_-]*GLOW/i,
  /BLEND/i,
  /DISSOLVE/i,
  /HANDCRANK/i,
  /HINDENBURG/i,
  /16MM_100D_OVEREXPOSED/i,
  /LAB_ROLL_SPLICE/i,
  /35MM_50D/i,
  /35MM_500T_DISCONTINUED_EXP/i,
  /VARIABLE_DISTORTION_LENS/i,
  /SPLICE/i,
  /PERF_LIGHT_LEAK/i,
  /TELEPHOTO_FLARE/i,
  /FLARE/i,
  /VINTAGE_LIGHT_LEAK/i,
  /HEADER/i,
  /CAMERA[ _]+START/i,
  /TAILS/i,
  /FLASH[ _]+FRAME/i,
  /SIGNATURE_SOURCE_MOB/i,
  /SIGNATURE[ _]+SOURCE/i,
  /CRYSTAL[_ ]SYNC[_ ]FAILURE/i,
  /FULL_GATE/i,
  /KEYCODE/i,
  /OLD_COUNTDOWN/i,
  /RUNNING_WITH_DOOR_OPEN/i,
  /JACQUES_CUSTEAU/i,
  /SALOON_FIGHT/i,
  /SILENT_MOVIE/i,
  /WAR_CORRESPONDENT/i,
  /WOODSTOCK_1969/i,
  /WORLDS_FAIR/i,
  /XMAS55/i,
  /ZAPRUDER_FILM/i,
  /GRANDMAS_ATTIC/i,
  /PERF_FLASH/i,
  /PERF_SHIFT/i,
  /LENS[_ ]FLARE/i,
  /WIDE_LENS_FLARE/i,
  /OLD_COATING_FLARE/i,
  /RED_AND_BLUE_FLARE/i,
  /TELECINE_GLASS/i,
  /VINTAGE_FLARE/i,
  /HEAVY_LIGHT_LEAK/i,
  /CTB_/i,
  /CTO_/i,
  /DAWN_/i,
  /FLUORESCENT_/i,
  /MAGIC_HOUR/i,
  /SODIUMVAPOR/i,
  /STRAW_/i,
  /SUNSET_ENHANCER/i,
  /TOBACCO/i,
  /VINTAGE_SUEDE/i,
  /CUTTING_ROOM_FLOOR/i,
  /DAMAGED_FILM/i,
  /DIRT_AND_HAIRS/i,
  /HEAVIER_DIRT/i,
  /LIGHT_DIRT/i,
  /SEVERE_DIRT/i,
  /EYEPIECE_REFRACTION/i,
  /LENS_TURRET_ROTATION/i,
  /35MM_/i,
  /16MM_/i,
  /8MM_/i,
  /REVERSAL/i,
  /PRINT/i,
  /DISCONTINUED/i,
  /OVEREXPOSED/i,
  /UNDEREXPOSED/i,
  /TARGET[ _-]+SPINNING/i,
  /ANALYSIS[_ ]TRANS/i,
  /SPILT[ _]+SCREEN/i,
  /ENDPAGE/i,
  /BLACK[ _-]+VIDEO/i,
];

function hasBugComponent(reel) {
  // BUG must be a complete filename component. This still matches BUG,
  // BUG_OVERLAY, SHOW-BUG, and BUG.MOV, but never matches BUGATTI.
  return /(^|[^A-Z0-9])BUG([^A-Z0-9]|$)/i.test(String(reel ?? ""));
}

function shouldDeleteBugOverlay(reel) {
  if (!hasBugComponent(reel)) return false;

  // Some in-house graphics legitimately use BUG as descriptive wording, such
  // as GREAT SEAL BUG_V1 or GREAT SEAL BUG_v1a. When the filename also meets
  // a clear Graphics rule, preserve it so classification can label it Graphics.
  if (isGraphics(reel)) return false;

  return true;
}

function shouldDeleteV(reel, freezeFrameProtected = false) {
  // FREEZE FRAME events always retain their original Reel and must bypass all
  // automatic delete rules, regardless of the filename's words.
  if (freezeFrameProtected) return false;
  if (isArchival(reel)) return false;
  if (shouldDeleteBugOverlay(reel)) return true;
  return DELETE_PATTERNS.some((re) => re.test(String(reel ?? "")));
}

function removeUnwantedV(rows) {
  let removed = 0;
  const out = [];
  for (const row of rows) {
    const freezeFrameProtected = Boolean(row[10]);
    if (
      String(row[3]).trim().toUpperCase() === "V" &&
      shouldDeleteV(row[1], freezeFrameProtected)
    ) {
      removed++;
    } else {
      out.push(row);
    }
  }
  return [out, removed];
}

const TEXTED_PATTERNS = [
  /HEAD[ _-]*SLATE/i,
  /BLACK[ _-]*SLATE/i,
  /SLATE/i,
  /(?<![A-Z0-9])ACT(?![A-Z0-9])/i,
  /(?:^|[_\-. ])ACT(?:[_\-. ]|$)/i,
  /TITLE/i,
  /LOGO/i,
  /TEXT/i,
  /DISCLAIMER/i,
  /TIMESTAMP/i,
  /L3RD/i,
  /L3/i,
  /(?<![A-Z0-9])U3(?![A-Z0-9])/i,
  /(?:^|[_\-. ])U3(?:[_\-. ]|$)/i,
  /(?<![A-Z0-9])NAME(?![A-Z0-9])/i,
  /NAME_ID/i,
  /JUMPY/i,
  /COMING[ _-]*UP/i,
  /ACTUAL[ _-]+AUDIO/i,
  /VERDICT/i,
  /BANNER/i,
  /LOCATOR/i,
  /CONTRIBUTOR_ID_/i,
  /DWAYN/i,
  /DWAYNE/i,
  /DWA/i,
  /YESTERDAY'?S[_ -]*REHEARSAL/i,
];

function isTexted(reel) {
  const s = String(reel ?? "").trim();
  if (TEXTED_PATTERNS.some((re) => re.test(s))) return true;
  const viewer = /VIEWER/i.test(s);
  const discretion = /DISCRETION/i.test(s);
  if (viewer && discretion) return true;
  return /(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER)\s+\d{1,2}(?:st|nd|rd|th)?(?:,\s*|\s+)(?:19|20)\d{2}/i.test(s);
}

function isGraphics(reel) {
  const s = String(reel ?? "").trim();
  return /GFX/i.test(s) || /THEORY/i.test(s) || /MAP/i.test(s) || /WAVEFORM/i.test(s) || /NEWS[ _-]*HEADLINE/i.test(s) || /(?<![A-Z0-9])V\d+[A-Z]?(?![A-Z0-9])/i.test(s);
}

function isProduction(reel) {
  const s = String(reel ?? "").trim();
  // Three-character show prefix + YYMMDD + production clip metadata.
  // Example: HSF-260801-B0002~85789317
  if (/^HSF[_-]\d{6}[_-].+/i.test(s)) return true;
  // Four-to-seven-character show prefix + compact YYMMDD or YYYYMMDD date.
  // Examples: MUDT-260721-A0060002~85570518 and MUDT_20261103_A0060002~87209374
  if (/^[A-Z0-9]{4,7}[_-](?:\d{6}|\d{8})[_-].+/i.test(s)) return true;
  if (/^[A-Z0-9]{4}[A-Z0-9]{4}_\d{6}[A-Z0-9_-]*$/i.test(s)) return true;
  if (/^\d{6,8}C\d{1,3}(?:[_-].+)/i.test(s)) return true;
  if (/^[AB]\d{3}_\d{8}_C\d{3}$/i.test(s)) return true;
  if (/(^|[^A-Z0-9])DJI([^A-Z0-9]|$)/i.test(s)) return true;
  if (/GOPRO/i.test(s)) return true;
  if (/(^|[^A-Z0-9])CAM([^A-Z0-9]|$)/i.test(s)) return true;
  if (/(^|[^A-Z0-9])SIDE([^A-Z0-9]|$)/i.test(s)) return true;
  if (/(^|[^A-Z0-9])(LFT|AEN|FYI)[_-][A-Z0-9]{4}[_-]\d{5,6}(?:[_-]|$)/i.test(s)) return true;
  if (/[_-](?:19|20)\d{2}[-_]\d{2}[-_]\d{2}/i.test(s) && !isTexted(s)) return true;
  if (/[_-]\d{6}(?:\.[A-Z0-9]+)?$/i.test(s)) return true;
  if (/(GX\d{6}|H\d{3,5}|K\d{3,5}|U\d{3,5}).*(?:19|20)\d{2}[-_]\d{2}[-_]\d{2}/i.test(s)) return true;
  if (/SONY/i.test(s) && /(\d{6}|(?:19|20)\d{2}[-_]\d{2}[-_]\d{2})/i.test(s)) return true;
  if (/^FACT_/i.test(s)) return true;
  if (/^[ABC]\d{3}[A-Z]\d{3,}(?:[_-].+){1,}$/i.test(s)) return true;
  if (/^[ABC]_\d{4}[A-Z]\d{3}(?:[_-].+)/i.test(s)) return true;
  if (/(^|[^A-Z0-9])[ABC]\d{3}[A-Z]\d{3,}[_-]/i.test(s)) return true;
  if (/^[ABC]_\d{4}[A-Z]\d{3}[A-Z]\d{6}(?:[_-].+)/i.test(s)) return true;
  if (/(^|[^A-Z0-9])[A-Z]{2}\d{5,}(?:[A-Z0-9_.-]|$)/i.test(s) && /PROOF|CAM|FOOTAGE|RAW|VIDEO/i.test(s)) return true;
  return false;
}

function classify(reel, originalType) {
  const s = String(reel ?? "").trim();
  if (isArchival(s)) return "Archival";
  if (/_AI/i.test(s)) return "AI Generated Material";
  if (isGraphics(s)) return "Graphics";
  if (isTexted(s)) return "Texted Element";
  if (isProduction(s)) return "Production Shot Footage";
  return String(originalType ?? "");
}

function isFreezeFrameEffect(value) {
  // Avid may place FREEZE FRAME effect metadata in the clip-name/comment
  // field instead of a usable source name. Accept common spacing, underscore,
  // hyphen, and no-separator variations such as FREEZE FRAME, FREEZE_FRAME,
  // FREEZE-FRAME, and FREEZEFRAME.
  return /FREEZE[\s_-]*FRAME/i.test(String(value ?? ""));
}

function repairedClipName(event) {
  const originalReel = removeAvidNewSuffixes(
    String(event?.reel ?? "").trim()
  );

  let clipName = removeAvidNewSuffixes(
    String(event?.comment ?? "").trim()
  );

  if (!clipName) return originalReel;

  // Defensive cleanup in case a labelled clip-name comment reaches this stage.
  clipName = removeAvidNewSuffixes(
    clipName.replace(/^\*\s*(?:FROM|TO)\s+CLIP\s+NAME\s*:?\s*/i, "")
  );

  // ARCHIVAL PRECEDENCE RULE:
  // Column B is the original event Reel and Column J is the selected Avid
  // clip-name comment. If exactly one of those values is an archival filename,
  // the archival value always wins. This happens before every delete, audio,
  // classification, and Review rule, so a generated effect/subclip name can
  // never replace or cause the removal of an identifiable archival source.
  const originalIsArchival = isArchival(originalReel);
  const commentIsArchival = isArchival(clipName);

  if (originalIsArchival !== commentIsArchival) {
    return originalIsArchival ? originalReel : clipName;
  }

  // A FREEZE FRAME note is Avid effect metadata, never the source filename.
  // For every freeze-frame event, retain the authoritative event Reel before
  // deletion, classification, review, or Excel export. The hidden event flag
  // also protects the row from all automatic V-track delete rules.
  if (event?.freezeFrame || isFreezeFrameEffect(clipName)) {
    if (originalReel) return originalReel;
  }

  // Some Avid exports contain malformed clip-name comments beginning with "=",
  // for example:
  //   =_AL_E_S_92-CRUSH_MKT RAILROAD_3FBKF7K.NEW.01
  //
  // The actual event Reel on the EDL line is the authoritative filename and
  // already contains the missing ARC number or other source prefix. Do not try
  // to classify the malformed comment. Replace it with the event Reel before
  // deletion, classification, review, or Excel export.
  if (/^=/.test(clipName)) {
    if (originalReel) return originalReel;

    // Extremely defensive fallback for an EDL that has no usable Reel field.
    // Strip the formula marker so the value cannot be interpreted as a formula.
    return removeAvidNewSuffixes(clipName.slice(1))
      .replace(/^[_\-\s]+/, "")
      .trim();
  }

  // Apply the same Reel-first safety rule to other spreadsheet formula markers.
  if (/^[+@]/.test(clipName)) {
    if (originalReel) return originalReel;
    return clipName.slice(1).trim();
  }

  return removeAvidNewSuffixes(clipName);
}

function buildRows(events) {
  return events.map((e) => [
    e.num,
    repairedClipName(e),
    e.type,
    e.tracks,
    e.srcIn,
    e.srcOut,
    e.dstIn,
    e.dstOut,
    e.srcDur,
    "",
    // Internal-only flag. It is never written to the Excel workbook.
    Boolean(e.freezeFrame || isFreezeFrameEffect(e.comment)),
  ]);
}

function rowToKey(row) {
  return String(row[1]);
}

function isReviewCandidate(row) {
  const reel = row[1];
  if (String(row[3]).trim().toUpperCase() !== "V") return false;
  if (isArchival(reel)) return false;
  if (/_AI/i.test(String(reel))) return false;
  if (isGraphics(reel)) return false;
  if (isTexted(reel)) return false;
  if (isProduction(reel)) return false;
  return true;
}

function buildReviewQueue(rows) {
  const counts = new Map();
  const order = [];
  for (const row of rows) {
    if (!isReviewCandidate(row)) continue;
    const reel = rowToKey(row);
    if (!counts.has(reel)) {
      counts.set(reel, 0);
      order.push(reel);
    }
    counts.set(reel, counts.get(reel) + 1);
  }
  return order.map((reel) => ({ reel, count: counts.get(reel) }));
}

function populateCategorySelect() {
  $("reviewCategory").innerHTML = "";
  for (const category of REVIEW_CATEGORIES) {
    const option = document.createElement("option");
    option.value = category;
    option.textContent = category;
    $("reviewCategory").appendChild(option);
  }
}

function snapshot() {
  state.history.push({
    rows: state.rows.map((r) => [...r]),
    reviewIndex: state.reviewIndex,
    classified: state.history.classified,
    deleted: state.history.deleted,
    skipped: state.history.skipped,
  });
}

function currentCounts() {
  let classified = 0, deleted = 0, skipped = 0;
  for (const h of state.history) {
    if (h.meta) {
      classified = h.meta.classified;
      deleted = h.meta.deleted;
      skipped = h.meta.skipped;
    }
  }
  return { classified, deleted, skipped };
}

function saveHistoryWithMeta() {
  const counts = currentCounts();
  state.history.push({
    rows: state.rows.map((r) => [...r]),
    reviewIndex: state.reviewIndex,
    meta: counts,
  });
}

let classifiedCount = 0;
let deletedCount = 0;
let skippedCount = 0;

function updateReviewStats() {
  $("reviewStatus").textContent = `Assigned: ${classifiedCount}   Deleted: ${deletedCount}   Skipped: ${skippedCount}`;
}

function showReviewItem() {
  if (state.reviewIndex >= state.reviewQueue.length) {
    void finishAndDownload();
    return;
  }

  const item = state.reviewQueue[state.reviewIndex];
  $("reviewCount").textContent = `${state.reviewIndex + 1} / ${state.reviewQueue.length}`;
  $("reviewFilename").textContent = item.reel;
  $("occurrenceText").textContent = `This Reel appears ${item.count} time${item.count === 1 ? "" : "s"}.`;
  $("backButton").disabled = state.reviewIndex === 0;
  $("reviewCategory").value = "Production Shot Footage";
  updateReviewStats();
}

function applyReviewDecision(reel, decision) {
  const next = [];
  let changed = 0;
  let deleted = 0;
  for (const row of state.rows) {
    if (String(row[1]) !== reel) {
      next.push(row);
      continue;
    }
    if (decision === "Delete") {
      deleted++;
      continue;
    }
    const copy = [...row];
    copy[2] = decision;
    next.push(copy);
    changed++;
  }
  state.rows = next;
  return { changed, deleted };
}

async function readSelectedEDL() {
  const file = $("edlFile").files[0];
  if (!file) throw new Error("Please select an EDL.");
  state.originalEdlName = file.name;
  const text = await file.text();
  return parseEDL(text);
}

async function createDocument() {
  try {
    if (saveToDriveEnabled()) {
      if (!state.google.accessToken) {
        throw new Error("Connect Google Drive before creating the document, or turn off Google Drive saving.");
      }
      if (!state.google.folderId) {
        throw new Error("Choose the Google Drive folder where the cleaned native Google Sheet should be saved.");
      }
    }

    state.finishing = false;
    state.lastWorkbook = null;
    state.lastOutputName = "";
    state.google.sheetId = "";
    state.google.sheetUrl = "";
    state.google.sheetName = "";
    resetDriveCompletion();
    $("completeCard").classList.add("hidden");

    setStatus("Reading EDL...", 10);
    state.events = await readSelectedEDL();
    if (!state.events.length) throw new Error("No EDL events were found.");

    setStatus("Cleaning EDL...", 35);
    let rows = buildRows(state.events);
    let result;

    [rows, result] = removeNonArchivalAudio(rows);
    const audioRemoved = result;

    setStatus("Removing effects...", 50);
    [rows, result] = removeUnwantedV(rows);
    const vRemoved = result;

    setStatus("Removing duplicate audio...", 60);
    [rows, result] = removeDuplicateArchivalAudio(rows);
    const duplicateAudioRemoved = result;

    setStatus("Classifying material...", 72);
    for (const row of rows) {
      row[2] = classify(row[1], row[2]);
    }

    state.rows = rows;
    state.reviewQueue = buildReviewQueue(rows);
    state.reviewIndex = 0;
    state.history = [];
    classifiedCount = 0;
    deletedCount = 0;
    skippedCount = 0;

    state.stats = {
      original: state.events.length,
      audioRemoved,
      vRemoved,
      duplicateAudioRemoved,
      reviewItems: state.reviewQueue.length,
    };

    $("setupCard").classList.add("hidden");

    if (!state.reviewQueue.length) {
      setStatus("Creating document...", 90);
      void finishAndDownload();
      return;
    }

    setStatus(`Review required - ${state.reviewQueue.length} items`, 80);
    $("reviewCard").classList.remove("hidden");
    showReviewItem();
  } catch (error) {
    setStatus("Error");
    alert(error.message || String(error));
  }
}

function goBack() {
  if (state.reviewIndex <= 0) return;
  if (!state.history.length) {
    state.reviewIndex--;
    showReviewItem();
    return;
  }
  const last = state.history.pop();
  state.rows = last.rows.map((r) => [...r]);
  state.reviewIndex = last.reviewIndex;
  classifiedCount = last.meta?.classified ?? classifiedCount;
  deletedCount = last.meta?.deleted ?? deletedCount;
  skippedCount = last.meta?.skipped ?? skippedCount;
  showReviewItem();
}

function assignRows() {
  if (state.reviewIndex >= state.reviewQueue.length) return;
  saveHistoryWithMeta();
  const reel = state.reviewQueue[state.reviewIndex].reel;
  const decision = $("reviewCategory").value;
  const result = applyReviewDecision(reel, decision);
  classifiedCount += result.changed;
  deletedCount += result.deleted;
  state.reviewIndex++;
  showReviewItem();
}

function deleteRows() {
  if (state.reviewIndex >= state.reviewQueue.length) return;
  saveHistoryWithMeta();
  const reel = state.reviewQueue[state.reviewIndex].reel;
  const result = applyReviewDecision(reel, "Delete");
  deletedCount += result.deleted;
  state.reviewIndex++;
  showReviewItem();
}

function skipRows() {
  if (state.reviewIndex >= state.reviewQueue.length) return;
  saveHistoryWithMeta();
  skippedCount++;
  state.reviewIndex++;
  showReviewItem();
}

function skipAllRows() {
  if (state.reviewIndex >= state.reviewQueue.length) return;
  saveHistoryWithMeta();
  skippedCount += state.reviewQueue.length - state.reviewIndex;
  state.reviewIndex = state.reviewQueue.length;
  void finishAndDownload();
}

function buildWorkbook() {
  const data = workbookArrays();
  const wb = XLSX.utils.book_new();
  const wsOriginal = XLSX.utils.aoa_to_sheet(data.original);
  const wsClean = XLSX.utils.aoa_to_sheet(data.cleaned);

  XLSX.utils.book_append_sheet(wb, wsOriginal, "EDL");
  XLSX.utils.book_append_sheet(wb, wsClean, "EDL - Cleaned");
  return wb;
}

async function finishAndDownload() {
  if (state.finishing) return;
  state.finishing = true;

  try {
    const wb = buildWorkbook();
    const name = outputFileName();
    state.lastWorkbook = wb;
    state.lastOutputName = name;

    // The local Excel is always created first. Google Drive is optional and
    // cannot block the core EDL Cleaner output.
    XLSX.writeFile(wb, name);

    $("reviewCard").classList.add("hidden");
    $("completeCard").classList.remove("hidden");
    const s = state.stats || {};
    $("completeSummary").textContent = `The document was created as ${name}. ${s.original ?? 0} original events were read; ${s.audioRemoved ?? 0} non-archival audio rows, ${s.vRemoved ?? 0} unwanted V rows, and ${s.duplicateAudioRemoved ?? 0} duplicate archival audio rows were removed. ${classifiedCount} rows were classified during review, ${deletedCount} were deleted, and ${skippedCount} were skipped.`;

    if (saveToDriveEnabled()) {
      $("driveResult").className = "drive-result";
      $("driveResultTitle").textContent = "Saving to Google Drive…";
      $("driveResultText").textContent = "Creating the native Google Sheet and writing the EDL and EDL - Cleaned tabs.";
      setStatus("Saving Google Sheet…", 94);

      try {
        const result = await createNativeGoogleSheet();
        showDriveSuccess(result);
      } catch (error) {
        console.error("Google Drive save failed", error);
        showDriveError(error);
      }
    } else {
      resetDriveCompletion();
    }

    setStatus("Hwaiting!", 100);
  } finally {
    state.finishing = false;
  }
}

function downloadExcelAgain() {
  if (!state.lastWorkbook) return;
  XLSX.writeFile(state.lastWorkbook, state.lastOutputName || outputFileName());
}

function startOver() {
  state.events = [];
  state.rows = [];
  state.reviewQueue = [];
  state.reviewIndex = 0;
  state.history = [];
  state.originalEdlName = "";
  state.finishing = false;
  state.lastWorkbook = null;
  state.lastOutputName = "";
  state.google.sheetId = "";
  state.google.sheetUrl = "";
  state.google.sheetName = "";
  classifiedCount = 0;
  deletedCount = 0;
  skippedCount = 0;
  $("edlFile").value = "";
  $("outputName").value = "EDL_Cleaned.xlsx";
  $("reviewCard").classList.add("hidden");
  $("completeCard").classList.add("hidden");
  $("setupCard").classList.remove("hidden");
  resetDriveCompletion();
  updateDriveControls();
  setStatus("Ready", 0);
}

function handleDevelopmentToolClick(event) {
  event.preventDefault();
  const card = event.currentTarget;
  const toolName = card.querySelector("strong")?.textContent || "This Lovely Runner tool";
  const sheetMessage = state.google.sheetId
    ? "The cleaned Google Sheet connection is saved in the current Lovely Runner workspace and will be handed to this tool when it is activated."
    : "Create a cleaned Google Sheet first if you want future tools to inherit it automatically.";
  alert(`${toolName} is currently in development.\n\n${sheetMessage}`);
}

const versionTag = $("edlCleanerVersion");
if (versionTag) versionTag.textContent = EDL_CLEANER_VERSION;
console.info(`[EDL Cleaner] Build ${EDL_CLEANER_VERSION} loaded`);

populateCategorySelect();
$("createButton").addEventListener("click", createDocument);
$("backButton").addEventListener("click", goBack);
$("assignButton").addEventListener("click", assignRows);
$("deleteButton").addEventListener("click", deleteRows);
$("skipButton").addEventListener("click", skipRows);
$("skipAllButton").addEventListener("click", skipAllRows);
$("startOverButton").addEventListener("click", startOver);
$("downloadAgainButton").addEventListener("click", downloadExcelAgain);
$("retryDriveButton").addEventListener("click", () => { void retryGoogleDriveSave(); });
$("copySheetLinkButton").addEventListener("click", () => { void copyGoogleSheetLink(); });
$("saveToDrive").addEventListener("change", updateDriveControls);
$("driveConnectButton").addEventListener("click", () => { void connectGoogleDrive(); });
$("chooseFolderButton").addEventListener("click", () => { void openGoogleFolderPicker(); });
$("useMyDriveRootButton").addEventListener("click", useMyDriveRoot);
$("changeFolderButton").addEventListener("click", () => { void openGoogleFolderPicker(); });
$("driveDisconnectButton").addEventListener("click", disconnectGoogleDrive);
$("pickerRecoveryButton").addEventListener("click", () => {
  closeGoogleFolderPicker(
    "Folder picker closed. If it showed ‘API developer key is invalid,’ add this site and https://docs.google.com/* to the API key’s website restrictions, and allow the Google Picker and Drive APIs. You can use My Drive now without the picker."
  );
});
document.querySelectorAll(".in-development").forEach((card) => {
  card.addEventListener("click", handleDevelopmentToolClick);
});
$("closeButton").addEventListener("click", () => {
  window.close();
  setStatus("You can close this browser tab/window.");
});
$("outputName").addEventListener("input", (e) => {
  state.outputName = e.target.value;
});
$("edlFile").addEventListener("change", () => {
  const file = $("edlFile").files[0];
  if (!file) return;
  state.originalEdlName = file.name;
  if (!$("outputName").value.trim() || $("outputName").value === "EDL_Cleaned.xlsx") {
    const baseName = file.name.replace(/\.(?:edl|txt)$/i, "");
    $("outputName").value = `${baseName}_Cleaned.xlsx`;
    state.outputName = $("outputName").value;
  }
});

updateNextToolLinks();
initializeGoogleIntegration();
