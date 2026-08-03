/**
 * Thermo Fisher Connect Office - Search, Viewer handoff, and scientific import controller
 * Version: 0.8.0.7
 * Created: 2026-08-01
 *
 * Uses Chrome external messaging with the page-independent extension service
 * worker. Office.js is used only to insert user-selected data.
 */

"use strict";

const Model = globalThis.ELNLightOneNoteModel;
const bridgeIndicator = document.getElementById("bridge-indicator");
const bridgeStatus = document.getElementById("bridge-status");
const connectSignInButton = document.getElementById("connect-sign-in");
const extensionIdInput = document.getElementById("extension-id");
const searchQuery = document.getElementById("search-query");
const resultsElement = document.getElementById("results");
const resultCount = document.getElementById("result-count");
const resultsTitle = document.getElementById("results-title");
const resultOrder = document.getElementById("result-order");
const importPanel = document.getElementById("import-panel");
const toast = document.getElementById("toast");
const transferPanel = document.getElementById("transfer-status-panel");
const transferStatusText = document.getElementById("transfer-status-text");
const favouriteInstrumentsElement = document.getElementById("favourite-instruments");
const instrumentListPanel = document.getElementById("instrument-list-panel");
const instrumentListElement = document.getElementById("instrument-list");
const instrumentFilter = document.getElementById("instrument-filter");
const instrumentOrder = document.getElementById("instrument-order");
const telemetryPanel = document.getElementById("telemetry-panel");
const newFilePicker = document.getElementById("new-file-picker");
const newFileDestination = document.getElementById("new-file-destination");
const uploadFolderStatus = document.getElementById("upload-folder-status");
const uploadNewFileButton = document.getElementById("upload-new-file");
let officeReady = false;
let officeHost = null;
let awaitingConnectLogin = false;
let loginCheckInFlight = false;
let currentSearchAssets = [];
let filteredAssets = [];
let currentPage = 1;
const RESULTS_PER_PAGE = 12;
const VISUAL_SEARCH_TERMS = "png,jpg,jpeg,gif,webp,bmp,svg,tif,tiff,pdf";
const SNAPSHOT_FOLDER_NAME = "Analytical Data Viewer : Trace captures";
const MAX_SNAPSHOT_FOLDERS = 4;
const MAX_SNAPSHOT_ROOT_TREES = 12;
let importedEnvelope = null;
let selectedTraceBranchIndex = -1;
let snapshotFolderCache = null;
let snapshotDiscoverySeedRows = [];
let lastExcelTraceInsertion = null;
let toastTimer = null;
let writeConfirmationResolver = null;
let favouritesLoaded = false;
let instrumentListLoaded = false;
let currentInstrumentRows = [];
let instrumentListLoadingPromise = null;
let instrumentRenderFrame = null;
let activeInstrumentStatusRequests = 0;
const instrumentStatusWaiters = [];
let selectedTelemetryInstrument = null;
let selectedTelemetryStreams = [];
let telemetryHistory = null;
let uploadFolderCache = null;
let uploadFoldersLoadingPromise = null;
let developerClicks = [];
const statusCache = new Map();

const EXPORT_REMOVED_ACCESS_CONTEXT_KEY = /^(?:sharedwith.*|permissions?|permissionid|acl|access(?:role|right|rights|level)?|owner(?:pid|id|role|email|user|username)?|createdby.*|modifiedby.*|uploadedby.*|collaborators?|tenant(?:id)?|user(?:name|id|email)|email)$/i;
const EXPORT_EMAIL_ADDRESS = /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/i;

// Defence in depth: sanitize the scientific envelope again in the task pane so
// an older extension response cannot place access-sharing PII into Office or a
// downloaded JSON dataset.
function sanitizeScientificDataset(value, depth = 0, seen = new WeakSet()) {
  if (depth > 100) return "[depth-limit]";
  if (typeof value === "string" && EXPORT_EMAIL_ADDRESS.test(value)) return "[personal-data-redacted]";
  if (value === null || typeof value !== "object") return value;
  if (seen.has(value)) return "[circular]";
  seen.add(value);
  if (Array.isArray(value)) return value.map((item) => sanitizeScientificDataset(item, depth + 1, seen));
  const output = {};
  for (const [key, child] of Object.entries(value)) {
    if (EXPORT_REMOVED_ACCESS_CONTEXT_KEY.test(key)) continue;
    output[key] = sanitizeScientificDataset(child, depth + 1, seen);
  }
  return output;
}

function showToast(message) {
  toast.textContent = message;
  toast.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { toast.hidden = true; }, 5000);
}

function renderTransferStatus(status) {
  if (!status) return;
  transferPanel.hidden = false;
  transferPanel.dataset.state = status.state || "unknown";
  const safeTransport = [
    status.transferMode ? `mode ${status.transferMode}` : null,
    Number.isInteger(status.uploadedParts) && Number.isInteger(status.totalParts) ? `parts ${status.uploadedParts}/${status.totalParts}` : null,
    status.transferHost ? `host ${status.transferHost}` : null,
    Array.isArray(status.authorizedHeaderNames) && status.authorizedHeaderNames.length ? `authorized headers ${status.authorizedHeaderNames.join(", ")}` : null,
    Array.isArray(status.brokerFieldNames) && status.brokerFieldNames.length ? `broker fields ${status.brokerFieldNames.join(", ")}` : null
  ].filter(Boolean);
  const parts = [status.state, status.stage, status.fileName, status.byteLength ? Model.formatBytes(status.byteLength) : null, ...safeTransport, status.message].filter(Boolean);
  transferStatusText.textContent = parts.join(" · ");
}

async function refreshTransferStatus() {
  const response = await sendExtensionMessage({ type: "ELN_LIGHT_GET_TRANSFER_STATUS" });
  renderTransferStatus(response.transferStatus);
  return response.transferStatus;
}

function requestWriteConfirmation(message, options = {}) {
  if (writeConfirmationResolver) writeConfirmationResolver(false);
  document.getElementById("write-confirmation-title").textContent = options.title || "Confirm Connect upload";
  document.getElementById("write-confirmation-text").textContent = message;
  document.getElementById("write-confirmation-hint").textContent = options.hint || "This creates a version-controlled asset in Connect.";
  document.getElementById("confirm-write").textContent = options.confirmLabel || "Confirm upload";
  document.getElementById("write-confirmation").hidden = false;
  return new Promise((resolve) => { writeConfirmationResolver = resolve; });
}

function finishWriteConfirmation(confirmed) {
  document.getElementById("write-confirmation").hidden = true;
  const resolve = writeConfirmationResolver;
  writeConfirmationResolver = null;
  resolve?.(confirmed);
}

function extensionId() {
  const value = extensionIdInput.value.trim();
  if (!/^[a-p]{32}$/.test(value)) throw new Error("Enter the 32-character Thermo Fisher Connect Bridge extension ID.");
  return value;
}

function sendExtensionMessage(message) {
  if (globalThis.ELNLightMockBridge) return globalThis.ELNLightMockBridge.handle(message).then((response) => {
    if (!response?.ok) throw new Error(response?.error || "Local verification bridge rejected the request.");
    return response;
  });
  return new Promise((resolve, reject) => {
    if (!globalThis.chrome?.runtime?.sendMessage) {
      reject(new Error("Open this add-in in Chrome with Thermo Fisher Connect Bridge installed."));
      return;
    }
    chrome.runtime.sendMessage(extensionId(), message, (response) => {
      const runtimeError = chrome.runtime.lastError;
      if (runtimeError) reject(new Error(runtimeError.message));
      else if (!response?.ok) reject(new Error(response?.error || "Thermo Fisher Connect Bridge rejected the request."));
      else resolve(response);
    });
  });
}

function setConnectLoginRequired(message = "Complete sign-in in the new Connect tab, then return here. This pane will check automatically.") {
  awaitingConnectLogin = true;
  connectSignInButton.hidden = false;
  bridgeIndicator.className = "indicator error";
  bridgeStatus.textContent = message;
}

function setConnectLoginAvailable() {
  awaitingConnectLogin = false;
  connectSignInButton.hidden = true;
}

async function openConnectLogin() {
  try {
    await sendExtensionMessage({ type: "ELN_LIGHT_OPEN_CONNECT_LOGIN" });
    bridgeStatus.textContent = "Complete sign-in in the new Connect tab, then return here. This pane will check automatically.";
  } catch (error) {
    showToast(String(error.message || error));
  }
}

function textToBase64(value) {
  const bytes = new TextEncoder().encode(value);
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, Math.min(offset + chunkSize, bytes.length)));
  }
  return btoa(binary);
}

function base64ToText(value) {
  const binary = atob(value || "");
  return new TextDecoder().decode(Uint8Array.from(binary, (character) => character.charCodeAt(0)));
}

function base64ToBytes(value) {
  const binary = atob(value || "");
  return Uint8Array.from(binary, (character) => character.charCodeAt(0));
}

function bytesToBase64(bytes) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, Math.min(offset + chunkSize, bytes.length)));
  }
  return btoa(binary);
}

async function mapWithConcurrency(items, concurrency, mapper) {
  let nextIndex = 0;
  const results = new Array(items.length);
  async function worker() {
    while (nextIndex < items.length) {
      const index = nextIndex;
      nextIndex += 1;
      results[index] = await mapper(items[index], index);
    }
  }
  await Promise.all(Array.from({ length: Math.min(concurrency, items.length || 1) }, worker));
  return results;
}

async function uploadFileAsMultipartVersion(asset, file) {
  const initiated = await sendExtensionMessage({
    type: "ELN_LIGHT_MULTIPART_INIT_VERSION",
    confirmWrite: true,
    upload: {
      assetId: asset.assetId,
      fileName: file.name,
      contentType: file.type || "application/octet-stream",
      byteLength: file.size
    }
  });
  renderTransferStatus(initiated.transferStatus);
  const { transferId, partSize, totalParts } = initiated.multipart;
  const partNumbers = Array.from({ length: totalParts }, (_, index) => index + 1);
  await mapWithConcurrency(partNumbers, 3, async (partNumber) => {
    const start = (partNumber - 1) * partSize;
    const end = Math.min(file.size, start + partSize);
    const partBytes = new Uint8Array(await file.slice(start, end).arrayBuffer());
    const response = await sendExtensionMessage({
      type: "ELN_LIGHT_MULTIPART_UPLOAD_PART",
      part: { transferId, partNumber, bodyBase64: bytesToBase64(partBytes) }
    });
    renderTransferStatus(response.transferStatus);
    return response.partResult;
  });
  const completed = await sendExtensionMessage({
    type: "ELN_LIGHT_MULTIPART_COMPLETE_VERSION",
    multipart: { transferId }
  });
  renderTransferStatus(completed.transferStatus);
  return completed;
}

async function uploadFileAsNewMultipartAsset(folder, file) {
  const initiated = await sendExtensionMessage({
    type: "ELN_LIGHT_MULTIPART_INIT_FILE",
    confirmWrite: true,
    upload: {
      parentAssetId: folder.assetId,
      fileName: file.name,
      contentType: file.type || "application/octet-stream",
      byteLength: file.size
    }
  });
  renderTransferStatus(initiated.transferStatus);
  const { transferId, partSize, totalParts } = initiated.multipart;
  const partNumbers = Array.from({ length: totalParts }, (_, index) => index + 1);
  await mapWithConcurrency(partNumbers, 3, async (partNumber) => {
    const start = (partNumber - 1) * partSize;
    const end = Math.min(file.size, start + partSize);
    const partBytes = new Uint8Array(await file.slice(start, end).arrayBuffer());
    const response = await sendExtensionMessage({
      type: "ELN_LIGHT_MULTIPART_UPLOAD_PART",
      part: { transferId, partNumber, bodyBase64: bytesToBase64(partBytes) }
    });
    renderTransferStatus(response.transferStatus);
    return response.partResult;
  });
  const completed = await sendExtensionMessage({
    type: "ELN_LIGHT_MULTIPART_COMPLETE_FILE",
    multipart: { transferId }
  });
  renderTransferStatus(completed.transferStatus);
  return completed;
}

function refreshNewFileUploadAvailability() {
  const selected = newFileDestination.selectedOptions[0];
  uploadNewFileButton.disabled = !newFilePicker.files?.[0] || !selected?.value || selected.disabled;
}

function folderRowsFromTreePayload(payload) {
  const roots = Array.isArray(payload) ? payload : [payload];
  return roots.flatMap((root) => Model.flattenFolderTree(root));
}

async function loadUploadDestinationFolders() {
  if (uploadFoldersLoadingPromise) return uploadFoldersLoadingPromise;
  uploadFoldersLoadingPromise = loadUploadDestinationFoldersInternal();
  try { return await uploadFoldersLoadingPromise; }
  finally { uploadFoldersLoadingPromise = null; }
}

async function loadUploadDestinationFoldersInternal() {
  const trigger = document.getElementById("load-upload-folders");
  trigger.disabled = true;
  trigger.textContent = "Loading…";
  uploadFolderStatus.textContent = "Loading Connect storage roots. Large accounts can take about 30 seconds on first use…";
  try {
    if (!uploadFolderCache) {
      const rootPayload = await apiRequest({ pathAndQuery: "/dhap/dm/svc/api/v3/user/assets/" });
      const roots = assetRows(rootPayload).filter((asset) => asset?.assetId && String(asset.type || "").toUpperCase() === "FOLDER");
      const folderMaps = await mapWithConcurrency(roots, 2, async (root, index) => {
        uploadFolderStatus.textContent = `Loading destination tree ${index + 1}/${roots.length}…`;
        const safeRootId = encodeURIComponent(root.assetId).replace(/%3A/gi, ":");
        const tree = await apiRequest({ pathAndQuery: `/dhap/dm/svc/api/v3/user/assets/${safeRootId}/tree` });
        const rows = folderRowsFromTreePayload(tree);
        if (!rows.some((row) => row.assetId === root.assetId)) {
          rows.unshift(...Model.flattenFolderTree({ ...root, children: [] }));
        }
        return rows;
      });
      const deduplicated = new Map();
      for (const row of folderMaps.flat()) if (row.assetId && !deduplicated.has(row.assetId)) deduplicated.set(row.assetId, row);
      uploadFolderCache = [...deduplicated.values()].sort((left, right) => left.path.localeCompare(right.path, undefined, { sensitivity: "base" }));
    }
    newFileDestination.replaceChildren(new Option("Choose a destination folder", ""));
    for (const folder of uploadFolderCache) {
      const option = new Option(`${"  ".repeat(Math.min(folder.depth, 8))}${folder.path}`, folder.assetId);
      option.disabled = folder.writable === false;
      if (option.disabled) option.textContent += " — read only";
      newFileDestination.append(option);
    }
    newFileDestination.disabled = uploadFolderCache.length === 0;
    const writableCount = uploadFolderCache.filter((folder) => folder.writable !== false).length;
    uploadFolderStatus.textContent = `${uploadFolderCache.length} folders loaded; ${writableCount} accept uploads according to the permissions returned by Connect.`;
    refreshNewFileUploadAvailability();
  } catch (error) {
    uploadFolderStatus.textContent = `Destination folders unavailable: ${String(error.message || error)}`;
    showToast(String(error.message || error));
  } finally {
    trigger.disabled = false;
    trigger.textContent = uploadFolderCache ? "Refresh destinations" : "Load destinations";
  }
}

function ensureUploadDestinationsLoaded() {
  if (uploadFolderCache || uploadFoldersLoadingPromise) return;
  loadUploadDestinationFolders().then(() => {
    newFileDestination.focus();
    showToast("Upload destinations are ready. Choose a folder.");
  }).catch(() => {});
}

async function uploadNewFile() {
  const file = newFilePicker.files?.[0];
  const folder = uploadFolderCache?.find((candidate) => candidate.assetId === newFileDestination.value);
  if (!file || !folder || folder.writable === false) { showToast("Choose a local file and a writable destination folder."); return; }
  const confirmed = await requestWriteConfirmation(
    `Create ${file.name} (${Model.formatBytes(file.size)}) in ${folder.path}?`,
    {
      title: "Upload a new Connect file?",
      hint: "This creates a new version-controlled asset. It does not replace any existing file.",
      confirmLabel: "Upload new file"
    }
  );
  if (!confirmed) return;
  uploadNewFileButton.disabled = true;
  try {
    const completed = await uploadFileAsNewMultipartAsset(folder, file);
    const result = completed.uploadResult;
    showToast(`Created ${result.fileName} as Connect asset ${result.assetId}, version ${result.assetVersion}.`);
    newFilePicker.value = "";
  } catch (error) {
    if (error?.transferStatus) renderTransferStatus(error.transferStatus);
    showToast(String(error.message || error));
  } finally { refreshNewFileUploadAvailability(); }
}

async function apiRequest({ method = "GET", pathAndQuery, body = null }) {
  const headers = { accept: "application/json" };
  let bodyBase64 = "";
  if (body !== null) {
    headers["content-type"] = "application/json";
    bodyBase64 = textToBase64(JSON.stringify(body));
  }
  const result = await sendExtensionMessage({ type: "ELN_LIGHT_API_REQUEST", request: { method, pathAndQuery, headers, bodyBase64 } });
  const response = result.proxyResponse;
  const responseText = base64ToText(response?.bodyBase64);
  const finalPath = String(response?.finalPath || "");
  const finalOrigin = String(response?.finalOrigin || "");
  const contentType = String(response?.headers?.["content-type"] || "");
  const redirectedToLogin = response?.redirected && (finalOrigin !== "https://apps.thermofisher.com" || /\/(?:login|auth|identity|oidc)(?:\/|$)/i.test(finalPath));
  const apiReturnedHtml = /text\/html/i.test(contentType);
  if (response?.status === 401 || redirectedToLogin || apiReturnedHtml) {
    setConnectLoginRequired("Connect is signed in in the browser, but the bridge could not validate that session. Keep the Connect tab open, then select Check again.");
    const error = new Error("The bridge could not validate the Connect browser session. Keep the signed-in Connect tab open and try again.");
    error.code = "CONNECT_SESSION_UNAVAILABLE";
    throw error;
  }
  if (!response || response.status < 200 || response.status >= 300) throw new Error(`Thermo Fisher returned HTTP ${response?.status || "unknown"}.`);
  setConnectLoginAvailable();
  try { return JSON.parse(responseText); } catch { throw new Error("Thermo Fisher returned a non-JSON response."); }
}

function instrumentRows(payload) {
  if (Array.isArray(payload)) return payload;
  for (const key of ["favoriteDevice", "userDeviceDetailsList", "deviceList", "devices", "items"]) {
    if (Array.isArray(payload?.[key])) return payload[key];
  }
  return [];
}

function instrumentId(instrument) {
  return String(instrument?.deviceId || instrument?.id || "").trim();
}

function instrumentName(instrument) {
  return String(instrument?.deviceName || instrument?.instrumentName || instrument?.name || instrument?.serialNumber || "Unnamed instrument");
}

function instrumentUpdatedAt(instrument) {
  const candidate = instrument?.lastModified || instrument?.updatedAt || instrument?.modifiedAt || instrument?.metadata?.lastModified || instrument?.metadata?.updatedAt;
  const numeric = Number(candidate);
  if (Number.isFinite(numeric) && numeric > 0) return numeric;
  const parsed = Date.parse(candidate);
  return Number.isFinite(parsed) ? parsed : 0;
}

function instrumentStatusLabel(status) {
  return String(status?.overallStatus || status?.deviceStatus || status?.connectivityStatus || "Unknown").trim() || "Unknown";
}

function instrumentNativeUrl(instrument) {
  const metadata = instrument?.metadata && typeof instrument.metadata === "object" ? instrument.metadata : {};
  const candidates = [instrument?.detailsApplicationUrl, instrument?.applicationUrl, instrument?.webUrl, metadata.detailsApplicationUrl, metadata.applicationUrl, metadata.webUrl, metadata.moreInfoUrl];
  for (const candidate of candidates) {
    try {
      const url = new URL(candidate);
      if (url.origin === "https://apps.thermofisher.com" && url.pathname.startsWith("/apps/")) return url.href;
    } catch { /* Route metadata is optional. */ }
  }
  const type = String(instrument?.deviceType || instrument?.type || "").toLowerCase();
  if (type.includes("momentum")) return `https://apps.thermofisher.com/apps/lem/#/momentum?deviceId=${encodeURIComponent(instrumentId(instrument))}`;
  return "https://apps.thermofisher.com/apps/lem/";
}

function openInstrumentInConnect(instrument) {
  window.open(instrumentNativeUrl(instrument), "_blank", "noopener,noreferrer");
}

async function loadInstrumentStatus(instrument) {
  const deviceId = instrumentId(instrument);
  if (!deviceId) return { overallStatus: "Unknown" };
  if (statusCache.has(deviceId)) return statusCache.get(deviceId);
  try {
    const status = await apiRequest({ pathAndQuery: `/api/let-csm-overall-status-processor/v1/status/${encodeURIComponent(deviceId)}` });
    statusCache.set(deviceId, status);
    return status;
  } catch {
    const unavailable = { overallStatus: "Unknown" };
    statusCache.set(deviceId, unavailable);
    return unavailable;
  }
}

function renderInstrumentCard(instrument) {
  const card = document.createElement("article");
  card.className = "instrument-card";
  card.dataset.deviceId = instrumentId(instrument);
  const status = instrument.__status || { overallStatus: "Unknown" };
  const label = instrumentStatusLabel(status);
  const statusClass = /alarm/i.test(label) ? "alarming" : /warn/i.test(label) ? "warning" : /normal/i.test(label) ? "normal" : "";
  const name = instrumentName(instrument);
  const type = instrument.deviceType || instrument.type || "Device";
  const details = [instrument.model, instrument.serialNumber ? `S/N ${instrument.serialNumber}` : null].filter(Boolean).join(" · ");
  const header = document.createElement("div");
  header.className = "instrument-card-header";
  const title = document.createElement("div");
  const h3 = document.createElement("h3");
  h3.textContent = name;
  const subtitle = document.createElement("p");
  subtitle.textContent = [type, details].filter(Boolean).join(" · ");
  title.append(h3, subtitle);
  const badge = document.createElement("span");
  badge.className = `instrument-status ${statusClass}`.trim();
  badge.textContent = label;
  header.append(title, badge);
  const statusDetail = document.createElement("p");
  statusDetail.textContent = [status.deviceStatus && `Device ${status.deviceStatus}`, status.monitorStatus && `Monitor ${status.monitorStatus}`, status.connectivityStatus && `Connectivity ${status.connectivityStatus}`].filter(Boolean).join(" · ") || "No additional status reported.";
  const actions = document.createElement("div");
  actions.className = "instrument-actions";
  const telemetry = document.createElement("button");
  telemetry.type = "button";
  telemetry.textContent = "Telemetry";
  telemetry.addEventListener("click", () => openTelemetryStreams(instrument).catch((error) => showToast(String(error.message || error))));
  const moreInfo = document.createElement("button");
  moreInfo.type = "button";
  moreInfo.className = "secondary";
  moreInfo.textContent = "More info…";
  moreInfo.addEventListener("click", () => openInstrumentInConnect(instrument));
  actions.append(telemetry, moreInfo);
  card.append(header, statusDetail, actions);
  return card;
}

function renderInstrumentRows(target, rows, emptyMessage) {
  target.replaceChildren();
  if (!rows.length) {
    const empty = document.createElement("div");
    empty.className = "empty-card";
    empty.textContent = emptyMessage;
    target.append(empty);
    return;
  }
  rows.forEach((instrument) => target.append(renderInstrumentCard(instrument)));
}

async function withVisibleStatuses(rows) {
  return mapWithConcurrency(rows, 3, async (instrument) => ({ ...instrument, __status: await loadInstrumentStatus(instrument) }));
}

async function loadFavouriteInstruments() {
  if (favouritesLoaded) return;
  favouriteInstrumentsElement.innerHTML = '<div class="empty-card">Loading the three Connect favourites…</div>';
  try {
    const favorites = await apiRequest({ pathAndQuery: "/dconnect/api/v1/user/getfavorites" });
    let rows = [...instrumentRows(favorites), ...(Array.isArray(favorites?.favoriteInstrument) ? favorites.favoriteInstrument : [])].slice(0, 3);
    if (!rows.length) {
      const accessible = await apiRequest({ pathAndQuery: "/api/dccollections/v1/user/devices" });
      rows = instrumentRows(accessible).slice(0, 3);
    }
    renderInstrumentRows(favouriteInstrumentsElement, await withVisibleStatuses(rows), "No favourite instruments were returned by Connect.");
    favouritesLoaded = true;
  } catch (error) {
    renderInstrumentRows(favouriteInstrumentsElement, [], `Favourite instruments unavailable: ${error.message || error}`);
  }
}

function filteredInstrumentRows() {
  const query = instrumentFilter.value.trim().toLowerCase();
  let rows = currentInstrumentRows.filter((instrument) => !query || [instrumentName(instrument), instrument.serialNumber, instrument.model, instrument.deviceType, instrument.type].some((value) => String(value || "").toLowerCase().includes(query)));
  if (instrumentOrder.value === "name") rows = [...rows].sort((a, b) => instrumentName(a).localeCompare(instrumentName(b)));
  else if (instrumentOrder.value === "status") rows = [...rows].sort((a, b) => instrumentStatusLabel(a.__status).localeCompare(instrumentStatusLabel(b.__status)));
  else rows = [...rows].sort((a, b) => instrumentUpdatedAt(b) - instrumentUpdatedAt(a) || instrumentName(a).localeCompare(instrumentName(b)));
  return rows;
}

function renderInstrumentPage() {
  renderInstrumentRows(instrumentListElement, filteredInstrumentRows(), "No loaded instruments match the filter.");
}

function scheduleInstrumentRender() {
  if (instrumentRenderFrame !== null) return;
  const schedule = globalThis.requestAnimationFrame || ((callback) => setTimeout(callback, 16));
  instrumentRenderFrame = schedule(() => {
    instrumentRenderFrame = null;
    renderInstrumentPage();
  });
}

async function fetchInstrumentPage(cursor = null) {
  let response;
  try {
    const query = cursor ? `?nextPageKey=${encodeURIComponent(cursor)}` : "";
    response = await apiRequest({ pathAndQuery: `/dconnect/api/v3/user/devicelist${query}` });
  } catch {
    const query = cursor ? `&nextPageKey=${encodeURIComponent(cursor)}` : "";
    response = await apiRequest({ pathAndQuery: `/dconnect/api/v2/user/devicelist?type=All${query}` });
  }
  return response;
}

function appendInstrumentRows(rows) {
  const existing = new Map(currentInstrumentRows.map((instrument) => [instrumentId(instrument), instrument]));
  const appended = [];
  for (const row of rows) {
    const deviceId = instrumentId(row);
    if (!deviceId) continue;
    if (existing.has(deviceId)) Object.assign(existing.get(deviceId), row);
    else {
      const instrument = { ...row };
      existing.set(deviceId, instrument);
      currentInstrumentRows.push(instrument);
      appended.push(instrument);
    }
  }
  return appended;
}

async function hydrateInstrumentStatuses(rows) {
  await Promise.all(rows.map(async (instrument) => {
    if (activeInstrumentStatusRequests >= 4) await new Promise((resolve) => instrumentStatusWaiters.push(resolve));
    activeInstrumentStatusRequests += 1;
    try {
      instrument.__status = await loadInstrumentStatus(instrument);
      scheduleInstrumentRender();
    } finally {
      activeInstrumentStatusRequests -= 1;
      instrumentStatusWaiters.shift()?.();
    }
  }));
}

function nextInstrumentPageKey(response) {
  return response?.nextPageKey || response?.pagination?.nextPageKey || response?.pageInfo?.nextPageKey || null;
}

async function loadAllInstruments() {
  const progress = document.getElementById("instrument-load-status");
  currentInstrumentRows = [];
  instrumentListElement.innerHTML = '<div class="empty-card">Loading accessible instruments…</div>';
  progress.textContent = "Loading instrument list…";
  const seenCursors = new Set();
  const statusTasks = [];
  let cursor = null;
  let pageCount = 0;
  try {
    // Connect's Instrument Center obtains the complete accessible collection
    // in one request. Prefer that native route so tiles appear as quickly as
    // they do in Connect; merge the paginated Device Connect route below to
    // include devices contributed by other collections or account contexts.
    try {
      const collection = await apiRequest({ pathAndQuery: "/api/dccollections/v1/user/devices" });
      const collectionRows = appendInstrumentRows(instrumentRows(collection));
      if (collectionRows.length) {
        renderInstrumentPage();
        progress.textContent = `${currentInstrumentRows.length} instrument${currentInstrumentRows.length === 1 ? "" : "s"} loaded · retrieving statuses…`;
        statusTasks.push(hydrateInstrumentStatuses(collectionRows));
      }
    } catch {
      progress.textContent = "Connect's instrument collection was unavailable; trying the compatibility list…";
    }
    try {
      do {
        const response = await fetchInstrumentPage(cursor);
        pageCount += 1;
        const appended = appendInstrumentRows(instrumentRows(response));
        renderInstrumentPage();
        progress.textContent = `${currentInstrumentRows.length} instrument${currentInstrumentRows.length === 1 ? "" : "s"} loaded · checking for additional devices and retrieving statuses…`;
        if (appended.length) statusTasks.push(hydrateInstrumentStatuses(appended));
        const nextCursor = nextInstrumentPageKey(response);
        if (!nextCursor || seenCursors.has(String(nextCursor))) break;
        seenCursors.add(String(nextCursor));
        cursor = nextCursor;
      } while (pageCount < 250);
    } catch (error) {
      if (!currentInstrumentRows.length) throw error;
      showToast("The native instrument collection loaded, but Connect's additional-device list was unavailable.");
    }
    if (pageCount >= 250 && cursor) showToast("Instrument loading stopped at the 250-page safety limit.");
    await Promise.allSettled(statusTasks);
    renderInstrumentPage();
    progress.textContent = `${currentInstrumentRows.length} accessible instrument${currentInstrumentRows.length === 1 ? "" : "s"} loaded with current status.`;
    instrumentListLoaded = true;
  } catch (error) {
    progress.textContent = currentInstrumentRows.length
      ? `${currentInstrumentRows.length} instruments loaded before Connect stopped returning pages.`
      : "Instrument list unavailable.";
    throw error;
  }
}

async function openInstrumentList() {
  instrumentListPanel.hidden = false;
  if (!instrumentListLoaded && !instrumentListLoadingPromise) {
    instrumentListLoadingPromise = loadAllInstruments().finally(() => { instrumentListLoadingPromise = null; });
  }
  instrumentListPanel.scrollIntoView({ behavior: "smooth", block: "start" });
  await instrumentListLoadingPromise;
}

function collectTelemetryStreams(value, streams = new Map(), depth = 0) {
  if (depth > 7 || value === null || typeof value !== "object") return [...streams.values()];
  if (Array.isArray(value)) {
    value.forEach((child) => collectTelemetryStreams(child, streams, depth + 1));
    return [...streams.values()];
  }
  const metric = value.metricKey || value.metric || value.key;
  const name = value.displayName || value.name || value.label || metric;
  const unit = value.unit || value.units || "";
  if (typeof metric === "string" && metric.trim() && (value.type || value.unit || value.units || /sensor|metric|temp|pressure|speed|status/i.test(String(name)))) {
    streams.set(metric, { metric: metric.trim(), name: String(name || metric), unit: String(unit || ""), type: String(value.type || "number") });
  }
  Object.values(value).forEach((child) => collectTelemetryStreams(child, streams, depth + 1));
  return [...streams.values()];
}

async function hydrateInstrumentMetadata(instrument) {
  if (collectTelemetryStreams(instrument.metadata).length) return instrument;
  const collection = await apiRequest({ pathAndQuery: "/api/dccollections/v1/user/devices" });
  const match = instrumentRows(collection).find((candidate) => instrumentId(candidate) === instrumentId(instrument));
  return match ? { ...instrument, ...match, metadata: { ...(instrument.metadata || {}), ...(match.metadata || {}) } } : instrument;
}

function setTelemetryRange(from, to) {
  const localValue = (date) => {
    const offset = date.getTimezoneOffset() * 60000;
    return new Date(date.getTime() - offset).toISOString().slice(0, 16);
  };
  document.getElementById("telemetry-from").value = localValue(from);
  document.getElementById("telemetry-to").value = localValue(to);
}

async function openTelemetryStreams(instrument) {
  selectedTelemetryInstrument = await hydrateInstrumentMetadata(instrument);
  selectedTelemetryStreams = collectTelemetryStreams(selectedTelemetryInstrument.metadata);
  document.getElementById("telemetry-title").textContent = `${instrumentName(selectedTelemetryInstrument)} · telemetry streams`;
  const container = document.getElementById("telemetry-streams");
  container.replaceChildren();
  if (!selectedTelemetryStreams.length) {
    const empty = document.createElement("div");
    empty.className = "empty-card";
    empty.textContent = "Connect did not report telemetry stream definitions for this instrument.";
    container.append(empty);
  } else {
    selectedTelemetryStreams.forEach((stream, index) => {
      const label = document.createElement("label");
      label.className = "telemetry-stream";
      const input = document.createElement("input");
      input.type = "checkbox";
      input.value = stream.metric;
      input.checked = index < 3;
      const text = document.createElement("span");
      text.textContent = stream.name;
      const detail = document.createElement("small");
      detail.textContent = [stream.metric, stream.unit].filter(Boolean).join(" · ");
      text.append(detail);
      label.append(input, text);
      container.append(label);
    });
  }
  const to = new Date();
  setTelemetryRange(new Date(to.getTime() - 30 * 86400000), to);
  document.getElementById("telemetry-summary").textContent = "No historical values requested.";
  document.getElementById("telemetry-events").replaceChildren();
  document.getElementById("telemetry-table-container").replaceChildren();
  telemetryHistory = null;
  setTelemetryOutputEnabled(false);
  drawTelemetryChart([]);
  telemetryPanel.hidden = false;
  telemetryPanel.scrollIntoView({ behavior: "smooth", block: "start" });
}

function selectedStreamDefinitions() {
  const selected = new Set(Array.from(document.querySelectorAll("#telemetry-streams input:checked"), (input) => input.value));
  return selectedTelemetryStreams.filter((stream) => selected.has(stream.metric));
}

function telemetryUtcRange() {
  const from = new Date(document.getElementById("telemetry-from").value);
  const to = new Date(document.getElementById("telemetry-to").value);
  if (!Number.isFinite(from.getTime()) || !Number.isFinite(to.getTime()) || from >= to) throw new Error("Choose a valid date range with From earlier than To.");
  return { from: from.toISOString().replace(/\.\d{3}Z$/, "Z"), to: to.toISOString().replace(/\.\d{3}Z$/, "Z") };
}

function drawTelemetryChart(series, options = {}) {
  const canvas = options.canvas || document.getElementById("telemetry-chart");
  const context = canvas.getContext("2d");
  const displayWidth = options.displayWidth || Math.max(320, Math.round(canvas.clientWidth || 720));
  const displayHeight = options.displayHeight || Math.max(220, Math.round(displayWidth / 2));
  const pixelRatio = options.pixelRatio || Math.max(1, Number(globalThis.devicePixelRatio) || 1);
  if (canvas.width !== Math.round(displayWidth * pixelRatio) || canvas.height !== Math.round(displayHeight * pixelRatio)) {
    canvas.width = Math.round(displayWidth * pixelRatio);
    canvas.height = Math.round(displayHeight * pixelRatio);
  }
  context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
  context.imageSmoothingEnabled = false;
  context.clearRect(0, 0, displayWidth, displayHeight);
  context.fillStyle = "#fff";
  context.fillRect(0, 0, displayWidth, displayHeight);
  const points = series.flatMap((entry) => entry.points);
  if (!points.length) {
    context.fillStyle = "#68717a";
    context.font = "14px Segoe UI";
    context.fillText("Request a selected time/value stream to draw historical telemetry.", 28, 48);
    return;
  }
  const left = 72, right = 18, top = 58, bottom = 68;
  const minX = Math.min(...points.map((point) => point.time));
  const maxX = Math.max(...points.map((point) => point.time));
  const minY = Math.min(...points.map((point) => point.value));
  const maxY = Math.max(...points.map((point) => point.value));
  const xScale = (value) => left + ((value - minX) / Math.max(1, maxX - minX)) * (displayWidth - left - right);
  const yScale = (value) => top + (1 - (value - minY) / Math.max(1e-12, maxY - minY)) * (displayHeight - top - bottom);
  context.strokeStyle = "#9ba5ae";
  context.beginPath(); context.moveTo(left, top); context.lineTo(left, displayHeight - bottom); context.lineTo(displayWidth - right, displayHeight - bottom); context.stroke();
  context.fillStyle = "#4f5962"; context.font = "11px Segoe UI";
  context.fillText(maxY.toPrecision(5), 5, top + 4); context.fillText(minY.toPrecision(5), 5, displayHeight - bottom + 4);
  const instrumentLabel = selectedTelemetryInstrument ? instrumentName(selectedTelemetryInstrument) : "Instrument";
  context.font = "600 13px Segoe UI";
  context.fillText(`${instrumentLabel} · telemetry history`, left, 20);
  context.font = "11px Segoe UI";
  context.fillText(new Date(minX).toLocaleString(), left, displayHeight - 34);
  const endLabel = new Date(maxX).toLocaleString(); context.fillText(endLabel, Math.max(left, displayWidth - right - context.measureText(endLabel).width), displayHeight - 34);
  const xTitle = "Date and time (local)";
  context.fillText(xTitle, Math.max(left, left + (displayWidth - left - right - context.measureText(xTitle).width) / 2), displayHeight - 10);
  context.save();
  context.translate(14, top + (displayHeight - top - bottom) / 2);
  context.rotate(-Math.PI / 2);
  context.textAlign = "center";
  context.fillText(series.every((entry) => entry.unit === series[0]?.unit) && series[0]?.unit ? `Reported value (${series[0].unit})` : "Reported value (see legend for units)", 0, 0);
  context.restore();
  const colours = ["#0878be", "#df3e43", "#218b52", "#8d55b5", "#c77700"];
  series.forEach((entry, index) => {
    const intervals = entry.points.slice(1).map((point, pointIndex) => point.time - entry.points[pointIndex].time).filter((value) => value > 0).sort((a, b) => a - b);
    const typicalInterval = intervals.length ? intervals[Math.floor(intervals.length / 2)] : 0;
    const gapThreshold = typicalInterval ? typicalInterval * 5 : Number.POSITIVE_INFINITY;
    context.strokeStyle = colours[index % colours.length]; context.lineWidth = 1.5; context.beginPath();
    entry.points.forEach((point, pointIndex) => {
      const x = xScale(point.time), y = yScale(point.value);
      const previous = entry.points[pointIndex - 1];
      if (pointIndex === 0 || (previous && point.time - previous.time > gapThreshold)) context.moveTo(x, y); else context.lineTo(x, y);
    }); context.stroke();
    const legendX = left + (index % 3) * Math.max(120, (displayWidth - left - right) / 3);
    const legendY = 34 + Math.floor(index / 3) * 15;
    context.fillStyle = colours[index % colours.length]; context.fillRect(legendX, legendY - 5, 10, 3); context.fillText(`${entry.name}${entry.unit ? ` (${entry.unit})` : ""}`, legendX + 14, legendY);
  });
}

function normalizeTelemetryEvent(event) {
  const parameters = event?.eventParameters || {};
  const timestamp = event?.occurredAt || event?.timestamp || parameters.firstLoggedAt || parameters.timestamp || parameters.recoveredAt || null;
  const timestampMs = Date.parse(timestamp);
  const category = String(event?.eventKey || event?.eventType || parameters.type || "EVENT");
  const reportedValue = parameters.value ?? parameters.eventValue ?? parameters.reading ?? parameters.message;
  const description = [parameters.shortDesc || parameters.description || parameters.type, reportedValue !== undefined ? `Value: ${reportedValue}` : null].filter(Boolean).join(" · ") || "No event description reported";
  const state = String(parameters.state || event?.state || "");
  return { event, parameters, timestamp, timestampMs: Number.isFinite(timestampMs) ? timestampMs : Number.MAX_SAFE_INTEGER, category, description, state };
}

function renderTelemetryEvents(events) {
  const container = document.getElementById("telemetry-events");
  container.replaceChildren();
  if (!events.length) return;
  const title = document.createElement("h3"); title.textContent = `Events in range (${events.length})`; container.append(title);
  const normalized = events.map(normalizeTelemetryEvent).sort((a, b) => a.timestampMs - b.timestampMs);
  normalized.forEach(({ event, timestamp, timestampMs, category: eventCategory, description, state }) => {
    const row = document.createElement("div");
    row.className = `telemetry-event ${String(event.eventKey || "").toLowerCase()}`;
    const time = document.createElement("div");
    time.className = "telemetry-event-time";
    const local = document.createElement("strong");
    local.textContent = Number.isFinite(timestampMs) ? new Date(timestampMs).toLocaleString() : "Date and time not reported";
    const utc = document.createElement("small");
    utc.textContent = timestamp ? `UTC ${timestamp}` : "No source timestamp";
    time.append(local, utc);
    const body = document.createElement("div");
    body.className = "telemetry-event-body";
    const categoryElement = document.createElement("strong");
    categoryElement.textContent = eventCategory;
    const descriptionElement = document.createElement("span");
    descriptionElement.textContent = [description, state].filter(Boolean).join(" · ");
    body.append(categoryElement, descriptionElement);
    row.append(time, body);
    container.append(row);
  });
}

function setTelemetryOutputEnabled(enabled) {
  for (const id of ["telemetry-insert-table", "telemetry-export-csv", "telemetry-insert-chart"]) document.getElementById(id).disabled = !enabled;
}

function renderTelemetryTimelineTable(timeline) {
  const container = document.getElementById("telemetry-table-container");
  container.replaceChildren();
  if (!timeline?.rows.length) return;
  const table = document.createElement("table");
  table.className = "telemetry-table";
  const head = document.createElement("thead");
  const headingRow = document.createElement("tr");
  timeline.headers.forEach((header) => { const cell = document.createElement("th"); cell.textContent = header; headingRow.append(cell); });
  head.append(headingRow);
  const body = document.createElement("tbody");
  timeline.rows.slice(0, 250).forEach((values) => {
    const row = document.createElement("tr");
    if (values[values.length - 2]) row.className = "event-row";
    values.forEach((value) => { const cell = document.createElement("td"); cell.textContent = value; row.append(cell); });
    body.append(row);
  });
  table.append(head, body);
  container.append(table);
  if (timeline.rows.length > 250) {
    const note = document.createElement("p"); note.className = "hint telemetry-table-note"; note.textContent = `Preview shows 250 of ${timeline.rows.length} timeline rows. Office insertion and CSV export retain all rows.`; container.append(note);
  }
}

function telemetryTimelineHtml() {
  if (!telemetryHistory?.timeline?.rows.length) throw new Error("Request historical telemetry first.");
  const title = `${instrumentName(selectedTelemetryInstrument)} · telemetry and event timeline`;
  const header = `<tr>${telemetryHistory.timeline.headers.map((value) => `<td><b>${Model.escapeHtml(value)}</b></td>`).join("")}</tr>`;
  const rows = telemetryHistory.timeline.rows.map((values) => `<tr>${values.map((value) => `<td>${Model.escapeHtml(value)}</td>`).join("")}</tr>`).join("");
  return `<h2>${Model.escapeHtml(title)}</h2><p><b>Range:</b> ${Model.escapeHtml(telemetryHistory.range.from)} to ${Model.escapeHtml(telemetryHistory.range.to)} UTC</p><table>${header}${rows}</table>`;
}

async function insertTelemetryTimeline() {
  try {
    if (!telemetryHistory?.timeline?.rows.length) throw new Error("Request historical telemetry first.");
    const rows = [telemetryHistory.timeline.headers, ...telemetryHistory.timeline.rows];
    if (officeHost === "Excel") await insertExcelRows(rows);
    else await setSelectedData(telemetryTimelineHtml(), Office.CoercionType.Html);
    showToast(`Telemetry and event timeline inserted into ${officeHost || "Office"}.`);
  } catch (error) { showToast(String(error.message || error)); }
}

function csvCell(value) {
  let text = String(value ?? "");
  if (/^[=+@]/.test(text)) text = `'${text}`;
  return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function exportTelemetryCsv() {
  try {
    if (!telemetryHistory?.timeline?.rows.length) throw new Error("Request historical telemetry first.");
    const csv = [telemetryHistory.timeline.headers, ...telemetryHistory.timeline.rows].map((row) => row.map(csvCell).join(",")).join("\r\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const safeName = instrumentName(selectedTelemetryInstrument).replace(/[^a-z0-9._-]+/gi, "-");
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `${safeName}-telemetry-events-${telemetryHistory.range.from.slice(0, 10)}-to-${telemetryHistory.range.to.slice(0, 10)}-v0.8.0.2.csv`;
    anchor.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  } catch (error) { showToast(String(error.message || error)); }
}

async function insertTelemetryChart() {
  try {
    if (!telemetryHistory?.timeline?.rows.length) throw new Error("Request historical telemetry first.");
    showToast("Generating a full-resolution telemetry chart…");
    const exportCanvas = document.createElement("canvas");
    drawTelemetryChart(telemetryHistory.series, { canvas: exportCanvas, displayWidth: 1600, displayHeight: 900, pixelRatio: 2 });
    const base64 = exportCanvas.toDataURL("image/png").split(",", 2)[1];
    await setSelectedData(base64, Office.CoercionType.Image);
    showToast(`Telemetry chart inserted into ${officeHost || "Office"}.`);
  } catch (error) { showToast(String(error.message || error)); }
}

async function loadTelemetryRange() {
  if (!selectedTelemetryInstrument) throw new Error("Choose an instrument first.");
  const streams = selectedStreamDefinitions();
  if (!streams.length) throw new Error("Select at least one telemetry stream.");
  const range = telemetryUtcRange();
  const deviceId = instrumentId(selectedTelemetryInstrument);
  const summary = document.getElementById("telemetry-summary");
  telemetryHistory = null;
  setTelemetryOutputEnabled(false);
  summary.textContent = `Loading ${streams.length} selected stream${streams.length === 1 ? "" : "s"} and events…`;
  const telemetry = await mapWithConcurrency(streams, 3, async (stream) => {
    const response = await apiRequest({ pathAndQuery: `/api/let-csm-telemetry-data-api/v1/devices/${encodeURIComponent(deviceId)}/metrics/${encodeURIComponent(stream.metric)}/data?from=${encodeURIComponent(range.from)}&to=${encodeURIComponent(range.to)}` });
    const points = Object.entries(response?.records || {}).map(([timestamp, value]) => ({ time: Date.parse(timestamp), value: Number(value) })).filter((point) => Number.isFinite(point.time) && Number.isFinite(point.value)).sort((a, b) => a.time - b.time);
    return { ...stream, points };
  });
  let events = [];
  try {
    const response = await apiRequest({ pathAndQuery: `/api/let-csm-event/devices/${encodeURIComponent(deviceId)}/events?from=${encodeURIComponent(range.from)}&to=${encodeURIComponent(range.to)}` });
    events = Array.isArray(response) ? response : Array.isArray(response?.events) ? response.events : [];
  } catch { /* Telemetry remains useful if event history is unavailable. */ }
  drawTelemetryChart(telemetry);
  renderTelemetryEvents(events);
  const timeline = Model.buildTelemetryTimeline(telemetry, events.map(normalizeTelemetryEvent));
  telemetryHistory = { instrument: selectedTelemetryInstrument, range, series: telemetry, events, timeline };
  renderTelemetryTimelineTable(timeline);
  setTelemetryOutputEnabled(timeline.rows.length > 0);
  const pointCount = telemetry.reduce((sum, stream) => sum + stream.points.length, 0);
  summary.textContent = `${pointCount} time/value point${pointCount === 1 ? "" : "s"} across ${telemetry.length} stream${telemetry.length === 1 ? "" : "s"} · ${events.length} event${events.length === 1 ? "" : "s"} · ${range.from} to ${range.to}`;
}

async function connectBridge() {
  bridgeIndicator.className = "indicator";
  bridgeStatus.textContent = "Connecting to the browser bridge…";
  try {
    const result = await sendExtensionMessage({ type: "ELN_LIGHT_DIRECT_PING" });
    bridgeIndicator.className = "indicator connected";
    const hostLabel = officeHost || "browser preview";
    bridgeStatus.textContent = `Thermo Fisher Connect Bridge ${result.version} connected in ${hostLabel}.`;
    await refreshTransferStatus().catch(() => { transferPanel.hidden = true; });
    await loadFavouriteInstruments();
  } catch (error) {
    bridgeIndicator.className = "indicator error";
    bridgeStatus.textContent = String(error.message || error);
  }
}

async function checkConnectLogin() {
  if (!awaitingConnectLogin || loginCheckInFlight) return;
  loginCheckInFlight = true;
  bridgeStatus.textContent = "Checking the Connect sign-in…";
  try {
    await apiRequest({ pathAndQuery: "/dhap/dmsvc/api/quota/v2/usage" });
    bridgeIndicator.className = "indicator connected";
    bridgeStatus.textContent = "Connected to Thermo Fisher Connect.";
  } catch {
    setConnectLoginRequired("Sign-in is not available yet. Finish in the Connect tab, then select Check again.");
  } finally {
    loginCheckInFlight = false;
  }
}

function viewerUrl(asset) {
  const version = Number.isInteger(asset.assetVersion) ? asset.assetVersion : Number(asset.assetVersion) || 1;
  return `https://apps.thermofisher.com/apps/universalviewer/beta/#/graph?assetId=${encodeURIComponent(asset.assetId)}&assetVersion=${version}&isActive=false`;
}

function observedNativeViewUrl(asset) {
  const candidates = [asset?.viewOnlineUrl, asset?.viewerUrl, asset?.webUrl, asset?.links?.view, asset?.links?.open];
  for (const value of candidates) {
    try {
      const url = new URL(value);
      const signed = [...url.searchParams.keys()].some((key) => /x-amz|signature|token|credential/i.test(key));
      if (url.origin === "https://apps.thermofisher.com" && url.pathname.startsWith("/apps/") && !signed) return url.href;
    } catch { /* Search responses do not always include a native view URL. */ }
  }
  return null;
}

function dataConnectFolderUrl(asset) {
  const folderId = String(asset?.parentAssetId || asset?.parentFolderId || "");
  if (!folderId) return null;
  const pathParts = String(asset?.parentPath || "").split("/").map((part) => part.trim()).filter(Boolean);
  const folderName = String(asset?.parentFolderName || asset?.folderName || asset?.parentName || pathParts.at(-1) || "Data Storage");
  return `https://apps.thermofisher.com/apps/dc/#/dataconnect?folderId=${encodeURIComponent(folderId)}&folderName=${encodeURIComponent(folderName)}`;
}

async function openDataConnectFileContext(asset, trigger) {
  const originalLabel = trigger.textContent;
  trigger.disabled = true;
  trigger.textContent = "Opening file…";
  try {
    if (!dataConnectFolderUrl(asset) && asset?.assetId) {
      const completeAsset = await apiRequest({ pathAndQuery: `/dhap/dmsvc/api/externaljs/v1/assets/${encodeURIComponent(asset.assetId)}` });
      Object.assign(asset, completeAsset);
    }
    if (!dataConnectFolderUrl(asset)) throw new Error("Connect did not report the containing Data Storage folder for this file.");
    const response = await sendExtensionMessage({
      type: "ELN_LIGHT_OPEN_DATA_CONNECT_ASSET",
      asset: {
        assetId: asset.assetId,
        name: asset.name,
        parentAssetId: asset.parentAssetId || asset.parentFolderId,
        parentFolderName: asset.parentFolderName || asset.folderName || asset.parentName || "Data Storage"
      }
    });
    if (response.openResult?.viewerTriggered) showToast(`Opened ${asset.name || "the file"} in Connect's native viewer.`);
    else showToast(`Opened the correct Data Storage folder, but Connect's View control could not be triggered automatically. Select ${asset.name || "the file"} and choose View.`);
  } catch (error) { showToast(String(error.message || error)); }
  finally { trigger.disabled = false; trigger.textContent = originalLabel; }
}

function openExternal(url) {
  if (globalThis.Office?.context?.ui?.openBrowserWindow && officeReady) Office.context.ui.openBrowserWindow(url);
  else window.open(url, "_blank", "noopener,noreferrer");
}

function metadataText(asset) {
  const rows = scientistRows(asset);
  return rows.map(([label, value]) => `${label}: ${displayValue(value)}`).join("\n");
}

function displayValue(value) {
  if (Array.isArray(value)) return value.join(", ");
  if (typeof value === "number" && value > 100000000000) {
    try { return new Date(value).toLocaleString(); } catch { return String(value); }
  }
  return String(value ?? "—");
}

function scientistRows(asset) {
  const rows = [
    ["File", asset.name],
    ["Location", Model.assetLocation(asset)],
    ["Version", asset.assetVersion || 1],
    ["Type", asset.type],
    ["Run date", asset.runDate || "Not reported"],
    ["Modified", asset.lastModified || "Not reported"],
    ["Size", Model.formatBytes(asset.size)],
    ["Instrument", asset.instrumentType || "Not reported"]
  ];
  for (const [key, value] of Object.entries(Model.scientificMetadata(asset))) rows.push([key, value]);
  return rows.filter(([, value]) => value !== null && value !== undefined && value !== "");
}

function assetMetadataHtml(asset) {
  const rows = scientistRows(asset);
  rows.push(["Thermo Fisher asset ID", asset.assetId]);
  const nativeViewUrl = (Model.isImageAsset(asset) || Model.isPdfAsset(asset) || Model.isTextAsset(asset)) ? observedNativeViewUrl(asset) : null;
  rows.push(["Connect link", nativeViewUrl || dataConnectFolderUrl(asset) || (Model.viewerCapability(asset).eligible ? viewerUrl(asset) : "Data Storage location not reported")]);
  return `<h2>${Model.escapeHtml(asset.name || "Scientific asset")}</h2><table>${rows.map(([key, value]) => `<tr><td><b>${Model.escapeHtml(key)}</b></td><td>${key === "Connect link" && String(value).startsWith("https://") ? `<a href="${Model.escapeHtml(value)}">Open in Thermo Fisher Connect</a>` : Model.escapeHtml(value ?? "—")}</td></tr>`).join("")}</table>`;
}

function setSelectedData(data, coercionType) {
  if (globalThis.ELNLightMockBridge) {
    globalThis.ELNLightMockBridge.record("office-selection", { coercionType, data });
    return Promise.resolve();
  }
  return new Promise((resolve, reject) => {
    if (!officeReady || !globalThis.Office?.context?.document?.setSelectedDataAsync) {
      reject(new Error("Open Thermo Fisher Connect inside a supported Office document to insert content."));
      return;
    }
    Office.context.document.setSelectedDataAsync(data, { coercionType }, (result) => {
      if (result.status === Office.AsyncResultStatus.Failed) reject(new Error(result.error.message));
      else resolve();
    });
  });
}

async function insertMetadata(asset) {
  try {
    if (officeHost === "Excel") {
      await insertExcelRows([["Field", "Value"], ...scientistRows(asset).map(([label, value]) => [label, displayValue(value)])]);
      showToast("Asset metadata inserted into Excel.");
      return;
    }
    await setSelectedData(assetMetadataHtml(asset), Office.CoercionType.Html);
    showToast(`Asset metadata inserted into ${officeHost || "Office"}.`);
  } catch (error) { showToast(String(error.message || error)); }
}

function button(label, handler, secondary = false) {
  const element = document.createElement("button");
  element.type = "button";
  element.textContent = label;
  if (secondary) element.className = "secondary";
  element.addEventListener("click", handler);
  return element;
}

function appendFileDetailsAction(card, actions) {
  const details = card.querySelector(".metadata-popover");
  const detailsButton = button("File details", () => {
    const willOpen = details.hidden;
    details.hidden = !willOpen;
    detailsButton.setAttribute("aria-expanded", String(willOpen));
    detailsButton.textContent = willOpen ? "Hide details" : "File details";
  }, true);
  detailsButton.setAttribute("aria-expanded", "false");
  actions.append(detailsButton);
}

async function loadImageAsset(asset, card, actionContainer, trigger) {
  trigger.disabled = true;
  try {
    const response = await sendExtensionMessage({ type: "ELN_LIGHT_LOAD_ASSET_IMAGE", assetId: asset.assetId });
    const image = response.imageResult;
    const dataUrl = `data:${image.contentType};base64,${image.bodyBase64}`;
    let preview = card.querySelector(".image-preview");
    if (!preview) {
      preview = document.createElement("img");
      preview.className = "image-preview";
      preview.alt = asset.name || "Thermo Fisher image asset";
      preview.draggable = true;
      preview.addEventListener("dragstart", (event) => {
        event.dataTransfer.setData("text/html", `<img src="${dataUrl}" alt="${Model.escapeHtml(preview.alt)}">`);
        event.dataTransfer.setData("text/plain", asset.name || "Thermo Fisher image");
        event.dataTransfer.effectAllowed = "copy";
      });
      card.querySelector(".asset-main").append(preview);
      actionContainer.append(button("Insert image", async () => {
        try {
          await setSelectedData(image.bodyBase64, Office.CoercionType.Image);
          showToast(`Image inserted into ${officeHost || "Office"}.`);
        } catch (error) { showToast(String(error.message || error)); }
      }));
    }
    preview.src = dataUrl;
    showToast("Image loaded. Drag it or use Insert image.");
  } catch (error) { showToast(String(error.message || error)); }
  finally { trigger.disabled = false; }
}

async function downloadOriginalAsset(asset, trigger) {
  trigger.disabled = true;
  try {
    const response = await sendExtensionMessage({ type: "ELN_LIGHT_LOAD_ASSET_FILE", assetId: asset.assetId });
    const file = response.fileResult;
    const blob = new Blob([base64ToBytes(file.bodyBase64)], { type: file.contentType || "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = String(asset.name || `connect-asset-${asset.assetId}`).replace(/[\\/:*?"<>|]+/g, "-");
    anchor.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`Pulled ${asset.name || "file"} from Connect (${Model.formatBytes(file.byteLength)}).`);
  } catch (error) { showToast(String(error.message || error)); }
  finally { trigger.disabled = false; }
}

async function uploadNewAssetVersion(asset, trigger) {
  const picker = document.createElement("input");
  picker.type = "file";
  picker.hidden = true;
  document.body.append(picker);
  picker.addEventListener("change", async () => {
    const file = picker.files?.[0];
    picker.remove();
    if (!file) return;
    trigger.disabled = true;
    try {
      let writableAsset = asset;
      const listedPermissions = Array.isArray(asset.permissions) ? asset.permissions.map((permission) => String(permission).toLowerCase()) : [];
      if (!listedPermissions.includes("write")) {
        const details = await apiRequest({ pathAndQuery: `/dhap/dmsvc/api/externaljs/v1/assets/${encodeURIComponent(asset.assetId)}` });
        writableAsset = { ...asset, ...details };
      }
      const resolvedPermissions = Array.isArray(writableAsset.permissions) ? writableAsset.permissions.map((permission) => String(permission).toLowerCase()) : [];
      if (!resolvedPermissions.includes("write")) throw new Error("Connect did not report permission to upload a new version of this asset.");
      Object.assign(asset, writableAsset);
      const confirmed = await requestWriteConfirmation(
        `Upload ${file.name} (${Model.formatBytes(file.size)}) as a multipart new version of ${asset.name}?`,
        {
          title: "Upload a new asset version?",
          hint: "This creates a new version in Connect. Existing versions remain in the asset history.",
          confirmLabel: "Upload new version"
        }
      );
      if (!confirmed) return;
      const response = await uploadFileAsMultipartVersion(asset, file);
      asset.assetVersion = response.uploadResult.assetVersion || asset.assetVersion;
      showToast(`Uploaded ${file.name} as version ${asset.assetVersion} of ${asset.name}.`);
      renderResultsPage();
    } catch (error) {
      await refreshTransferStatus().catch(() => {});
      showToast(String(error.message || error));
    }
    finally { trigger.disabled = false; }
  }, { once: true });
  picker.click();
}

function traceAxisLabels(branch) {
  const searchable = [branch?.technique, branch?.label, ...(branch?.path || []), importedEnvelope?.asset?.name]
    .filter(Boolean).join(" ").toLowerCase();
  const metadata = Model.flattenMetadata({ coordinates: branch?.coordinates, metadata: branch?.metadata, node: branch?.node });
  const valueFor = (pattern) => metadata.find((entry) => pattern.test(entry.path))?.value;
  const xUnit = valueFor(/(?:x|abscissa|time|retention).*(?:unit|label)|(?:unit|label).*(?:x|abscissa|time|retention)/i);
  const yUnit = valueFor(/(?:y|ordinate|response|signal|intensity).*(?:unit|label)|(?:unit|label).*(?:y|ordinate|response|signal|intensity)/i);
  const chromatography = /chromat|injection|\bgc\b|\blc\b|atlas/.test(searchable);
  const massSpectrometry = /mass spect|\bms\b|mass-to-charge/.test(searchable);
  const spectroscopy = /infrared|\bir\b|raman|spectrum|spectroscop/.test(searchable);
  return {
    x: String(xUnit || (chromatography ? "Seconds" : massSpectrometry ? "m/z" : spectroscopy ? "Wavenumber (cm⁻¹)" : "X coordinate")),
    y: String(yUnit || (chromatography ? "Millivolts" : massSpectrometry ? "Intensity" : "Response")),
    title: String(branch?.label || importedEnvelope?.selectedTrace?.name || "Scientific trace")
  };
}

function traceTick(value, span) {
  const magnitude = Math.abs(span);
  if (magnitude >= 10000 || (magnitude > 0 && magnitude < 0.01)) return Number(value).toExponential(2);
  if (magnitude >= 100) return Number(value).toFixed(0);
  if (magnitude >= 10) return Number(value).toFixed(1);
  return Number(value).toFixed(2);
}

function drawScientificAxes(context, canvas, margins, xStart, xEnd, yMinimum, yMaximum, labels) {
  const width = canvas.width - margins.left - margins.right;
  const height = canvas.height - margins.top - margins.bottom;
  context.strokeStyle = "#e7ebee";
  context.lineWidth = 1;
  context.fillStyle = "#4f5962";
  context.font = "18px Segoe UI";
  for (let index = 0; index <= 5; index += 1) {
    const fraction = index / 5;
    const px = margins.left + fraction * width;
    const py = margins.top + fraction * height;
    context.beginPath(); context.moveTo(px, margins.top); context.lineTo(px, margins.top + height); context.stroke();
    context.beginPath(); context.moveTo(margins.left, py); context.lineTo(margins.left + width, py); context.stroke();
    const xValue = xStart + fraction * (xEnd - xStart);
    const yValue = yMaximum - fraction * (yMaximum - yMinimum);
    context.textAlign = "center"; context.fillText(traceTick(xValue, xEnd - xStart), px, margins.top + height + 29);
    context.textAlign = "right"; context.fillText(traceTick(yValue, yMaximum - yMinimum), margins.left - 12, py + 6);
  }
  context.strokeStyle = "#737c84";
  context.lineWidth = 1.5;
  context.beginPath(); context.moveTo(margins.left, margins.top); context.lineTo(margins.left, margins.top + height); context.lineTo(margins.left + width, margins.top + height); context.stroke();
  context.fillStyle = "#303840";
  context.font = "600 21px Segoe UI";
  context.textAlign = "center";
  context.fillText(labels.x, margins.left + width / 2, canvas.height - 13);
  context.save(); context.translate(24, margins.top + height / 2); context.rotate(-Math.PI / 2); context.fillText(labels.y, 0, 0); context.restore();
  context.font = "700 23px Segoe UI";
  context.textAlign = "left";
  context.fillText("Trace View", margins.left, 29);
  context.font = "18px Segoe UI";
  context.strokeStyle = "#75cf4a"; context.lineWidth = 3;
  const legendX = Math.max(margins.left + width * 0.68, margins.left + 20);
  context.beginPath(); context.moveTo(legendX, 25); context.lineTo(legendX + 28, 25); context.stroke();
  context.fillStyle = "#4a535b"; context.fillText(labels.title, legendX + 38, 31);
}

function drawTraceCanvas(canvas, series, validated = true, branch = null, options = {}) {
  const renderScale = options.renderScale || 1;
  const logicalCanvas = { width: options.logicalWidth || canvas.width, height: options.logicalHeight || canvas.height };
  canvas.width = logicalCanvas.width * renderScale;
  canvas.height = logicalCanvas.height * renderScale;
  const context = canvas.getContext("2d");
  context.setTransform(renderScale, 0, 0, renderScale, 0, 0);
  context.imageSmoothingEnabled = false;
  context.clearRect(0, 0, logicalCanvas.width, logicalCanvas.height);
  context.fillStyle = "#fff"; context.fillRect(0, 0, logicalCanvas.width, logicalCanvas.height);
  const sampled = options.fullResolution
    ? { x: Array.from(series.x?.values || []), y: Array.from(series.y?.values || []) }
    : Model.downsamplePairedSeries(series.x?.values, series.y?.values, 2000);
  const x = sampled.x;
  const y = sampled.y;
  if (!validated || x.length < 2 || x.length !== y.length) {
    context.fillStyle = "#606872";
    context.font = "16px Segoe UI";
    context.fillText("Select a trace with a validated X/Y pair.", 30, 180);
    return;
  }
  const margin = { top: 54, right: 28, bottom: 68, left: 92 };
  const xExtent = Model.numericExtent(x);
  const yExtent = Model.numericExtent(y);
  if (!xExtent || !yExtent) return;
  // Respect the natural GAML coordinate direction. Chromatography normally
  // increases left-to-right; descending spectroscopy axes remain descending.
  const xStart = x[0], xEnd = x[x.length - 1];
  const xSpan = xEnd - xStart || xExtent.maximum - xExtent.minimum || 1;
  const yMinimum = yExtent.minimum >= 0 ? 0 : yExtent.minimum;
  const yPadding = Math.max(1e-12, (yExtent.maximum - yMinimum) * 0.05);
  const yMaximum = yExtent.maximum + yPadding;
  const ySpan = yMaximum - yMinimum || 1;
  drawScientificAxes(context, logicalCanvas, margin, xStart, xEnd, yMinimum, yMaximum, traceAxisLabels(branch));
  context.strokeStyle = "#75cf4a"; context.lineWidth = 2.2; context.beginPath();
  x.forEach((value, index) => {
    const px = margin.left + ((value - xStart) / xSpan) * (logicalCanvas.width - margin.left - margin.right);
    const py = margin.top + (1 - (y[index] - yMinimum) / ySpan) * (logicalCanvas.height - margin.top - margin.bottom);
    if (index === 0) context.moveTo(px, py); else context.lineTo(px, py);
  });
  context.stroke();
}

function drawTracePreview(series, validated = true, branch = null) {
  drawTraceCanvas(document.getElementById("trace-preview"), series, validated, branch, { logicalWidth: 1200, logicalHeight: 480 });
}

function arraysAreEquivalent(left, right) {
  if (!Array.isArray(left) || !Array.isArray(right) || left.length !== right.length) return false;
  if (left.length === 0) return true;
  const sampleCount = Math.min(25, left.length);
  for (let sample = 0; sample < sampleCount; sample += 1) {
    const index = sampleCount === 1 ? 0 : Math.round((sample * (left.length - 1)) / (sampleCount - 1));
    if (left[index] !== right[index]) return false;
  }
  return true;
}

function traceSeriesState(branch) {
  const series = Model.primarySeries(branch?.data);
  const x = series.x?.values || [];
  const y = series.y?.values || [];
  const valid = x.length >= 2 && x.length === y.length && !arraysAreEquivalent(x, y);
  return { series, valid, pointCount: Math.min(x.length, y.length) };
}

function selectedTraceBranch() {
  return Model.importedBranches(importedEnvelope)[selectedTraceBranchIndex] || null;
}

function traceScientificText(branch, state) {
  const lines = [
    `Trace: ${branch?.label || "Unnamed trace"}`,
    `Path: ${(branch?.path || []).join(" / ") || "Not reported"}`,
    `Technique: ${branch?.technique || "Not reported"}`,
    `Previewed trace data: ${state.pointCount} X/Y points`,
    `Plot status: ${state.valid ? "valid distinct X/Y pair" : "no validated distinct X/Y pair"}`,
    "",
    "Trace metadata"
  ];
  const metadataRows = Model.flattenMetadata(branch?.metadata).slice(0, 300);
  if (metadataRows.length === 0) lines.push("No trace metadata returned.");
  else metadataRows.forEach((entry) => lines.push(`${entry.path.replace(/^metadata\./, "")}: ${displayValue(entry.value)}`));
  if (Model.flattenMetadata(branch?.metadata).length > metadataRows.length) lines.push("…additional metadata retained in the JSON dataset export");
  return lines.join("\n");
}

function selectTraceBranch(index) {
  const branches = Model.importedBranches(importedEnvelope);
  const branch = branches[index];
  if (!branch) return;
  selectedTraceBranchIndex = index;
  const state = traceSeriesState(branch);
  importedEnvelope.selectedTrace = {
    name: branch.label || `Trace ${index + 1}`,
    technique: branch.technique || null,
    trace: branch.data || null,
    parameters: branch.metadata || null,
    parametersObserved: branch.status?.metadata === "loaded",
    parameterAssociation: "selected-gaml-trace",
    path: branch.path || []
  };
  drawTracePreview(state.series, state.valid, branch);
  document.getElementById("trace-text").textContent = traceScientificText(branch, state);
  document.getElementById("insert-trace-chart").disabled = !state.valid;
  document.getElementById("insert-trace-data").disabled = state.pointCount === 0;
  for (const node of document.querySelectorAll("#trace-tree button[data-trace-index]")) {
    const selected = Number(node.dataset.traceIndex) === index;
    node.classList.toggle("selected", selected);
    if (selected) node.setAttribute("aria-current", "true"); else node.removeAttribute("aria-current");
  }
  const summary = importedEnvelope.instrumentFile?.summary || {};
  document.getElementById("trace-summary").textContent = `${summary.branchCount || 0} GAML elements · ${summary.loadedDataBranches || 0} data traces · ${summary.loadedMetadataBranches || 0} metadata records · selected trace ${index + 1} of ${branches.length} · ${state.pointCount} previewed trace-data points`;
}

function buildTraceHierarchy(branches) {
  const root = { label: "GAML", children: new Map(), branchIndexes: [] };
  branches.forEach((branch, branchIndex) => {
    let node = root;
    const path = Array.isArray(branch.path) && branch.path.length ? branch.path : [branch.label || `Trace ${branchIndex + 1}`];
    path.forEach((label) => {
      const key = String(label || "Unnamed element");
      if (!node.children.has(key)) node.children.set(key, { label: key, children: new Map(), branchIndexes: [] });
      node = node.children.get(key);
    });
    node.branchIndexes.push(branchIndex);
  });
  return root;
}

function renderTraceHierarchy(branches) {
  const container = document.getElementById("trace-tree");
  container.replaceChildren();
  const hierarchy = buildTraceHierarchy(branches);
  const renderNode = (node, depth) => {
    const fragment = document.createDocumentFragment();
    for (const branchIndex of node.branchIndexes) {
      const branch = branches[branchIndex];
      const traceButton = button(branch.label || `Trace ${branchIndex + 1}`, () => selectTraceBranch(branchIndex), true);
      traceButton.dataset.traceIndex = String(branchIndex);
      traceButton.setAttribute("role", "treeitem");
      fragment.append(traceButton);
    }
    for (const child of node.children.values()) {
      if (child.children.size === 0 && child.branchIndexes.length > 0) {
        for (const branchIndex of child.branchIndexes) {
          const branch = branches[branchIndex];
          const traceButton = button(branch.label || child.label, () => selectTraceBranch(branchIndex), true);
          traceButton.dataset.traceIndex = String(branchIndex);
          traceButton.setAttribute("role", "treeitem");
          fragment.append(traceButton);
        }
        continue;
      }
      const details = document.createElement("details");
      details.open = depth < 3;
      const summary = document.createElement("summary");
      summary.textContent = child.label;
      details.append(summary, renderNode(child, depth + 1));
      fragment.append(details);
    }
    return fragment;
  };
  container.append(renderNode(hierarchy, 0));
}

async function importTrace(asset, trigger) {
  trigger.disabled = true;
  try {
    showToast("Loading the instrument-file skeleton and all linked data and metadata branches…");
    const response = await sendExtensionMessage({ type: "ELN_LIGHT_IMPORT_TRACE", asset });
    importedEnvelope = sanitizeScientificDataset(response.envelope);
    const summary = importedEnvelope.instrumentFile?.summary || {};
    const branches = Model.importedBranches(importedEnvelope);
    document.getElementById("import-title").textContent = `${importedEnvelope.asset?.name || asset.name} · analytical dataset`;
    document.getElementById("trace-summary").textContent = `${summary.branchCount || 0} GAML elements · ${summary.loadedDataBranches || 0} data traces · ${summary.loadedMetadataBranches || 0} metadata records`;
    renderTraceHierarchy(branches);
    const initialIndex = Math.max(0, branches.findIndex((branch) => traceSeriesState(branch).valid));
    selectTraceBranch(initialIndex);
    importPanel.hidden = false;
    importPanel.scrollIntoView({ behavior: "smooth", block: "start" });
    showToast(`Import complete: ${summary.loadedDataBranches || 0} data traces and ${summary.loadedMetadataBranches || 0} metadata records loaded. Select a trace from the hierarchy.`);
  } catch (error) { showToast(String(error.message || error)); }
  finally { trigger.disabled = false; }
}

function renderAssetCard(asset) {
  const card = document.getElementById("result-template").content.firstElementChild.cloneNode(true);
  const capability = Model.viewerCapability(asset);
  card.tabIndex = 0;
  card.querySelector(".asset-icon").textContent = Model.isImageAsset(asset) ? "IMAGE" : String(asset.type || "DATA").replace(/^FILE:/i, "").slice(0, 7);
  card.querySelector(".asset-name").textContent = asset.name || "Unnamed asset";
  card.querySelector(".asset-subtitle").textContent = `${Model.formatBytes(asset.size)} · v${asset.assetVersion || 1}${asset.runDate ? ` · run ${displayValue(asset.runDate)}` : ""}`;
  card.querySelector(".asset-location").textContent = Model.assetLocation(asset);
  const badge = card.querySelector(".prepared-badge");
  badge.textContent = capability.ready ? "Viewer ready*" : capability.eligible ? "Viewer available*" : "Stored file";
  badge.title = capability.note;
  if (!capability.eligible) badge.classList.add("pending");
  const tags = card.querySelector(".asset-tags");
  const metadata = Model.scientificMetadata(asset);
  for (const value of [asset.type, metadata.techniques, ...(Array.isArray(metadata.sample) ? metadata.sample : []), ...(Array.isArray(metadata.compounds) ? metadata.compounds : [])].filter(Boolean).slice(0, 6)) {
    const tag = document.createElement("span"); tag.textContent = String(value); tags.append(tag);
  }
  card.querySelector(".metadata-popover").textContent = metadataText(asset);
  const actions = card.querySelector(".asset-actions");
  const nativeViewUrl = (Model.isImageAsset(asset) || Model.isPdfAsset(asset)) ? observedNativeViewUrl(asset) : null;

  // Put the scientifically useful actions first. File details remain available
  // on demand without obscuring the action row.
  if (capability.eligible) {
    const importButton = button("Import trace", () => importTrace(asset, importButton), true);
    importButton.classList.remove("secondary");
    actions.append(importButton);
    actions.append(button("View in Connect", () => openExternal(viewerUrl(asset)), true));
  }
  if (Model.isImageAsset(asset)) {
    const imageButton = button("Load image", () => loadImageAsset(asset, card, actions, imageButton));
    actions.append(imageButton);
  }
  if (Model.isImageAsset(asset) || Model.isPdfAsset(asset) || Model.isTextAsset(asset)) {
    if (nativeViewUrl) {
      const nativeButton = button("View in Connect", () => openExternal(nativeViewUrl), true);
      nativeButton.title = "Open the native Data Storage viewer route reported by Connect.";
      actions.append(nativeButton);
    } else {
      const folderButton = button("View in Connect", () => openDataConnectFileContext(asset, folderButton), true);
      folderButton.title = "Open the containing Data Storage folder and launch this file in Connect's native viewer.";
      actions.append(folderButton);
    }
  }
  const downloadLabel = Model.isPdfAsset(asset) ? "Download PDF" : "Download original";
  const downloadButton = button(downloadLabel, () => downloadOriginalAsset(asset, downloadButton), true);
  actions.append(downloadButton);
  const uploadButton = button("Upload new version", () => uploadNewAssetVersion(asset, uploadButton), true);
  uploadButton.title = "Select a file; Thermo Fisher Connect Bridge will verify write permission before uploading.";
  actions.append(uploadButton);
  actions.append(button("Insert file summary", () => insertMetadata(asset), true));
  appendFileDetailsAction(card, actions);
  return card;
}

function renderResultsPage() {
  const query = searchQuery.value.trim();
  resultsElement.replaceChildren();
  resultCount.textContent = String(filteredAssets.length);
  resultsTitle.textContent = query ? `Results for “${query}”` : "Search results";
  const pagination = document.getElementById("results-pagination");
  const pageCount = Math.max(1, Math.ceil(filteredAssets.length / RESULTS_PER_PAGE));
  currentPage = Math.min(Math.max(currentPage, 1), pageCount);
  if (filteredAssets.length === 0) {
    pagination.hidden = true;
    const empty = document.createElement("div"); empty.className = "empty-card"; empty.textContent = "No accessible scientific files matched this search."; resultsElement.append(empty); return;
  }
  const start = (currentPage - 1) * RESULTS_PER_PAGE;
  for (const asset of filteredAssets.slice(start, start + RESULTS_PER_PAGE)) resultsElement.append(renderAssetCard(asset));
  pagination.hidden = pageCount <= 1;
  document.getElementById("page-status").textContent = `Page ${currentPage} of ${pageCount}`;
  document.getElementById("previous-page").disabled = currentPage === 1;
  document.getElementById("next-page").disabled = currentPage === pageCount;
  document.getElementById("first-page").disabled = currentPage === 1;
  document.getElementById("last-page").disabled = currentPage === pageCount;
}

async function searchAllAccessibleAssets(event) {
  event.preventDefault();
  const query = searchQuery.value.trim();
  if (!query) { showToast("Enter a filename, sample ID or compound."); return; }
  const submit = event.currentTarget.querySelector("button[type=submit]");
  submit.disabled = true;
  try {
    if (/^[0-9a-f-]{36}$/i.test(query)) {
      const asset = await apiRequest({ pathAndQuery: `/dhap/dmsvc/api/externaljs/v1/assets/${encodeURIComponent(query)}` });
      currentSearchAssets = String(asset.type || "").toUpperCase() === "FOLDER" ? [] : [asset];
    } else {
      const data = await apiRequest({ pathAndQuery: `/dhap-search/api/v1/search?q=${encodeURIComponent(query)}&count=1000` });
      currentSearchAssets = (data.assetList || []).filter((asset) => String(asset.type || "").toUpperCase() !== "FOLDER");
      const unquotedQuery = query.replace(/^["']|["']$/g, "");
      if (currentSearchAssets.length === 0 && (Model.isImageAsset({ name: unquotedQuery }) || Model.isPdfAsset({ name: unquotedQuery }))) {
        const directSnapshots = await loadDirectSnapshotAssets();
        currentSearchAssets = Model.filterAssets(directSnapshots, unquotedQuery);
        if (currentSearchAssets.length > 0) showToast("The search index had not updated; the file was found directly in the Viewer trace-capture folder.");
      }
    }
    filteredAssets = Model.sortAssets(currentSearchAssets, resultOrder.value);
    currentPage = 1;
    renderResultsPage();
  } catch (error) { showToast(String(error.message || error)); }
  finally { submit.disabled = false; }
}

function clearSearch() {
  searchQuery.value = "";
  currentSearchAssets = [];
  filteredAssets = [];
  currentPage = 1;
  resultsTitle.textContent = "No search yet";
  resultCount.textContent = "0";
  document.getElementById("results-pagination").hidden = true;
  const empty = document.createElement("div");
  empty.className = "empty-card";
  empty.textContent = "Search for a file, sample ID, compound or Connect asset ID.";
  resultsElement.replaceChildren(empty);
  searchQuery.focus();
}

function assetRows(payload) {
  if (Array.isArray(payload)) return payload;
  if (!payload || typeof payload !== "object") return [];
  for (const key of ["assetInfoList", "assetList", "assets", "children", "items", "content"]) {
    if (Array.isArray(payload[key])) return payload[key];
  }
  return [];
}

function folderTreeMatches(root) {
  const matches = new Map();
  const visit = (node) => {
    if (!node || typeof node !== "object") return;
    if (String(node.type || "").toUpperCase() === "FOLDER"
        && String(node.name || "").trim() === SNAPSHOT_FOLDER_NAME
        && node.assetId) {
      matches.set(node.assetId, { assetId: node.assetId, name: SNAPSHOT_FOLDER_NAME, source: "storage-tree" });
    }
    for (const child of Array.isArray(node.children) ? node.children : []) visit(child);
  };
  visit(root);
  return [...matches.values()];
}

async function discoverSnapshotFoldersFromTrees(onProgress = () => {}) {
  onProgress("Finding storage roots…");
  const rootPayload = await apiRequest({ pathAndQuery: "/dhap/dm/svc/api/v3/user/assets/" });
  const roots = assetRows(rootPayload)
    .filter((asset) => asset?.assetId && String(asset.type || "").toUpperCase() === "FOLDER")
    .sort((left, right) => (Number(right.lastModified) || 0) - (Number(left.lastModified) || 0));
  const personal = roots.filter((asset) => String(asset.assetId).startsWith("home:"));
  const candidates = [...personal, ...roots]
    .filter((asset, index, all) => all.findIndex((item) => item.assetId === asset.assetId) === index)
    .slice(0, MAX_SNAPSHOT_ROOT_TREES);
  const folders = new Map();
  for (let index = 0; index < candidates.length && folders.size < MAX_SNAPSHOT_FOLDERS; index += 1) {
    onProgress(`Checking storage ${index + 1}/${candidates.length}…`);
    const safeRootId = encodeURIComponent(candidates[index].assetId).replace(/%3A/gi, ":");
    const tree = await apiRequest({ pathAndQuery: `/dhap/dm/svc/api/v3/user/assets/${safeRootId}/tree` });
    for (const folder of folderTreeMatches(tree)) folders.set(folder.assetId, folder);
  }
  return [...folders.values()];
}

async function loadDirectSnapshotAssets(onProgress = () => {}) {
  if (!snapshotFolderCache) {
    snapshotFolderCache = await discoverSnapshotFoldersFromTrees(onProgress);

    // Compatibility fallback for deployments where the storage-tree endpoint
    // is unavailable or the target folder is outside the bounded recent roots.
    if (snapshotFolderCache.length === 0) {
      onProgress("Checking indexed folders…");
      const folderSearch = await apiRequest({ pathAndQuery: `/dhap-search/api/v1/search?q=${encodeURIComponent(SNAPSHOT_FOLDER_NAME)}&count=100` });
      snapshotDiscoverySeedRows = assetRows(folderSearch);
      snapshotFolderCache = snapshotFoldersFromRows(snapshotDiscoverySeedRows);
    }

    // Folder entities are not consistently returned by global search. An
    // older indexed snapshot still exposes its parent folder ID and visible
    // path, allowing the newly created contents to be listed directly.
    for (const hint of ["*png*", "*pdf*"]) {
      if (snapshotFolderCache.length) break;
      onProgress("Finding folders from existing snapshots…");
      const hintSearch = await apiRequest({ pathAndQuery: `/dhap-search/api/v1/search?q=${encodeURIComponent(hint)}&count=1000` });
      snapshotDiscoverySeedRows.push(...assetRows(hintSearch));
      snapshotFolderCache = snapshotFoldersFromRows(snapshotDiscoverySeedRows);
    }
  }
  const rows = [];
  for (let index = 0; index < snapshotFolderCache.length; index += 1) {
    const folder = snapshotFolderCache[index];
    onProgress(`Loading ${index + 1}/${snapshotFolderCache.length}…`);
    const listing = await apiRequest({
      method: "POST",
      pathAndQuery: "/dhap/dmsvc/api/externaljs/v1/assets/paginatedList",
      body: { descending: true, limit: 300, folderId: folder.assetId }
    });
    rows.push(...assetRows(listing));
  }
  return rows;
}

function snapshotFoldersFromRows(rows) {
  const folders = new Map();
  const expectedName = SNAPSHOT_FOLDER_NAME.toLowerCase();
  for (const asset of Array.isArray(rows) ? rows : []) {
    const type = String(asset?.type || "").toUpperCase();
    const name = String(asset?.name || "").trim();
    if (type === "FOLDER" && name === SNAPSHOT_FOLDER_NAME && asset.assetId) {
      folders.set(asset.assetId, { assetId: asset.assetId, name: SNAPSHOT_FOLDER_NAME, source: "folder-entity" });
      continue;
    }
    const parentName = String(asset?.parentName || asset?.parentAssetName || asset?.folderName || "").trim().toLowerCase();
    const location = Model.assetLocation(asset).toLowerCase();
    if (asset?.parentAssetId && (parentName === expectedName || location.includes(expectedName))) {
      folders.set(asset.parentAssetId, { assetId: asset.parentAssetId, name: SNAPSHOT_FOLDER_NAME, source: "indexed-parent" });
    }
  }
  return [...folders.values()].slice(0, MAX_SNAPSHOT_FOLDERS);
}

async function showAccessibleSnapshots() {
  const trigger = document.getElementById("show-snapshots");
  trigger.disabled = true;
  const originalLabel = trigger.textContent;
  trigger.textContent = "Finding folder…";
  try {
    const searchRows = await loadDirectSnapshotAssets((label) => { trigger.textContent = label; });

    // Older accounts or deployments may not return folders through entity
    // search. Retain the bounded indexed search as a compatibility fallback.
    if (searchRows.length === 0) {
      trigger.textContent = "Using index fallback…";
      const imageQueries = VISUAL_SEARCH_TERMS.split(",").map((value) => value.trim()).filter(Boolean);
      for (const query of imageQueries) {
        const searchData = await apiRequest({ pathAndQuery: `/dhap-search/api/v1/search?q=${encodeURIComponent(query)}&count=1000` });
        searchRows.push(...assetRows(searchData));
      }
    }
    const images = new Map();
    for (const asset of searchRows) {
      if ((Model.isImageAsset(asset) || Model.isPdfAsset(asset)) && asset.assetId) images.set(asset.assetId, asset);
    }
    searchQuery.value = "Recent images + PDFs";
    resultOrder.value = "newest";
    currentSearchAssets = [...images.values()];
    filteredAssets = Model.sortAssets(currentSearchAssets, "newest");
    currentPage = 1;
    renderResultsPage();
    const sourceLabel = snapshotFolderCache.length ? ` from ${snapshotFolderCache.length} trace-capture folder${snapshotFolderCache.length === 1 ? "" : "s"}` : " using the search-index fallback";
    showToast(`Found ${filteredAssets.length} accessible image or PDF asset${filteredAssets.length === 1 ? "" : "s"}${sourceLabel}, newest first.`);
  } catch (error) { showToast(String(error.message || error)); }
  finally { trigger.disabled = false; trigger.textContent = originalLabel; }
}

function reorderResults() {
  filteredAssets = Model.sortAssets(filteredAssets, resultOrder.value);
  currentPage = 1;
  renderResultsPage();
}

function traceDataHtml() {
  if (!importedEnvelope) throw new Error("Import an instrument file first.");
  const branch = selectedTraceBranch();
  if (!branch) throw new Error("Select a trace first.");
  const trace = importedEnvelope.selectedTrace || {};
  const state = traceSeriesState(branch);
  if (!state.valid) throw new Error("The selected trace has no validated distinct X/Y pair.");
  const series = state.series;
  const x = series.x?.values || [], y = series.y?.values || [], z = series.z[0]?.values || [];
  const rowLimit = Math.min(x.length, y.length, 2000);
  const hasZ = z.length > 0;
  const rows = Array.from({ length: rowLimit }, (_, index) => `<tr><td>${index + 1}</td><td>${Model.escapeHtml(x[index])}</td><td>${Model.escapeHtml(y[index])}</td>${hasZ ? `<td>${Model.escapeHtml(z[index] ?? "")}</td>` : ""}</tr>`).join("");
  const viewer = viewerUrl({ assetId: importedEnvelope.asset.id, assetVersion: importedEnvelope.asset.version });
  return `<h2>${Model.escapeHtml(importedEnvelope.asset.name)} · ${Model.escapeHtml(trace.name)} · trace data</h2><p><a href="${Model.escapeHtml(viewer)}">Open native Thermo Fisher Viewer</a></p><p><b>Numeric arrays:</b> ${series.arrays.length}; <b>primary XY points:</b> ${Math.min(x.length, y.length)}; <b>Z-array candidates:</b> ${series.z.length}</p>${rowLimit ? `<table><tr><td><b>Point</b></td><td><b>X</b></td><td><b>Y</b></td>${hasZ ? "<td><b>Z</b></td>" : ""}</tr>${rows}</table>` : "<p>No paired XY arrays were found.</p>"}${Math.min(x.length, y.length) > rowLimit ? `<p>Table limited to ${rowLimit} rows. Downloaded JSON retains the complete response.</p>` : ""}`;
}

function traceMetadataHtml() {
  if (!importedEnvelope) throw new Error("Import an instrument file first.");
  const branch = selectedTraceBranch();
  if (!branch) throw new Error("Select a trace first.");
  const trace = importedEnvelope.selectedTrace || {};
  const asset = importedEnvelope.asset || {};
  const rows = [
    ["File", asset.name], ["Asset ID", asset.id], ["Version", asset.version],
    ["Trace", trace.name], ["Technique", trace.technique || "Not reported"],
    ["Captured", importedEnvelope.provenance?.capturedAt || "Not reported"],
    ["GAML path", (branch.path || []).join(" / ")],
    ["Parameters", JSON.stringify(trace.parameters || {})]
  ];
  const traceRows = Model.flattenMetadata(branch.metadata).map((entry) => [entry.path, entry.value]);
  return `<h2>${Model.escapeHtml(asset.name)} · ${Model.escapeHtml(trace.name)} · trace metadata</h2><table>${[...rows, ...traceRows].map(([key, value]) => `<tr><td><b>${Model.escapeHtml(key)}</b></td><td>${Model.escapeHtml(value ?? "—")}</td></tr>`).join("")}</table>`;
}

async function insertExcelRows(rows) {
  if (globalThis.ELNLightMockBridge) {
    globalThis.ELNLightMockBridge.record("excel-rows", rows);
    return { rowIndex: 0, columnIndex: 0, rowCount: rows.length, columnCount: Math.max(1, ...rows.map((row) => row.length)) };
  }
  if (!officeReady || officeHost !== "Excel" || !globalThis.Excel?.run) throw new Error("Open Thermo Fisher Connect inside Excel on the web to insert worksheet data.");
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const selected = context.workbook.getSelectedRange();
    selected.load(["rowIndex", "columnIndex"]);
    await context.sync();
    const columnCount = Math.max(1, ...rows.map((row) => row.length));
    for (let offset = 0; offset < rows.length; offset += 5000) {
      const chunk = rows.slice(offset, offset + 5000).map((row) => Array.from({ length: columnCount }, (_, index) => row[index] ?? ""));
      sheet.getRangeByIndexes(selected.rowIndex + offset, selected.columnIndex, chunk.length, columnCount).values = chunk;
      await context.sync();
    }
    return { rowIndex: selected.rowIndex, columnIndex: selected.columnIndex, rowCount: rows.length, columnCount };
  });
}

function excelTraceRows() {
  if (!importedEnvelope) throw new Error("Import an instrument file first.");
  const branch = selectedTraceBranch();
  if (!branch) throw new Error("Select a trace first.");
  const state = traceSeriesState(branch);
  if (!state.valid) throw new Error("The selected trace has no validated distinct X/Y pair.");
  const rows = [["Trace", "Point", "X", "Y", "Z"]];
  const x = state.series.x?.values || [], y = state.series.y?.values || [], z = state.series.z[0]?.values || [];
  const length = Math.max(x.length, y.length, z.length);
  for (let index = 0; index < length; index += 1) rows.push([branch.path.join(" / "), index + 1, x[index] ?? "", y[index] ?? "", z[index] ?? ""]);
  return rows;
}

function excelMetadataRows() {
  if (!importedEnvelope) throw new Error("Import an instrument file first.");
  const branch = selectedTraceBranch();
  if (!branch) throw new Error("Select a trace first.");
  const rows = [["Trace", "Metadata path", "Value"]];
  for (const entry of Model.flattenMetadata(branch.metadata)) rows.push([branch.path.join(" / "), entry.path, displayValue(entry.value)]);
  return rows;
}

async function insertTraceData() {
  try {
    if (officeHost === "Excel") { lastExcelTraceInsertion = await insertExcelRows(excelTraceRows()); showToast("Selected trace data inserted into Excel."); return; }
    await setSelectedData(traceDataHtml(), Office.CoercionType.Html); showToast(`Selected trace data inserted into ${officeHost || "Office"}.`);
  }
  catch (error) { showToast(String(error.message || error)); }
}

async function insertTraceMetadata() {
  try {
    if (officeHost === "Excel") { await insertExcelRows(excelMetadataRows()); showToast("Selected trace metadata inserted into Excel."); return; }
    await setSelectedData(traceMetadataHtml(), Office.CoercionType.Html); showToast(`Selected trace metadata inserted into ${officeHost || "Office"}.`);
  }
  catch (error) { showToast(String(error.message || error)); }
}

async function insertTraceChart() {
  try {
    if (!importedEnvelope) throw new Error("Import an instrument file first.");
    const branch = selectedTraceBranch();
    if (!branch) throw new Error("Select a trace first.");
    const selectedState = traceSeriesState(branch);
    if (!selectedState.valid) throw new Error("The selected trace has no validated distinct X/Y pair.");
    if (officeHost === "Excel") {
      if (!lastExcelTraceInsertion) throw new Error("Insert the selected trace data before creating the Excel plot.");
      const primary = selectedState.series;
      const pointCount = Math.min(primary.x?.values.length || 0, primary.y?.values.length || 0);
      if (pointCount < 2) throw new Error("The selected trace has no plottable X/Y data.");
      if (globalThis.ELNLightMockBridge) {
        globalThis.ELNLightMockBridge.record("excel-chart", { type: "XYScatterLinesNoMarkers", pointCount, sourceColumns: ["X", "Y"] });
      } else {
        await Excel.run(async (context) => {
          const sheet = context.workbook.worksheets.getActiveWorksheet();
          const source = sheet.getRangeByIndexes(lastExcelTraceInsertion.rowIndex + 1, lastExcelTraceInsertion.columnIndex + 2, pointCount, 2);
          const chart = sheet.charts.add(Excel.ChartType.xyscatterLinesNoMarkers, source, Excel.ChartSeriesBy.columns);
          chart.title.text = `${importedEnvelope.asset?.name || "Instrument file"} · ${importedEnvelope.selectedTrace?.name || "Primary trace"}`;
          chart.setPosition("G2", "N20");
          await context.sync();
        });
      }
      showToast("Selected trace plot inserted into Excel.");
      return;
    }
    showToast("Generating a full-resolution trace plot from every X/Y point…");
    const exportCanvas = document.createElement("canvas");
    drawTraceCanvas(exportCanvas, selectedState.series, true, branch, { logicalWidth: 1800, logicalHeight: 720, renderScale: 2, fullResolution: true });
    const base64 = exportCanvas.toDataURL("image/png").split(",", 2)[1];
    await setSelectedData(base64, Office.CoercionType.Image);
    showToast(`Selected trace plot inserted into ${officeHost || "Office"}.`);
  } catch (error) { showToast(String(error.message || error)); }
}

function downloadTraceJson() {
  if (!importedEnvelope) { showToast("Import an instrument file first."); return; }
  const blob = new Blob([JSON.stringify(importedEnvelope, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url; anchor.download = `${String(importedEnvelope.asset?.name || "instrument-file").replace(/[^a-z0-9._-]+/gi, "-")}.thermo-fisher-connect-v0.8.0.2.json`; anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

document.getElementById("reconnect").addEventListener("click", () => awaitingConnectLogin ? checkConnectLogin() : connectBridge());
connectSignInButton.addEventListener("click", openConnectLogin);
document.getElementById("refresh-transfer-status").addEventListener("click", () => refreshTransferStatus().catch((error) => showToast(String(error.message || error))));
document.getElementById("load-upload-folders").addEventListener("click", () => {
  uploadFolderCache = null;
  loadUploadDestinationFolders();
});
newFilePicker.addEventListener("change", () => { refreshNewFileUploadAvailability(); ensureUploadDestinationsLoaded(); });
newFileDestination.addEventListener("pointerdown", ensureUploadDestinationsLoaded);
newFileDestination.addEventListener("focus", ensureUploadDestinationsLoaded);
newFileDestination.addEventListener("change", refreshNewFileUploadAvailability);
uploadNewFileButton.addEventListener("click", uploadNewFile);
document.getElementById("search-form").addEventListener("submit", searchAllAccessibleAssets);
document.getElementById("clear-search").addEventListener("click", clearSearch);
document.getElementById("show-snapshots").addEventListener("click", showAccessibleSnapshots);
document.getElementById("open-instrument-list").addEventListener("click", () => openInstrumentList().catch((error) => showToast(String(error.message || error))));
document.getElementById("close-instrument-list").addEventListener("click", () => { instrumentListPanel.hidden = true; });
instrumentFilter.addEventListener("input", renderInstrumentPage);
instrumentOrder.addEventListener("change", renderInstrumentPage);
document.getElementById("close-telemetry").addEventListener("click", () => { telemetryPanel.hidden = true; });
document.getElementById("telemetry-open-connect").addEventListener("click", () => {
  if (selectedTelemetryInstrument) openInstrumentInConnect(selectedTelemetryInstrument);
});
document.getElementById("telemetry-30-days").addEventListener("click", () => {
  const to = new Date();
  setTelemetryRange(new Date(to.getTime() - 30 * 86400000), to);
  loadTelemetryRange().catch((error) => showToast(String(error.message || error)));
});
document.getElementById("telemetry-date-range").addEventListener("click", () => loadTelemetryRange().catch((error) => showToast(String(error.message || error))));
document.getElementById("telemetry-insert-table").addEventListener("click", insertTelemetryTimeline);
document.getElementById("telemetry-export-csv").addEventListener("click", exportTelemetryCsv);
document.getElementById("telemetry-insert-chart").addEventListener("click", insertTelemetryChart);
resultOrder.addEventListener("change", reorderResults);
function showResultsPage(page) {
  currentPage = page;
  renderResultsPage();
  resultsElement.scrollIntoView({ behavior: "smooth", block: "start" });
}

document.getElementById("first-page").addEventListener("click", () => showResultsPage(1));
document.getElementById("previous-page").addEventListener("click", () => showResultsPage(currentPage - 1));
document.getElementById("next-page").addEventListener("click", () => showResultsPage(currentPage + 1));
document.getElementById("last-page").addEventListener("click", () => showResultsPage(Math.max(1, Math.ceil(filteredAssets.length / RESULTS_PER_PAGE))));
document.getElementById("close-import").addEventListener("click", () => { importPanel.hidden = true; });
document.getElementById("insert-trace-data").addEventListener("click", insertTraceData);
document.getElementById("insert-trace-metadata").addEventListener("click", insertTraceMetadata);
document.getElementById("insert-trace-chart").addEventListener("click", insertTraceChart);
document.getElementById("download-trace-json").addEventListener("click", downloadTraceJson);
document.getElementById("cancel-write").addEventListener("click", () => finishWriteConfirmation(false));
document.getElementById("confirm-write").addEventListener("click", () => finishWriteConfirmation(true));

document.getElementById("developer-trigger").addEventListener("click", () => {
  const now = Date.now();
  developerClicks = developerClicks.filter((timestamp) => now - timestamp < 8000);
  developerClicks.push(now);
  if (developerClicks.length >= 7) {
    document.querySelectorAll(".development-settings").forEach((element) => { element.hidden = false; });
    showToast("Development connection tools enabled for this session.");
    developerClicks = [];
  }
});
if (new URLSearchParams(location.search).get("developer") === "1") {
  document.querySelectorAll(".development-settings").forEach((element) => { element.hidden = false; });
}

if (globalThis.ResizeObserver) {
  let telemetryResizeFrame = null;
  new ResizeObserver(() => {
    if (!telemetryHistory?.series || telemetryPanel.hidden) return;
    cancelAnimationFrame(telemetryResizeFrame);
    telemetryResizeFrame = requestAnimationFrame(() => drawTelemetryChart(telemetryHistory.series));
  }).observe(telemetryPanel);
}

window.addEventListener("focus", () => { if (awaitingConnectLogin) checkConnectLogin(); });
document.addEventListener("visibilitychange", () => { if (!document.hidden && awaitingConnectLogin) checkConnectLogin(); });

if (globalThis.ELNLightMockBridge) {
  officeHost = globalThis.ELNLightMockBridge.mode === "excel" ? "Excel" : globalThis.ELNLightMockBridge.mode === "word" ? "Word" : "OneNote";
  officeReady = true;
  document.title = `Thermo Fisher Connect for ${officeHost}`;
  document.querySelector(".eyebrow").textContent = `THERMO FISHER CONNECT FOR ${officeHost.toUpperCase()} · LOCAL VERIFICATION`;
  document.getElementById("demo-banner").hidden = false;
  connectBridge();
} else if (globalThis.Office?.onReady) {
  Office.onReady((info) => {
    officeHost = info.host === Office.HostType.Excel
      ? "Excel"
      : info.host === Office.HostType.Word
        ? "Word"
        : info.host === Office.HostType.OneNote
          ? "OneNote"
          : null;
    officeReady = officeHost !== null;
    document.title = `Thermo Fisher Connect for ${officeHost || "Office"}`;
    document.querySelector(".eyebrow").textContent = officeHost ? `THERMO FISHER CONNECT FOR ${officeHost.toUpperCase()}` : "THERMO FISHER CONNECT · OFFICE BROWSER PREVIEW";
    connectBridge();
  });
} else connectBridge();
