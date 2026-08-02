/**
 * ELN Light Office - Search, Viewer handoff, and scientific import controller
 * Version: 0.7.6.3
 * Created: 2026-08-01
 *
 * Uses Chrome external messaging with the page-independent extension service
 * worker. Office.js is used only to insert user-selected data.
 */

"use strict";

const Model = globalThis.ELNLightOneNoteModel;
const bridgeIndicator = document.getElementById("bridge-indicator");
const bridgeStatus = document.getElementById("bridge-status");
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
let officeReady = false;
let officeHost = null;
let currentSearchAssets = [];
let filteredAssets = [];
let currentPage = 1;
const RESULTS_PER_PAGE = 12;
const VISUAL_SEARCH_TERMS = "png,jpg,jpeg,gif,webp,bmp,svg,tif,tiff,pdf";
let importedEnvelope = null;
let lastExcelTraceInsertion = null;
let toastTimer = null;
let writeConfirmationResolver = null;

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

function requestWriteConfirmation(message) {
  if (writeConfirmationResolver) writeConfirmationResolver(false);
  document.getElementById("write-confirmation-text").textContent = message;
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
  if (!/^[a-p]{32}$/.test(value)) throw new Error("Enter the 32-character ELN Light extension ID.");
  return value;
}

function sendExtensionMessage(message) {
  if (globalThis.ELNLightMockBridge) return globalThis.ELNLightMockBridge.handle(message).then((response) => {
    if (!response?.ok) throw new Error(response?.error || "Local verification bridge rejected the request.");
    return response;
  });
  return new Promise((resolve, reject) => {
    if (!globalThis.chrome?.runtime?.sendMessage) {
      reject(new Error("Open this add-in in Chrome with ELN Light installed."));
      return;
    }
    chrome.runtime.sendMessage(extensionId(), message, (response) => {
      const runtimeError = chrome.runtime.lastError;
      if (runtimeError) reject(new Error(runtimeError.message));
      else if (!response?.ok) reject(new Error(response?.error || "ELN Light rejected the request."));
      else resolve(response);
    });
  });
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
  if (!response || response.status < 200 || response.status >= 300) throw new Error(`Thermo Fisher returned HTTP ${response?.status || "unknown"}.`);
  try { return JSON.parse(responseText); } catch { throw new Error("Thermo Fisher returned a non-JSON response."); }
}

async function connectBridge() {
  bridgeIndicator.className = "indicator";
  bridgeStatus.textContent = "Connecting to the browser bridge…";
  try {
    const result = await sendExtensionMessage({ type: "ELN_LIGHT_DIRECT_PING" });
    bridgeIndicator.className = "indicator connected";
    const hostLabel = officeHost || "browser preview";
    bridgeStatus.textContent = `ELN Light ${result.version} connected in ${hostLabel}.`;
    await refreshTransferStatus().catch(() => { transferPanel.hidden = true; });
  } catch (error) {
    bridgeIndicator.className = "indicator error";
    bridgeStatus.textContent = String(error.message || error);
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
  const nativeViewUrl = (Model.isImageAsset(asset) || Model.isPdfAsset(asset)) ? observedNativeViewUrl(asset) : null;
  rows.push(["Connect link", nativeViewUrl || (Model.viewerCapability(asset).eligible ? viewerUrl(asset) : "Native view route not reported by search")]);
  return `<h2>${Model.escapeHtml(asset.name || "Scientific asset")}</h2><table>${rows.map(([key, value]) => `<tr><td><b>${Model.escapeHtml(key)}</b></td><td>${key === "Connect link" && String(value).startsWith("https://") ? `<a href="${Model.escapeHtml(value)}">Open in Thermo Fisher Connect</a>` : Model.escapeHtml(value ?? "—")}</td></tr>`).join("")}</table>`;
}

function setSelectedData(data, coercionType) {
  if (globalThis.ELNLightMockBridge) {
    globalThis.ELNLightMockBridge.record("office-selection", { coercionType, data });
    return Promise.resolve();
  }
  return new Promise((resolve, reject) => {
    if (!officeReady || !globalThis.Office?.context?.document?.setSelectedDataAsync) {
      reject(new Error("Open ELN Light inside a supported Office document to insert content."));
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
      const confirmed = await requestWriteConfirmation(`Upload ${file.name} (${Model.formatBytes(file.size)}) as a multipart new version of ${asset.name}?`);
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

function drawTracePreview(series) {
  const canvas = document.getElementById("trace-preview");
  const context = canvas.getContext("2d");
  context.clearRect(0, 0, canvas.width, canvas.height);
  const sampled = Model.downsamplePairedSeries(series.x?.values, series.y?.values, 2000);
  const x = sampled.x;
  const y = sampled.y;
  if (x.length < 2 || x.length !== y.length) {
    context.fillStyle = "#606872";
    context.font = "16px Segoe UI";
    context.fillText("No plottable paired XY arrays were found.", 30, 180);
    return;
  }
  const margin = { top: 22, right: 18, bottom: 32, left: 48 };
  const xExtent = Model.numericExtent(x);
  const yExtent = Model.numericExtent(y);
  if (!xExtent || !yExtent) return;
  const xMin = xExtent.minimum, xMax = xExtent.maximum, yMin = yExtent.minimum, yMax = yExtent.maximum;
  const xSpan = xMax - xMin || 1, ySpan = yMax - yMin || 1;
  context.strokeStyle = "#e2e6ea";
  for (let index = 0; index <= 4; index += 1) {
    const py = margin.top + ((canvas.height - margin.top - margin.bottom) * index) / 4;
    context.beginPath(); context.moveTo(margin.left, py); context.lineTo(canvas.width - margin.right, py); context.stroke();
  }
  context.strokeStyle = "#0878be"; context.lineWidth = 2; context.beginPath();
  x.forEach((value, index) => {
    const px = margin.left + ((value - xMin) / xSpan) * (canvas.width - margin.left - margin.right);
    const py = margin.top + (1 - (y[index] - yMin) / ySpan) * (canvas.height - margin.top - margin.bottom);
    if (index === 0) context.moveTo(px, py); else context.lineTo(px, py);
  });
  context.stroke();
}

async function importTrace(asset, trigger) {
  trigger.disabled = true;
  try {
    showToast("Loading the instrument-file skeleton and all linked data and metadata branches…");
    const response = await sendExtensionMessage({ type: "ELN_LIGHT_IMPORT_TRACE", asset });
    importedEnvelope = response.envelope;
    const series = Model.primarySeries(importedEnvelope.selectedTrace?.trace);
    const summary = importedEnvelope.instrumentFile?.summary || {};
    document.getElementById("import-title").textContent = `${importedEnvelope.asset?.name || asset.name} · complete instrument file`;
    document.getElementById("trace-summary").textContent = `${summary.branchCount || 0} branches · ${summary.loadedDataBranches || 0} data branches · ${summary.loadedMetadataBranches || 0} metadata branches · ${series.x?.values.length || 0} primary preview points · ${series.z.length} Z-array candidates`;
    drawTracePreview(series);
    importPanel.hidden = false;
    importPanel.scrollIntoView({ behavior: "smooth", block: "start" });
    showToast(`Import complete: ${summary.loadedDataBranches || 0} data and ${summary.loadedMetadataBranches || 0} metadata branches loaded.`);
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
  actions.append(button("Insert metadata", () => insertMetadata(asset), true));
  const downloadButton = button("Download", () => downloadOriginalAsset(asset, downloadButton), true);
  actions.append(downloadButton);
  const uploadButton = button("Upload new version", () => uploadNewAssetVersion(asset, uploadButton), true);
  uploadButton.title = "Select a file; ELN Light will verify write permission before uploading.";
  actions.append(uploadButton);
  const nativeViewUrl = (Model.isImageAsset(asset) || Model.isPdfAsset(asset)) ? observedNativeViewUrl(asset) : null;
  if (nativeViewUrl) actions.append(button("View online", () => openExternal(nativeViewUrl)));
  if (capability.eligible) {
    actions.append(button("View in Connect", () => openExternal(viewerUrl(asset))));
    const importButton = button("Import trace", () => importTrace(asset, importButton), true);
    actions.append(importButton);
  }
  if (Model.isImageAsset(asset)) {
    const imageButton = button("Preview / drag", () => loadImageAsset(asset, card, actions, imageButton));
    actions.append(imageButton);
  }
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
  for (const key of ["assetList", "assets", "children", "items", "content"]) {
    if (Array.isArray(payload[key])) return payload[key];
  }
  return [];
}

async function showAccessibleSnapshots() {
  const trigger = document.getElementById("show-snapshots");
  trigger.disabled = true;
  const originalLabel = trigger.textContent;
  trigger.textContent = "Finding…";
  try {
    const imageQueries = VISUAL_SEARCH_TERMS.split(",").map((value) => value.trim()).filter(Boolean);
    const searchRows = [];
    for (const query of imageQueries) {
      const searchData = await apiRequest({ pathAndQuery: `/dhap-search/api/v1/search?q=${encodeURIComponent(query)}&count=1000` });
      searchRows.push(...assetRows(searchData));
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
    showToast(`Found ${filteredAssets.length} accessible image or PDF asset${filteredAssets.length === 1 ? "" : "s"}, newest first.`);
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
  const trace = importedEnvelope.selectedTrace || {};
  const series = Model.primarySeries(trace.trace);
  const x = series.x?.values || [], y = series.y?.values || [], z = series.z[0]?.values || [];
  const rowLimit = Math.min(x.length, y.length, 2000);
  const hasZ = z.length > 0;
  const rows = Array.from({ length: rowLimit }, (_, index) => `<tr><td>${index + 1}</td><td>${Model.escapeHtml(x[index])}</td><td>${Model.escapeHtml(y[index])}</td>${hasZ ? `<td>${Model.escapeHtml(z[index] ?? "")}</td>` : ""}</tr>`).join("");
  const viewer = viewerUrl({ assetId: importedEnvelope.asset.id, assetVersion: importedEnvelope.asset.version });
  return `<h2>${Model.escapeHtml(importedEnvelope.asset.name)} · ${Model.escapeHtml(trace.name)} · trace data</h2><p><a href="${Model.escapeHtml(viewer)}">Open native Thermo Fisher Viewer</a></p><p><b>Numeric arrays:</b> ${series.arrays.length}; <b>primary XY points:</b> ${Math.min(x.length, y.length)}; <b>Z-array candidates:</b> ${series.z.length}</p>${rowLimit ? `<table><tr><td><b>Point</b></td><td><b>X</b></td><td><b>Y</b></td>${hasZ ? "<td><b>Z</b></td>" : ""}</tr>${rows}</table>` : "<p>No paired XY arrays were found.</p>"}${Math.min(x.length, y.length) > rowLimit ? `<p>Table limited to ${rowLimit} rows. Downloaded JSON retains the complete response.</p>` : ""}`;
}

function traceMetadataHtml() {
  if (!importedEnvelope) throw new Error("Import an instrument file first.");
  const trace = importedEnvelope.selectedTrace || {};
  const asset = importedEnvelope.asset || {};
  const rows = [
    ["File", asset.name], ["Asset ID", asset.id], ["Version", asset.version],
    ["Trace", trace.name], ["Technique", trace.technique || "Not reported"],
    ["Captured", importedEnvelope.provenance?.capturedAt || "Not reported"],
    ["Imported branches", importedEnvelope.instrumentFile?.summary?.branchCount || 0],
    ["Parameters", JSON.stringify(trace.parameters || {})]
  ];
  const branchRows = Model.importedBranches(importedEnvelope).flatMap((branch) => Model.flattenMetadata(branch.metadata, branch.path.join(" / ")).map((entry) => [entry.path, entry.value]));
  return `<h2>${Model.escapeHtml(asset.name)} · instrument metadata</h2><table>${[...rows, ...branchRows].map(([key, value]) => `<tr><td><b>${Model.escapeHtml(key)}</b></td><td>${Model.escapeHtml(value ?? "—")}</td></tr>`).join("")}</table>`;
}

async function insertExcelRows(rows) {
  if (globalThis.ELNLightMockBridge) {
    globalThis.ELNLightMockBridge.record("excel-rows", rows);
    return { rowIndex: 0, columnIndex: 0, rowCount: rows.length, columnCount: Math.max(1, ...rows.map((row) => row.length)) };
  }
  if (!officeReady || officeHost !== "Excel" || !globalThis.Excel?.run) throw new Error("Open ELN Light inside Excel on the web to insert worksheet data.");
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
  const rows = [["Branch", "Point", "X", "Y", "Z"]];
  for (const branch of Model.importedBranches(importedEnvelope)) {
    const series = Model.primarySeries(branch.data);
    const x = series.x?.values || [], y = series.y?.values || [], z = series.z[0]?.values || [];
    const length = Math.max(x.length, y.length, z.length);
    for (let index = 0; index < length; index += 1) rows.push([branch.path.join(" / "), index + 1, x[index] ?? "", y[index] ?? "", z[index] ?? ""]);
  }
  return rows;
}

function excelMetadataRows() {
  if (!importedEnvelope) throw new Error("Import an instrument file first.");
  const rows = [["Branch", "Metadata path", "Value"]];
  for (const branch of Model.importedBranches(importedEnvelope)) {
    for (const entry of Model.flattenMetadata(branch.metadata)) rows.push([branch.path.join(" / "), entry.path, displayValue(entry.value)]);
  }
  return rows;
}

async function insertTraceData() {
  try {
    if (officeHost === "Excel") { lastExcelTraceInsertion = await insertExcelRows(excelTraceRows()); showToast("All loaded branch data inserted into Excel."); return; }
    await setSelectedData(traceDataHtml(), Office.CoercionType.Html); showToast("Primary trace data inserted into OneNote.");
  }
  catch (error) { showToast(String(error.message || error)); }
}

async function insertTraceMetadata() {
  try {
    if (officeHost === "Excel") { await insertExcelRows(excelMetadataRows()); showToast("All branch metadata inserted into Excel."); return; }
    await setSelectedData(traceMetadataHtml(), Office.CoercionType.Html); showToast(`All branch metadata inserted into ${officeHost || "Office"}.`);
  }
  catch (error) { showToast(String(error.message || error)); }
}

async function insertTraceChart() {
  try {
    if (!importedEnvelope) throw new Error("Import an instrument file first.");
    if (officeHost === "Excel") {
      if (!lastExcelTraceInsertion) throw new Error("Insert branch data before creating the Excel chart.");
      const primary = Model.primarySeries(Model.importedBranches(importedEnvelope)[0]?.data);
      const pointCount = Math.min(primary.x?.values.length || 0, primary.y?.values.length || 0);
      if (pointCount < 2) throw new Error("The first imported branch has no plottable XY data.");
      if (globalThis.ELNLightMockBridge) {
        globalThis.ELNLightMockBridge.record("excel-chart", { type: "XYScatterSmoothNoMarkers", pointCount, sourceColumns: ["X", "Y"] });
      } else {
        await Excel.run(async (context) => {
          const sheet = context.workbook.worksheets.getActiveWorksheet();
          const source = sheet.getRangeByIndexes(lastExcelTraceInsertion.rowIndex + 1, lastExcelTraceInsertion.columnIndex + 2, pointCount, 2);
          const chart = sheet.charts.add(Excel.ChartType.xyscatterSmoothNoMarkers, source, Excel.ChartSeriesBy.columns);
          chart.title.text = `${importedEnvelope.asset?.name || "Instrument file"} · ${importedEnvelope.selectedTrace?.name || "Primary trace"}`;
          chart.setPosition("G2", "N20");
          await context.sync();
        });
      }
      showToast("Primary trace chart inserted into Excel.");
      return;
    }
    const base64 = document.getElementById("trace-preview").toDataURL("image/png").split(",", 2)[1];
    await setSelectedData(base64, Office.CoercionType.Image);
    showToast("Trace chart inserted into OneNote.");
  } catch (error) { showToast(String(error.message || error)); }
}

function downloadTraceJson() {
  if (!importedEnvelope) { showToast("Import an instrument file first."); return; }
  const blob = new Blob([JSON.stringify(importedEnvelope, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url; anchor.download = `${String(importedEnvelope.asset?.name || "instrument-file").replace(/[^a-z0-9._-]+/gi, "-")}.eln-light-v0.7.6.3.json`; anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

document.getElementById("reconnect").addEventListener("click", connectBridge);
document.getElementById("refresh-transfer-status").addEventListener("click", () => refreshTransferStatus().catch((error) => showToast(String(error.message || error))));
document.getElementById("search-form").addEventListener("submit", searchAllAccessibleAssets);
document.getElementById("clear-search").addEventListener("click", clearSearch);
document.getElementById("show-snapshots").addEventListener("click", showAccessibleSnapshots);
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

if (globalThis.ELNLightMockBridge) {
  officeHost = globalThis.ELNLightMockBridge.mode === "excel" ? "Excel" : globalThis.ELNLightMockBridge.mode === "word" ? "Word" : "OneNote";
  officeReady = true;
  document.title = `ELN Light for ${officeHost}`;
  document.querySelector(".eyebrow").textContent = `ELN LIGHT · ${officeHost.toUpperCase()} LOCAL VERIFICATION`;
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
    document.title = `ELN Light for ${officeHost || "Office"}`;
    document.querySelector(".eyebrow").textContent = `ELN LIGHT · ${officeHost ? `${officeHost.toUpperCase()} ONLINE` : "OFFICE BROWSER PREVIEW"}`;
    connectBridge();
  });
} else connectBridge();
