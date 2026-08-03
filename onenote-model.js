/**
 * Thermo Fisher Connect Office - Pure asset and scientific-data model
 * Version: 0.8.0.0
 * Created: 2026-08-01
 *
 * Contains deterministic UI decisions that can be tested without Office or
 * Chrome. No authentication or browser state is accessed here.
 */

(function exposeOneNoteModel(root, factory) {
  "use strict";
  const model = factory();
  if (typeof module === "object" && module.exports) module.exports = model;
  else root.ELNLightOneNoteModel = model;
})(globalThis, () => {
  "use strict";

  const IMAGE_TYPE = /(?:^|:)\s*(png|jpe?g|gif|webp|bmp|svg|tiff?)$/i;
  // Formats explicitly exercised or identified for scientific Viewer use in
  // this prototype. Sparse search results may omit run/conversion metadata.
  const INSTRUMENT_FILE_TYPE = /(?:^|:)\s*(spc|raw|gaml|jdx|dx|cdf|mzml|mzxml)$/i;
  const PREPARED_METADATA_KEYS = ["rundate", "runDate", "converterversion", "converterVersion", "techniques", "datatype", "keyfileassetid"];
  const INTERNAL_METADATA_PREFIXES = ["permission", "accessrole", "accessright", "acl", "role", "ownerpid", "ownerid", "ownerrole", "createdbypid", "tenant", "token", "session", "shared", "locked"];

  function escapeHtml(value) {
    return String(value ?? "").replace(/[&<>"']/g, (character) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[character]);
  }

  function flattenFolderTree(root) {
    const rows = [];
    const visit = (node, depth = 0, ancestors = []) => {
      if (!node || typeof node !== "object") return;
      const isFolder = String(node.type || "").toUpperCase() === "FOLDER";
      const name = String(node.name || "Folder");
      const path = isFolder ? [...ancestors, name] : ancestors;
      if (isFolder && node.assetId) {
        const permissions = Array.isArray(node.permissions) ? node.permissions.map((value) => String(value).toLowerCase()) : [];
        const writable = permissions.length === 0 || permissions.some((value) => /^(?:import|write|upload|create)$/.test(value));
        rows.push({ assetId: node.assetId, name, path: path.join(" / "), depth, writable });
      }
      if (Array.isArray(node.children)) node.children.forEach((child) => visit(child, depth + (isFolder ? 1 : 0), path));
    };
    visit(root);
    return rows;
  }

  function searchableText(asset) {
    const values = [asset?.name, asset?.type, asset?.owner, asset?.instrumentType, asset?.alias];
    for (const source of [asset?.metadata, asset?.displayMetadata, asset?.appLinkProperties]) {
      if (!source || typeof source !== "object") continue;
      for (const [key, value] of Object.entries(source)) values.push(key, Array.isArray(value) ? value.join(" ") : value);
    }
    return values.filter((value) => value !== null && value !== undefined).join(" ").toLowerCase();
  }

  function filterAssets(assets, query) {
    const terms = String(query || "").trim().toLowerCase().split(/\s+/).filter(Boolean);
    return (Array.isArray(assets) ? assets : []).filter((asset) => terms.every((term) => searchableText(asset).includes(term)));
  }

  // Search payloads have varied between releases. Prefer a readable path when
  // one is present, otherwise retain the stable parent-folder identifier so
  // duplicate filenames can still be distinguished without extra API calls.
  function assetLocation(asset) {
    const candidate = asset?.filePath ?? asset?.fullPath ?? asset?.storagePath ?? asset?.parentPath ?? asset?.path ?? asset?.breadcrumb;
    if (Array.isArray(candidate)) return candidate.filter(Boolean).join(" / ");
    if (typeof candidate === "string" && candidate.trim()) return candidate.trim();
    const parentName = asset?.parentName ?? asset?.parentAssetName ?? asset?.folderName;
    if (parentName) return String(parentName);
    if (asset?.parentAssetId) return `Parent folder ${asset.parentAssetId}`;
    return "Location not reported by search";
  }

  function assetDateValue(asset) {
    for (const candidate of [asset?.lastModified, asset?.dateModified, asset?.modified, asset?.dateCreated, asset?.createdAt, asset?.runDate]) {
      if (candidate === null || candidate === undefined || candidate === "") continue;
      const numeric = Number(candidate);
      if (Number.isFinite(numeric)) return numeric;
      const parsed = Date.parse(String(candidate));
      if (Number.isFinite(parsed)) return parsed;
    }
    return 0;
  }

  function sortAssets(assets, order = "newest") {
    const rows = [...(Array.isArray(assets) ? assets : [])];
    const byName = (left, right) => String(left?.name || "").localeCompare(String(right?.name || ""), undefined, { sensitivity: "base" });
    if (order === "name") return rows.sort(byName);
    const direction = order === "oldest" ? 1 : -1;
    return rows.sort((left, right) => direction * (assetDateValue(left) - assetDateValue(right)) || byName(left, right));
  }

  function scientificMetadata(asset) {
    const output = {};
    for (const source of [asset?.displayMetadata, asset?.metadata, asset?.appLinkProperties]) {
      if (!source || typeof source !== "object") continue;
      for (const [key, value] of Object.entries(source)) {
        const normalizedKey = key.toLowerCase().replace(/[^a-z0-9]/g, "");
        if (INTERNAL_METADATA_PREFIXES.some((prefix) => normalizedKey.startsWith(prefix)) || value === null || value === undefined || value === "") continue;
        if (typeof value === "object" && !Array.isArray(value)) continue;
        output[key] = value;
      }
    }
    return output;
  }

  function viewerCapability(asset) {
    const metadata = { ...(asset?.metadata || {}), ...(asset?.displayMetadata || {}) };
    const hasRunDate = asset?.runDate !== null && asset?.runDate !== undefined || metadata.rundate || metadata.runDate;
    const hasConversionMetadata = PREPARED_METADATA_KEYS.some((key) => metadata[key] !== null && metadata[key] !== undefined && metadata[key] !== "");
    const instrumentCandidate = isInstrumentFileCandidate(asset);
    const ready = Boolean(hasRunDate || hasConversionMetadata);
    return {
      eligible: Boolean(ready || instrumentCandidate),
      ready,
      basis: hasRunDate ? "run-date" : hasConversionMetadata ? "conversion-metadata" : instrumentCandidate ? "instrument-format" : "not-indicated",
      note: ready
        ? "Viewer eligible; Connect may regenerate expired viewing metadata."
        : instrumentCandidate
          ? "Scientific instrument format; Connect may need time to create or recreate viewing metadata."
        : "No completed run or conversion metadata is visible."
    };
  }

  function isImageAsset(asset) {
    const type = String(asset?.type || "");
    const name = String(asset?.name || "");
    return IMAGE_TYPE.test(type) || /\.(png|jpe?g|gif|webp|bmp|svg|tiff?)$/i.test(name);
  }

  function isPdfAsset(asset) {
    const type = String(asset?.type || "");
    const name = String(asset?.name || "");
    return /PDF/i.test(type) || /\.pdf$/i.test(name);
  }

  function isTextAsset(asset) {
    const type = String(asset?.type || "");
    const name = String(asset?.name || "");
    return /(?:^|:)\s*(?:TXT|TEXT|CSV|TSV|LOG)$/i.test(type) || /\.(?:txt|csv|tsv|log)$/i.test(name);
  }

  function isInstrumentFileCandidate(asset) {
    const type = String(asset?.type || "");
    const name = String(asset?.name || "");
    return INSTRUMENT_FILE_TYPE.test(type) || /\.(spc|raw|gaml|jdx|dx|cdf|mzml|mzxml)$/i.test(name);
  }

  function collectNumericArrays(value, path = "trace", output = [], depth = 0) {
    if (depth > 30 || value === null || value === undefined) return output;
    if (Array.isArray(value)) {
      if (value.length > 0 && value.every((item) => typeof item === "number" && Number.isFinite(item))) output.push({ path, values: value });
      else value.forEach((child, index) => collectNumericArrays(child, `${path}[${index}]`, output, depth + 1));
    } else if (typeof value === "object") {
      for (const [key, child] of Object.entries(value)) collectNumericArrays(child, `${path}.${key}`, output, depth + 1);
    }
    return output;
  }

  function numericArraysEquivalent(left, right) {
    if (!Array.isArray(left) || !Array.isArray(right) || left.length !== right.length) return false;
    if (left.length === 0) return true;
    const sampleCount = Math.min(25, left.length);
    for (let sample = 0; sample < sampleCount; sample += 1) {
      const index = sampleCount === 1 ? 0 : Math.round((sample * (left.length - 1)) / (sampleCount - 1));
      if (left[index] !== right[index]) return false;
    }
    return true;
  }

  // Scores whether a numeric array behaves like a scientific coordinate axis.
  // Chromatography time and spectroscopy wavenumber arrays may increase or
  // decrease, but should not repeatedly reverse direction like a response
  // signal. Flat duplicate points are ignored.
  function coordinateMonotonicity(values) {
    if (!Array.isArray(values) || values.length < 2) return 0;
    let increases = 0;
    let decreases = 0;
    const sampleCount = Math.min(values.length, 2048);
    let previous = values[0];
    for (let sample = 1; sample < sampleCount; sample += 1) {
      const index = Math.round((sample * (values.length - 1)) / (sampleCount - 1));
      const value = values[index];
      if (!Number.isFinite(previous) || !Number.isFinite(value)) { previous = value; continue; }
      if (value > previous) increases += 1;
      else if (value < previous) decreases += 1;
      previous = value;
    }
    const directional = increases + decreases;
    return directional ? Math.max(increases, decreases) / directional : 0;
  }

  function primarySeries(trace) {
    const arrays = collectNumericArrays(trace);
    const xPattern = /\.(?:xdata|xvalues|abscissa|retentiontime|time)(?:\[|$)/i;
    const yPattern = /\.(?:ydata|yvalues|ordinate|intensity|response|signal)(?:\[|$)/i;
    // API payloads observed from Universal Viewer can contain nested arrays in
    // which the first field named xdata is not the monotonic coordinate axis.
    // Prefer coordinate behaviour over field order so a chromatogram is not
    // accidentally drawn sideways with response on the horizontal axis.
    const scored = arrays.map((entry) => ({ entry, monotonicity: coordinateMonotonicity(entry.values) }));
    const x = [...scored].sort((left, right) => {
      const score = (candidate) => (candidate.monotonicity >= 0.98 ? 200 : candidate.monotonicity * 25)
        + (xPattern.test(candidate.entry.path) ? 30 : 0)
        - (yPattern.test(candidate.entry.path) ? 20 : 0);
      return score(right) - score(left);
    })[0]?.entry || null;
    const compatible = (entry) => entry !== x
      && entry.values.length === x?.values.length
      && !numericArraysEquivalent(entry.values, x?.values);
    const y = scored.filter((candidate) => compatible(candidate.entry)).sort((left, right) => {
      const score = (candidate) => (yPattern.test(candidate.entry.path) ? 50 : 0)
        - (xPattern.test(candidate.entry.path) ? 15 : 0)
        + ((1 - candidate.monotonicity) * 20);
      return score(right) - score(left);
    })[0]?.entry || null;
    const z = arrays.filter((entry) => /\.(?:zdata|zvalues|mass|mz)(?:\[|$)/i.test(entry.path));
    return { x, y, z, arrays, xMonotonicity: coordinateMonotonicity(x?.values) };
  }

  // Computes bounds without spreading a potentially instrument-sized array
  // into function arguments, which can overflow the JavaScript call stack.
  function numericExtent(values) {
    let minimum = Infinity;
    let maximum = -Infinity;
    let count = 0;
    for (const value of Array.isArray(values) ? values : []) {
      if (!Number.isFinite(value)) continue;
      minimum = Math.min(minimum, value);
      maximum = Math.max(maximum, value);
      count += 1;
    }
    return count ? { minimum, maximum, count } : null;
  }

  // Retains the first and last points while bounding preview work. The full
  // arrays remain untouched in the import envelope and Excel/JSON outputs.
  function downsamplePairedSeries(xValues, yValues, maximumPoints = 2000) {
    const x = Array.isArray(xValues) ? xValues : [];
    const y = Array.isArray(yValues) ? yValues : [];
    const pairCount = Math.min(x.length, y.length);
    const limit = Math.max(2, Math.floor(Number(maximumPoints) || 2000));
    if (pairCount === 0) return { x: [], y: [], sourcePointCount: 0 };
    const targetCount = Math.min(pairCount, limit);
    const sampledX = [];
    const sampledY = [];
    for (let sample = 0; sample < targetCount; sample += 1) {
      const index = targetCount === 1 ? 0 : Math.round((sample * (pairCount - 1)) / (targetCount - 1));
      const xValue = x[index];
      const yValue = y[index];
      if (!Number.isFinite(xValue) || !Number.isFinite(yValue)) continue;
      sampledX.push(xValue);
      sampledY.push(yValue);
    }
    return { x: sampledX, y: sampledY, sourcePointCount: pairCount };
  }

  function importedBranches(envelope) {
    return Array.isArray(envelope?.instrumentFile?.branches) ? envelope.instrumentFile.branches : [];
  }

  function flattenMetadata(value, path = "metadata", output = [], depth = 0) {
    if (depth > 40 || value === null || value === undefined) return output;
    if (Array.isArray(value)) value.forEach((child, index) => flattenMetadata(child, `${path}[${index}]`, output, depth + 1));
    else if (typeof value === "object") {
      for (const [key, child] of Object.entries(value)) flattenMetadata(child, `${path}.${key}`, output, depth + 1);
    } else output.push({ path, value });
    return output;
  }

  function buildTelemetryTimeline(series, normalizedEvents) {
    const streams = Array.isArray(series) ? series : [];
    const rowByTime = new Map();
    const rowFor = (time) => {
      if (!rowByTime.has(time)) rowByTime.set(time, { time, values: Array(streams.length).fill(""), events: [], states: [] });
      return rowByTime.get(time);
    };
    streams.forEach((stream, streamIndex) => {
      for (const point of Array.isArray(stream?.points) ? stream.points : []) {
        if (Number.isFinite(point?.time) && Number.isFinite(point?.value)) rowFor(point.time).values[streamIndex] = point.value;
      }
    });
    const unknownEvents = [];
    for (const event of Array.isArray(normalizedEvents) ? normalizedEvents : []) {
      if (!Number.isFinite(event?.timestampMs) || event.timestampMs === Number.MAX_SAFE_INTEGER) { unknownEvents.push(event); continue; }
      const row = rowFor(event.timestampMs);
      row.events.push(`${event.category}: ${event.description}`);
      if (event.state) row.states.push(event.state);
    }
    const headers = ["Date/time (UTC)", ...streams.map((stream) => `${stream.name}${stream.unit ? ` (${stream.unit})` : ""}`), "Event", "Event state"];
    const rows = [...rowByTime.values()].sort((left, right) => left.time - right.time).map((row) => [
      new Date(row.time).toISOString(), ...row.values, row.events.join(" | "), [...new Set(row.states)].join(" | ")
    ]);
    unknownEvents.forEach((event) => rows.push(["Not reported", ...Array(streams.length).fill(""), `${event.category}: ${event.description}`, event.state || ""]));
    return { headers, rows };
  }

  function formatBytes(value) {
    const bytes = Number(value);
    if (!Number.isFinite(bytes)) return "—";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }

  return { escapeHtml, flattenFolderTree, filterAssets, assetLocation, assetDateValue, sortAssets, scientificMetadata, viewerCapability, isImageAsset, isPdfAsset, isTextAsset, isInstrumentFileCandidate, collectNumericArrays, numericArraysEquivalent, coordinateMonotonicity, primarySeries, numericExtent, downsamplePairedSeries, importedBranches, flattenMetadata, buildTelemetryTimeline, formatBytes };
});
