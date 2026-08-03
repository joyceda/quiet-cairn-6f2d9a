/**
 * Thermo Fisher Connect Office - Local browser verification bridge
 * Version: 0.8.0.2
 * Created: 2026-08-02
 *
 * Activated only by ?mock=onenote, ?mock=word or ?mock=excel on localhost. It never calls
 * Connect and exists solely to exercise the complete Office interaction model.
 */

(() => {
  "use strict";
  const mode = new URLSearchParams(window.location.search).get("mock");
  if (!(["onenote", "word", "excel"].includes(mode)) || !["localhost", "127.0.0.1"].includes(window.location.hostname)) return;

  const asset = {
    assetId: "5f027f45-d130-4f20-878b-34b6a7f95ba7",
    assetVersion: 1,
    name: "CONTOUR.SPC",
    type: "FILE:SPC",
    size: 14724,
    runDate: 857897160000,
    instrumentType: "FTIR",
    lastModified: 1785630239146,
    parentAssetId: "32f0b091-3cfc-4f5c-ac25-afd10648ee61",
    parentPath: "Personal / ELN / Spectroscopy",
    metadata: { sampleId: "QC-42", compounds: ["Caffeine"], techniques: "IR" },
    permissions: ["read", "export", "write"]
  };
  const snapshotFolder = { assetId: "10000000-0000-4000-8000-000000000001", name: "Analytical Data Viewer : Trace captures", type: "FOLDER", parentPath: "Personal / Data Storage" };
  const personalRoot = { assetId: "home:10000000-0000-4000-8000-000000000099", name: "Personal Files", type: "FOLDER", permissions: ["read", "import"], children: [
    { assetId: "10000000-0000-4000-8000-000000000098", name: "ELN", type: "FOLDER", permissions: ["read", "import"], children: [
      { ...snapshotFolder, permissions: ["read", "import"], children: [] },
      { assetId: "10000000-0000-4000-8000-000000000097", name: "Shared read only", type: "FOLDER", permissions: ["read"], children: [] }
    ] }
  ] };
  const snapshotImage = { assetId: "10000000-0000-4000-8000-000000000002", assetVersion: 1, name: "TLS_Atlas_2026-7-2-12_1_1_685.png", type: "FILE:PNG", size: 68, parentAssetId: snapshotFolder.assetId, parentPath: "Personal / Data Storage / Analytical Data Viewer : Trace captures", lastModified: 1785702711000, permissions: ["read", "export"] };
  const snapshotPdf = { assetId: "10000000-0000-4000-8000-000000000003", assetVersion: 1, name: "Atlas_report.pdf", type: "FILE:PDF", size: 4096, parentAssetId: snapshotFolder.assetId, parentPath: "Personal / Data Storage / Analytical Data Viewer : Trace captures", lastModified: 1785702700000, permissions: ["read", "export"] };
  const mockInstruments = [
    { deviceId: "f221f8b6-da52-11ee-87af-12c6bab2c8541819", deviceType: "Momentum_Scheduler", deviceName: "Momentum", serialNumber: "MOM-001", model: "Momentum", updatedAt: "2026-08-02T17:00:00Z", metadata: { sensors: [{ name: "Throughput", key: "throughput", type: "number", unit: "samples/h" }, { name: "Queue depth", key: "queue-depth", type: "number", unit: "samples" }] } },
    { deviceId: "10000000-0000-4000-8000-000000000011", deviceType: "DLC_Freezer", deviceName: "Freezer A", serialNumber: "FRZ-001", model: "ULT", updatedAt: "2026-08-02T16:00:00Z", metadata: { sensors: [{ name: "Chamber temperature", key: "temp-chamber", type: "number", unit: "°C" }] } },
    { deviceId: "10000000-0000-4000-8000-000000000012", deviceType: "Balance", deviceName: "Balance 12", serialNumber: "BAL-012", model: "Generic Balance", updatedAt: "2026-08-01T18:00:00Z", metadata: { sensors: [{ name: "Weight", key: "weight", type: "number", unit: "g" }] } }
  ];

  const branch = (label, path, offset, metadata) => ({
    branchId: label,
    label,
    path,
    technique: "IR",
    node: { Name: label, label },
    data: { traceName: label, technique: "IR", xdata: [{ xdata: [1, 2, 3, 4], ydata: [{ ydata: [offset + 1, offset + 2, offset + 1.5, offset + 3], zdata: [10, 20, 30, 40] }] }] },
    metadata,
    status: { data: "loaded", metadata: "loaded", dataError: null, metadataError: null }
  });

  const branches = [
    branch("E0T0S0", ["CONTOUR.SPC", "Experiment 1", "IR", "E0T0S0"], 0, { analyst: "DJ", sampleId: "QC-42", acquisition: { scans: 16 } }),
    branch("E0T0S1", ["CONTOUR.SPC", "Experiment 1", "IR", "E0T0S1"], 3, { analyst: "DJ", sampleId: "QC-43", acquisition: { scans: 32 } })
  ];
  const envelope = {
    schemaVersion: "0.8.0.2",
    captureType: "instrument-file-import",
    captureId: "00000000-0000-4000-8000-000000000070",
    asset: { ...asset, id: asset.assetId, version: asset.assetVersion },
    instrumentFile: {
      skeleton: { Name: "CONTOUR.SPC", experiment: [{ Name: "Experiment 1", children: [{ Name: "IR", children: [{ Name: "E0T0S0" }, { Name: "E0T0S1" }] }] }] },
      branches,
      summary: { branchCount: 2, uniqueDataResources: 2, uniqueMetadataResources: 2, loadedDataBranches: 2, loadedMetadataBranches: 2, failedDataBranches: 0, failedMetadataBranches: 0 }
    },
    selectedTrace: { name: branches[0].label, technique: "IR", trace: branches[0].data, parameters: branches[0].metadata, parametersObserved: true },
    provenance: { capturedAt: new Date().toISOString(), source: "local v0.7.5 verification fixture", mode: "mock-page-independent-service-worker-import", credentialsIncluded: false }
  };
  let transferStatus = { state: "idle", stage: "none", updatedAt: new Date().toISOString(), assetId: null, fileName: null, byteLength: null, assetVersion: null, message: "No mock transfer attempted." };
  let mockMultipart = null;

  function record(kind, value) {
    const panel = document.getElementById("mock-output-panel");
    const output = document.getElementById("mock-output");
    if (panel && output) {
      panel.hidden = false;
      output.textContent = JSON.stringify({ kind, value }, null, 2).slice(0, 50000);
    }
  }

  globalThis.ELNLightMockBridge = {
    mode,
    record,
    async handle(message) {
      if (message?.type === "ELN_LIGHT_DIRECT_PING") return { ok: true, version: "0.8.0.2-mock", transport: "local-fixture" };
      if (message?.type === "ELN_LIGHT_OPEN_DATA_CONNECT_ASSET") return { ok: true, version: "0.8.0.2-mock", openResult: { opened: true, viewerTriggered: true, strategy: "local-fixture" } };
      if (message?.type === "ELN_LIGHT_GET_TRANSFER_STATUS") return { ok: true, version: "0.8.0.2-mock", transferStatus };
      if (message?.type === "ELN_LIGHT_API_REQUEST") {
        const pathAndQuery = message.request?.pathAndQuery || "";
        const mockUrl = new URL(pathAndQuery, "https://apps.thermofisher.com");
        const mockFrom = new Date(mockUrl.searchParams.get("from") || Date.now() - 30 * 86400000);
        const mockTo = new Date(mockUrl.searchParams.get("to") || Date.now());
        const mockSpan = Math.max(60000, mockTo.getTime() - mockFrom.getTime());
        const mockRecords = Object.fromEntries(Array.from({ length: 12 }, (_, index) => [new Date(mockFrom.getTime() + mockSpan * index / 11).toISOString().replace(/\.\d{3}Z$/, "Z"), String(40 + index * 2 + Math.sin(index) * 5)]));
        const mockEventTime = new Date(mockFrom.getTime() + mockSpan / 2).toISOString().replace(/\.\d{3}Z$/, "Z");
        const payload = /\/dconnect\/api\/v1\/user\/getfavorites$/i.test(pathAndQuery)
          ? { favoriteDevice: mockInstruments }
          : /\/dconnect\/api\/v[23]\/user\/devicelist/i.test(pathAndQuery)
            ? { userDeviceDetailsList: mockInstruments, nextPageKey: null }
          : /\/api\/dccollections\/v1\/user\/devices/i.test(pathAndQuery)
            ? { deviceList: mockInstruments }
          : /\/api\/let-csm-overall-status-processor\/v1\/status\//i.test(pathAndQuery)
            ? { deviceStatus: "NORMAL", monitorStatus: "NORMAL", connectivityStatus: "CONNECTED", overallStatus: "NORMAL" }
          : /\/api\/let-csm-telemetry-data-api\/v1\/devices\/.+\/metrics\/.+\/data\?/i.test(pathAndQuery)
            ? { records: mockRecords }
          : /\/api\/let-csm-event\/devices\/.+\/events\?/i.test(pathAndQuery)
            ? [{ eventKey: "EVENT", occurredAt: mockEventTime, eventParameters: { shortDesc: "Mock instrument event", value: "fixture", state: "Active" } }]
          : /\/dhap\/dm\/svc\/api\/v3\/user\/assets\/$/i.test(pathAndQuery)
            ? { assetInfoList: [{ ...personalRoot, children: undefined }] }
          : /\/dhap\/dm\/svc\/api\/v3\/user\/assets\/.+\/tree$/i.test(pathAndQuery)
            ? personalRoot
          : /\/externaljs\/v1\/assets\/paginatedList$/i.test(pathAndQuery)
          ? { assetList: [snapshotImage, snapshotPdf] }
          : /[?&]q=Analytical%20Data%20Viewer%20%3A%20Trace%20captures(?:&|$)/i.test(pathAndQuery)
            ? { assetList: [] }
          : /[?&]q=%2A(?:png|pdf)%2A(?:&|$)/i.test(pathAndQuery)
            ? { assetList: [snapshotImage] }
          : /[?&]q=TLS_Atlas_/i.test(pathAndQuery)
            ? { assetList: [] }
          : /[?&]q=(?:png|jpg|jpeg|gif|webp|bmp|svg|tif|tiff)(?:&|$)/i.test(pathAndQuery)
            ? { assetList: [snapshotImage] }
            : /\/externaljs\/v1\/assets\/[0-9a-f-]{36}$/i.test(pathAndQuery)
              ? asset
              : { assetList: [asset] };
        return { ok: true, proxyResponse: { status: 200, headers: { "content-type": "application/json" }, bodyBase64: btoa(JSON.stringify(payload)) } };
      }
      if (message?.type === "ELN_LIGHT_IMPORT_TRACE") return { ok: true, envelope };
      if (message?.type === "ELN_LIGHT_LOAD_ASSET_FILE") return { ok: true, fileResult: { assetId: asset.assetId, contentType: "application/octet-stream", bodyBase64: btoa("Thermo Fisher Connect file fixture"), byteLength: 34 } };
      if (message?.type === "ELN_LIGHT_LOAD_ASSET_IMAGE") return { ok: true, imageResult: { assetId: snapshotImage.assetId, contentType: "image/png", bodyBase64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=", byteLength: 68 } };
      if (message?.type === "ELN_LIGHT_UPLOAD_ASSET_VERSION" && message.confirmWrite === true) {
        asset.assetVersion += 1;
        transferStatus = { state: "completed", stage: "completed", updatedAt: new Date().toISOString(), assetId: asset.assetId, fileName: message.upload.fileName, byteLength: 3, assetVersion: asset.assetVersion, message: `Connect created asset version ${asset.assetVersion}.` };
        return { ok: true, version: "0.8.0.2-mock", uploadResult: { assetId: asset.assetId, assetVersion: asset.assetVersion, fileName: message.upload.fileName, byteLength: 3 }, transferStatus };
      }
      if (message?.type === "ELN_LIGHT_MULTIPART_INIT_VERSION" && message.confirmWrite === true) {
        mockMultipart = { operation: "version", transferId: crypto.randomUUID(), fileName: message.upload.fileName, byteLength: message.upload.byteLength };
        transferStatus = { state: "working", stage: "uploading-parts", updatedAt: new Date().toISOString(), assetId: asset.assetId, fileName: mockMultipart.fileName, byteLength: mockMultipart.byteLength, transferMode: "multipart", uploadedParts: 0, totalParts: 1, uploadedBytes: 0, message: "Mock multipart upload initialized." };
        return { ok: true, version: "0.8.0.2-mock", multipart: { transferId: mockMultipart.transferId, partSize: 8 * 1024 * 1024, totalParts: 1, byteLength: mockMultipart.byteLength }, transferStatus };
      }
      if (message?.type === "ELN_LIGHT_MULTIPART_INIT_FILE" && message.confirmWrite === true) {
        mockMultipart = { operation: "create", transferId: crypto.randomUUID(), assetId: crypto.randomUUID(), fileName: message.upload.fileName, byteLength: message.upload.byteLength, parentAssetId: message.upload.parentAssetId };
        transferStatus = { state: "working", stage: "uploading-parts", updatedAt: new Date().toISOString(), assetId: mockMultipart.assetId, fileName: mockMultipart.fileName, byteLength: mockMultipart.byteLength, transferMode: "multipart", uploadedParts: 0, totalParts: 1, uploadedBytes: 0, message: "Mock new-file multipart upload initialized." };
        return { ok: true, version: "0.8.0.2-mock", multipart: { transferId: mockMultipart.transferId, partSize: 8 * 1024 * 1024, totalParts: 1, byteLength: mockMultipart.byteLength }, transferStatus };
      }
      if (message?.type === "ELN_LIGHT_MULTIPART_UPLOAD_PART" && mockMultipart?.transferId === message.part.transferId) {
        transferStatus = { ...transferStatus, uploadedParts: 1, uploadedBytes: mockMultipart.byteLength, message: "Uploaded 1 of 1 mock multipart parts." };
        return { ok: true, version: "0.8.0.2-mock", partResult: { partNumber: 1, byteLength: mockMultipart.byteLength, uploadedParts: 1, totalParts: 1 }, transferStatus };
      }
      if (message?.type === "ELN_LIGHT_MULTIPART_COMPLETE_VERSION" && mockMultipart?.transferId === message.multipart.transferId) {
        asset.assetVersion += 1;
        transferStatus = { ...transferStatus, state: "completed", stage: "completed", assetVersion: asset.assetVersion, message: `Connect created asset version ${asset.assetVersion} from 1 multipart part.` };
        const result = { ok: true, version: "0.8.0.2-mock", uploadResult: { assetId: asset.assetId, assetVersion: asset.assetVersion, fileName: mockMultipart.fileName, byteLength: mockMultipart.byteLength, transferMode: "multipart", partCount: 1 }, transferStatus };
        mockMultipart = null;
        return result;
      }
      if (message?.type === "ELN_LIGHT_MULTIPART_COMPLETE_FILE" && mockMultipart?.operation === "create" && mockMultipart.transferId === message.multipart.transferId) {
        transferStatus = { ...transferStatus, state: "completed", stage: "completed", assetVersion: 1, message: `Connect created new asset ${mockMultipart.assetId}, version 1, from 1 multipart part.` };
        const result = { ok: true, version: "0.8.0.2-mock", uploadResult: { assetId: mockMultipart.assetId, assetVersion: 1, parentAssetId: mockMultipart.parentAssetId, fileName: mockMultipart.fileName, byteLength: mockMultipart.byteLength, transferMode: "multipart", partCount: 1 }, transferStatus };
        mockMultipart = null;
        return result;
      }
      return { ok: false, error: `Mock does not implement ${message?.type || "unknown request"}.` };
    }
  };
  // Minimal constants used before the controller reaches its mock insertion
  // branch. No Office host APIs are emulated or contacted.
  globalThis.Office = globalThis.Office || { CoercionType: { Html: "html", Image: "image" } };
})();
