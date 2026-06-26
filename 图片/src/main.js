import "./styles.css";

const state = {
  rows: [],
  filteredRows: [],
};

const els = {
  xlsRoot: document.querySelector("#xlsRoot"),
  uiRawRoot: document.querySelector("#uiRawRoot"),
  browseXls: document.querySelector("#browseXls"),
  browseUiRaw: document.querySelector("#browseUiRaw"),
  runButton: document.querySelector("#runButton"),
  exportButton: document.querySelector("#exportButton"),
  message: document.querySelector("#message"),
  totalCount: document.querySelector("#totalCount"),
  missingNames: document.querySelector("#missingNames"),
  missingImages: document.querySelector("#missingImages"),
  imageFiles: document.querySelector("#imageFiles"),
  resultGrid: document.querySelector("#resultGrid"),
  searchInput: document.querySelector("#searchInput"),
  filterSelect: document.querySelector("#filterSelect"),
  template: document.querySelector("#skinTemplate"),
  feishuUrl: document.querySelector("#feishuUrl"),
  feishuAppId: document.querySelector("#feishuAppId"),
  feishuAppSecret: document.querySelector("#feishuAppSecret"),
  feishuStartRow: document.querySelector("#feishuStartRow"),
  feishuEndRow: document.querySelector("#feishuEndRow"),
  feishuPreviewButton: document.querySelector("#feishuPreviewButton"),
  feishuImportButton: document.querySelector("#feishuImportButton"),
  feishuMessage: document.querySelector("#feishuMessage"),
  feishuResult: document.querySelector("#feishuResult"),
};

async function api(path, options = {}) {
  const response = await fetch(path, {
    headers: { "Content-Type": "application/json" },
    ...options,
  });
  const payload = await response.json();
  if (!response.ok || payload.ok === false) {
    throw new Error(payload.error || "请求失败");
  }
  return payload;
}

function setMessage(target, text, kind = "muted") {
  target.textContent = text;
  target.className = `message is-${kind}`;
}

function setLoading(button, isLoading, idleText, loadingText) {
  button.disabled = isLoading;
  button.textContent = isLoading ? loadingText : idleText;
}

async function loadConfig() {
  const payload = await api("/api/config");
  els.xlsRoot.value = payload.config.xlsRoot || "";
  els.uiRawRoot.value = payload.config.uiRawRoot || "";
  els.feishuUrl.value = payload.config.feishuUrl || "";
  els.feishuAppId.value = payload.config.feishuAppId || "";
  els.feishuStartRow.value = payload.config.feishuStartRow || "2";
  els.feishuEndRow.value = payload.config.feishuEndRow || "200";
}

async function saveConfig() {
  await api("/api/config", {
    method: "POST",
    body: JSON.stringify({
      xlsRoot: els.xlsRoot.value.trim(),
      uiRawRoot: els.uiRawRoot.value.trim(),
      feishuUrl: els.feishuUrl.value.trim(),
      feishuAppId: els.feishuAppId.value.trim(),
      feishuStartRow: els.feishuStartRow.value.trim(),
      feishuEndRow: els.feishuEndRow.value.trim(),
    }),
  });
}

async function browse(targetInput) {
  const payload = await api("/api/select-folder", {
    method: "POST",
    body: JSON.stringify({ initialDir: targetInput.value.trim() }),
  });
  if (payload.path) {
    targetInput.value = payload.path;
    await saveConfig();
  }
}

function updateSummary(summary = {}) {
  els.totalCount.textContent = summary.total ?? 0;
  els.missingNames.textContent = summary.missingNames ?? 0;
  els.missingImages.textContent = summary.missingImages ?? 0;
  els.imageFiles.textContent = summary.imageFiles ?? 0;
}

function hasMissingImage(row) {
  return (row.maleIcon && !row.maleImage) || (row.femaleIcon && !row.femaleImage);
}

function applyFilter() {
  const query = els.searchInput.value.trim().toLowerCase();
  const filter = els.filterSelect.value;
  state.filteredRows = state.rows.filter((row) => {
    const haystack = [
      row.name,
      row.nameId,
      row.maleIcon,
      row.femaleIcon,
      row.maleImage?.relativePath,
      row.femaleImage?.relativePath,
    ]
      .filter(Boolean)
      .join(" ")
      .toLowerCase();

    if (query && !haystack.includes(query)) return false;
    if (filter === "missing-name" && row.name) return false;
    if (filter === "missing-image" && !hasMissingImage(row)) return false;
    return true;
  });
  renderRows();
}

function renderPreview(container, image, iconName) {
  container.textContent = "";
  if (image?.url) {
    const img = document.createElement("img");
    img.src = image.url;
    img.alt = iconName || image.name;
    img.loading = "lazy";
    container.append(img);
    return;
  }

  const missing = document.createElement("span");
  missing.className = "missing";
  missing.textContent = iconName ? "未找到图片" : "无图标名";
  container.append(missing);
}

function renderRows() {
  els.resultGrid.textContent = "";
  if (!state.filteredRows.length) {
    const empty = document.createElement("div");
    empty.className = "empty-state";
    empty.textContent = state.rows.length ? "没有匹配结果" : "暂无结果";
    els.resultGrid.append(empty);
    return;
  }

  const fragment = document.createDocumentFragment();
  for (const row of state.filteredRows) {
    const node = els.template.content.firstElementChild.cloneNode(true);
    node.querySelector(".row-index").textContent = `${row.sourceType || "人物皮肤"} / Excel 行 ${row.row}`;
    node.querySelector("h2").textContent = row.name || "名称未匹配";
    node.querySelector(".name-id").textContent = `时装ID: ${row.skinId || "空"} / 时装名称: ${row.nameId || "空"}`;
    node.querySelector(".item-id").textContent = `道具ID: ${row.itemId || "空"} / 数量: ${row.itemCount || "空"}`;
    node.querySelector(".pre-skin").textContent = row.preSkinIds?.length ? `前置皮肤ID: ${row.preSkinIds.join(", ")}` : "";
    node.querySelector(".male-icon").textContent = row.maleIcon || "空";
    node.querySelector(".female-icon").textContent = row.femaleIcon || "空";
    renderPreview(node.querySelector(".male-preview"), row.maleImage, row.maleIcon);
    renderPreview(node.querySelector(".female-preview"), row.femaleImage, row.femaleIcon);
    fragment.append(node);
  }
  els.resultGrid.append(fragment);
}

async function readSkins() {
  setLoading(els.runButton, true, "读取皮肤", "读取中");
  setMessage(els.message, "正在读取 Excel 和图片目录", "muted");
  try {
    const payload = await api("/api/read-skins", {
      method: "POST",
      body: JSON.stringify({
        xlsRoot: els.xlsRoot.value.trim(),
        uiRawRoot: els.uiRawRoot.value.trim(),
      }),
    });
    state.rows = payload.rows || [];
    updateSummary(payload.summary);
    applyFilter();
    const textSheet = payload.diagnostics?.text?.sheet || "文本表";
    const textField = payload.diagnostics?.text?.nameField || "名称字段";
    const xlsRoot = payload.diagnostics?.resolvedXlsRoot || "";
    const uiRawRoot = payload.diagnostics?.uiRawRoot || "";
    setMessage(els.message, `读取完成。xls: ${xlsRoot}，图片: ${uiRawRoot}，文本来源: ${textSheet} / ${textField}`, "muted");
  } catch (error) {
    state.rows = [];
    updateSummary();
    applyFilter();
    setMessage(els.message, error.message, "error");
  } finally {
    setLoading(els.runButton, false, "读取皮肤", "读取中");
  }
}

async function exportSkins() {
  setLoading(els.exportButton, true, "导出 xlsx", "导出中");
  setMessage(els.message, "正在生成 xlsx", "muted");
  try {
    const response = await fetch("/api/export-skins", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        xlsRoot: els.xlsRoot.value.trim(),
        uiRawRoot: els.uiRawRoot.value.trim(),
      }),
    });
    if (!response.ok) {
      const payload = await response.json();
      throw new Error(payload.error || "导出失败");
    }
    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "skin-images.xlsx";
    link.click();
    URL.revokeObjectURL(url);
    setMessage(els.message, "xlsx 已生成", "muted");
  } catch (error) {
    setMessage(els.message, error.message, "error");
  } finally {
    setLoading(els.exportButton, false, "导出 xlsx", "导出中");
  }
}

function feishuPayload() {
  return {
    xlsRoot: els.xlsRoot.value.trim(),
    uiRawRoot: els.uiRawRoot.value.trim(),
    feishuUrl: els.feishuUrl.value.trim(),
    appId: els.feishuAppId.value.trim(),
    appSecret: els.feishuAppSecret.value.trim(),
    startRow: els.feishuStartRow.value.trim(),
    endRow: els.feishuEndRow.value.trim(),
  };
}

function renderSyncResult(payload) {
  const summary = payload.summary || {};
  const missing = payload.missingNames || [];
  const matches = payload.matches || [];
  els.feishuResult.textContent = "";

  const stats = document.createElement("div");
  stats.className = "sync-stats";
  stats.innerHTML = `
    <span>读取 E 列: <strong>${summary.feishuRows ?? 0}</strong></span>
    <span>匹配: <strong>${summary.matched ?? 0}</strong></span>
    <span>未匹配: <strong>${summary.missingNames ?? 0}</strong></span>
    <span>缺图: <strong>${summary.missingImages ?? 0}</strong></span>
    <span>写入图片: <strong>${summary.writtenImages ?? 0}</strong></span>
  `;
  els.feishuResult.append(stats);

  const list = document.createElement("div");
  list.className = "sync-list";
  const previewRows = matches.slice(0, 12);
  for (const row of previewRows) {
    const item = document.createElement("div");
    item.className = "sync-item";
    item.textContent = `${row.row} 行: ${row.name} -> F ${row.maleIcon} / G ${row.femaleIcon}`;
    list.append(item);
  }
  if (missing.length) {
    const item = document.createElement("div");
    item.className = "sync-item is-warning";
    item.textContent = `未匹配示例: ${missing.slice(0, 8).map((row) => `${row.row}行 ${row.name}`).join("，")}`;
    list.append(item);
  }
  els.feishuResult.append(list);
}

async function runFeishu(mode) {
  const isImport = mode === "import";
  const button = isImport ? els.feishuImportButton : els.feishuPreviewButton;
  setLoading(button, true, isImport ? "导入 F/G" : "预览匹配", isImport ? "导入中" : "预览中");
  els.feishuPreviewButton.disabled = true;
  els.feishuImportButton.disabled = true;
  setMessage(els.feishuMessage, isImport ? "正在写入飞书 F/G 列" : "正在读取飞书 E 列并匹配本地图片", "muted");
  try {
    await saveConfig();
    const payload = await api(isImport ? "/api/feishu/import" : "/api/feishu/preview", {
      method: "POST",
      body: JSON.stringify(feishuPayload()),
    });
    renderSyncResult(payload);
    const summary = payload.summary || {};
    setMessage(
      els.feishuMessage,
      isImport
        ? `导入完成。匹配 ${summary.matched || 0} 行，写入 ${summary.writtenImages || 0} 张图片`
        : `预览完成。匹配 ${summary.matched || 0} 行，未匹配 ${summary.missingNames || 0} 行`,
      "muted",
    );
  } catch (error) {
    els.feishuResult.textContent = "";
    setMessage(els.feishuMessage, error.message, "error");
  } finally {
    els.feishuPreviewButton.disabled = false;
    els.feishuImportButton.disabled = false;
    setLoading(button, false, isImport ? "导入 F/G" : "预览匹配", isImport ? "导入中" : "预览中");
  }
}

els.browseXls.addEventListener("click", () => browse(els.xlsRoot));
els.browseUiRaw.addEventListener("click", () => browse(els.uiRawRoot));
els.runButton.addEventListener("click", readSkins);
els.exportButton.addEventListener("click", exportSkins);
els.feishuPreviewButton.addEventListener("click", () => runFeishu("preview"));
els.feishuImportButton.addEventListener("click", () => runFeishu("import"));
els.searchInput.addEventListener("input", applyFilter);
els.filterSelect.addEventListener("change", applyFilter);
els.xlsRoot.addEventListener("change", saveConfig);
els.uiRawRoot.addEventListener("change", saveConfig);
els.feishuUrl.addEventListener("change", saveConfig);
els.feishuAppId.addEventListener("change", saveConfig);
els.feishuStartRow.addEventListener("change", saveConfig);
els.feishuEndRow.addEventListener("change", saveConfig);

loadConfig().catch((error) => setMessage(els.message, error.message, "error"));
renderRows();
