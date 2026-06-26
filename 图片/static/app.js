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
  message: document.querySelector("#message"),
  totalCount: document.querySelector("#totalCount"),
  missingNames: document.querySelector("#missingNames"),
  missingImages: document.querySelector("#missingImages"),
  imageFiles: document.querySelector("#imageFiles"),
  resultGrid: document.querySelector("#resultGrid"),
  searchInput: document.querySelector("#searchInput"),
  filterSelect: document.querySelector("#filterSelect"),
  template: document.querySelector("#skinTemplate"),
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

function setMessage(text, kind = "muted") {
  els.message.textContent = text;
  els.message.className = `message is-${kind}`;
}

function setLoading(isLoading) {
  els.runButton.disabled = isLoading;
  els.runButton.textContent = isLoading ? "读取中" : "读取皮肤";
}

async function loadConfig() {
  const payload = await api("/api/config");
  els.xlsRoot.value = payload.config.xlsRoot || "";
  els.uiRawRoot.value = payload.config.uiRawRoot || "";
}

async function saveConfig() {
  await api("/api/config", {
    method: "POST",
    body: JSON.stringify({
      xlsRoot: els.xlsRoot.value.trim(),
      uiRawRoot: els.uiRawRoot.value.trim(),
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
    node.querySelector(".row-index").textContent = `Excel 行 ${row.row}`;
    node.querySelector("h2").textContent = row.name || "名称未匹配";
    node.querySelector(".name-id").textContent = `时装名称: ${row.nameId || "空"}`;
    node.querySelector(".male-icon").textContent = row.maleIcon || "空";
    node.querySelector(".female-icon").textContent = row.femaleIcon || "空";
    renderPreview(node.querySelector(".male-preview"), row.maleImage, row.maleIcon);
    renderPreview(node.querySelector(".female-preview"), row.femaleImage, row.femaleIcon);
    fragment.append(node);
  }
  els.resultGrid.append(fragment);
}

async function readSkins() {
  setLoading(true);
  setMessage("正在读取 Excel 和图片目录", "muted");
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
    setMessage(`读取完成。文本来源: ${textSheet} / ${textField}`, "muted");
  } catch (error) {
    state.rows = [];
    updateSummary();
    applyFilter();
    setMessage(error.message, "error");
  } finally {
    setLoading(false);
  }
}

els.browseXls.addEventListener("click", () => browse(els.xlsRoot));
els.browseUiRaw.addEventListener("click", () => browse(els.uiRawRoot));
els.runButton.addEventListener("click", readSkins);
els.searchInput.addEventListener("input", applyFilter);
els.filterSelect.addEventListener("change", applyFilter);
els.xlsRoot.addEventListener("change", saveConfig);
els.uiRawRoot.addEventListener("change", saveConfig);

loadConfig().catch((error) => setMessage(error.message, "error"));
renderRows();
